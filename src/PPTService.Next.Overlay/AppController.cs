using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Threading;
using PPTService.Next.Overlay.Services;
using PPTService.Next.Overlay.UI;
using WpfApplication = System.Windows.Application;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PPTService.Next.Overlay
{
    internal sealed class AppController : IDisposable
    {
        private readonly string _pipeName;
        private readonly DispatcherTimer _showTimer;
        private PipeServer _pipe;
        private PowerPointSession _session;
        private ToolbarWindow _toolbar;
        private StageWindow _stage;
        private PageNavWindow _pageLeft;
        private PageNavWindow _pageRight;
        private GuardWindow _guard;
        private System.Windows.Forms.ToolStripMenuItem _guardTrayItem;
        private DispatcherTimer _guardZTimer;
        private NotifyIcon _tray;
        private bool _subscribed;
        private bool _stopping;
        private int _missingShow;
        private DateTime _lastTopFixLog = DateTime.MinValue;
        private DateTime _lastTopFix = DateTime.MinValue;
        private DateTime _lastHookRenew = DateTime.MinValue;
        private Native.Win32.WinEventDelegate _foregroundProc;
        private IntPtr _foregroundHook;

        public AppController()
        {
            _pipeName = "PPTService.Next.Overlay." + Process.GetCurrentProcess().SessionId;
            _showTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(900) };
            _showTimer.Tick += (s, e) =>
            {
                try
                {
                    SyncShowState();
                }
                catch (Exception ex)
                {
                    Log.Error("同步放映状态失败", ex);
                }
            };

            // 防误触开启时低频维护防误触层的 z 序：
            // 只有防误触层真的被放映窗口盖住时才重新置顶，避免高频 SetWindowPos
            // 反复改变 z 序造成闪烁。
            _guardZTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(250) };
            _guardZTimer.Tick += (s, e) =>
            {
                try
                {
                    // 导出图片期间冻结层级维护，避免 250ms 一次的 SetWindowPos 造成闪烁。
                    if (ZOrderGuard.Frozen) return;
                    TickGuard();
                }
                catch (Exception ex)
                {
                    Log.Error("维护防误触层失败", ex);
                }
            };
        }

        public void Start()
        {
            // 防误触是“本次放映”级别的开关，不允许从上次会话遗传，启动时强制关闭。
            if (SettingsStore.Current.GuardEnabled)
            {
                SettingsStore.Current.GuardEnabled = false;
                SettingsStore.Save();
            }

            CreateTray();

            // 前台窗口变化时立即把放映窗口抬回最上层，避免编辑窗口闪现。
            _foregroundProc = OnForegroundWindowChanged;
            _foregroundHook = Native.Win32.SetWinEventHook(
                Native.Win32.EVENT_SYSTEM_FOREGROUND, Native.Win32.EVENT_SYSTEM_FOREGROUND,
                IntPtr.Zero, _foregroundProc, 0, 0, Native.Win32.WINEVENT_OUTOFCONTEXT);

            _pipe = new PipeServer(_pipeName, OnCommand);
            _pipe.Start();

            _showTimer.Start();
            SyncShowState();
            Log.Info("Overlay 已启动");
        }

        // 放映状态同步 -----------------------------------------------------
        private void SyncShowState()
        {
            if (_stopping) return;

            if (_session == null)
            {
                TryAttachSession();
                if (_session == null) return;
            }

            if (!_session.IsAlive)
            {
                Disconnect();
                return;
            }

            if (!_session.IsShowActive)
            {
                TryEnterExistingShow();

                // 已连接的应用没在放映：用户可能切换到了另一个放映软件
                //（PowerPoint ↔ WPS），尝试附着到正在放映的那个应用上。
                if (!_session.IsShowActive)
                {
                    TryAttachSession();
                    if (_session != null && !_session.IsShowActive) TryEnterExistingShow();
                }

                // 兜底：WPS/部分环境会漏发 SlideShowEnd 事件，放映其实已经结束。
                // 此时放映窗口集合已空、但工具条还残留 → 直接清理，不留到编辑界面。
                if ((_toolbar != null || _stage != null) && !HasShowWindow())
                {
                    Log.Info("检测到放映已结束但事件未收到，清理残留界面");
                    LeaveShow();
                }
                return;
            }

            // 覆盖层（标注/总览/白板）打开时，不再向 PowerPoint 发起 COM 查询：
            // 覆盖层盖住放映窗口后调用 COM 会概率性让 PowerPoint 弹回编辑界面。
            MaintainInputHook();
            bool stageOpen = _stage != null && _stage.IsVisible;
            IntPtr showHwnd = _session.ShowHwnd;

            if (showHwnd != IntPtr.Zero && Native.Win32.IsWindow(showHwnd))
            {
                // 放映窗口被系统最小化（触摸手势、显示切换等）时，用户看到的是
                // 编辑界面，会误以为退出放映。放映其实还在运行，直接恢复它。
                if (Native.Win32.IsIconic(showHwnd))
                {
                    Native.Win32.ShowWindow(showHwnd, Native.Win32.SW_RESTORE);
                    Native.Win32.SetForegroundWindow(showHwnd);
                    Log.Info("检测到放映窗口被最小化，已恢复");
                    _missingShow = 0;
                    return;
                }

                if (!Native.Win32.IsWindowVisible(showHwnd))
                {
                    Log.Info("检测到放映窗口已隐藏，清理界面");
                    LeaveShow();
                    return;
                }
            }
            else if (stageOpen)
            {
                // 覆盖层打开期间放映窗口句柄消失，说明放映确实已结束。
                Log.Info("检测到放映窗口已关闭，清理界面");
                LeaveShow();
                return;
            }

            // 放映窗口被 PowerPoint 自己的编辑窗口盖住时（概率出现），
            // 把它重新抬回最上层，再把我们的悬浮 UI 抬到它上面。
            EnsureShowOnTop();

            // 兜底：部分环境（例如在最后一页调用 Next 退出放映）不会发 SlideShowEnd，
            // 视图状态已经变成 Done 但事件没来，此时必须立即清理，
            // 否则工具条/总览会残留在 PowerPoint 编辑界面上。
            // 覆盖层打开时不查（COM 调用本身可能触发弹回编辑界面）。
            if (!stageOpen && _session.IsShowDone())
            {
                Log.Info("检测到放映视图已结束但事件未收到，清理界面");
                LeaveShow();
                return;
            }

            // 覆盖层打开期间只做窗口层面的维护，跳过全部 PowerPoint COM 查询。
            if (stageOpen)
            {
                _missingShow = 0;
                return;
            }

            // 事件可能被 WPS 或异常情况漏掉，用“放映窗口数量 + 窗口句柄”双重兜底。
            // WPS 退出放映后 COM 集合可能残留已关闭的放映窗口，所以句柄也必须活着才算数。
            if (HasShowWindow() && Native.Win32.IsWindow(showHwnd))
            {
                _missingShow = 0;
                // 导出图片期间冻结全部位置/层级维护：PowerPoint 此刻在忙，
                // 反复 SetWindowPos 会让覆盖层不停重绘，表现为“导出时一直闪烁”。
                if (ZOrderGuard.Frozen) return;
                if (_toolbar != null && _toolbar.IsVisible)
                    _toolbar.RefreshPosition();
                if (_pageLeft == null || _pageRight == null)
                    EnsurePageNav();
                else
                {
                    _pageLeft.RefreshPosition();
                    _pageRight.RefreshPosition();
                }

                // 防误触：刷新拦截区域与层级（放映窗口可能移动/换显示器）。
                // 条件必须和 UpdateGuard 一致，否则打开覆盖层后会被重新拦截。
                if (SettingsStore.Current.GuardEnabled
                    && _toolbar != null && _toolbar.IsVisible
                    && (_stage == null || !_stage.IsVisible))
                {
                    WindowInputGuard.Refresh(_session.ShowHwnd, _session.Bounds);
                    if (_guard != null && _guard.IsVisible)
                    {
                        _guard.RefreshBounds();
                        _guard.SetUiHoles(GetUiHwnds());
                        EnsureGuardStack();
                    }
                }
            }
            else if (!ZOrderGuard.Frozen && ++_missingShow >= 4)
            {
                // WPS 在切换动画/全屏时可能瞬间返回 0 个放映窗口，多等几轮。
                // 放映结束后窗口句柄可能仍被 PowerPoint 保留，不能只靠句柄判断。
                _missingShow = 0;
                Log.Info("放映窗口已消失，清理界面");
                LeaveShow();
            }
        }

        /// <summary>
        /// 放映期间定期给翻页用的低级鼠标钩子做自愈。
        /// 该钩子的回调跑在 UI 线程上，UI 线程被 PowerPoint COM 卡住超过系统阈值时，
        /// Windows 会静默卸载钩子（没有任何通知）。不重装的话，翻页会悄悄退化成
        /// “第一下没反应、点两下才行”，而且日志里完全看不出来。
        /// </summary>
        private void MaintainInputHook()
        {
            if (DateTime.UtcNow - _lastHookRenew < TimeSpan.FromSeconds(4)) return;
            _lastHookRenew = DateTime.UtcNow;
            Native.InputHook.Renew();
        }

        /// <summary>
        /// 前台窗口变化：如果 PowerPoint/WPS 的编辑窗口抢到前台，立即把放映窗口
        /// 抬回最上层。比 0.9 秒轮询快得多，编辑窗口只会在屏幕上出现几毫秒。
        /// </summary>
        private void OnForegroundWindowChanged(IntPtr hook, uint eventType, IntPtr hwnd,
            int idObject, int idChild, uint idEventThread, uint ms)
        {
            if (hwnd == IntPtr.Zero || idObject != 0) return;

            Post(delegate
            {
                if (_stopping || _session == null || !_session.IsShowActive) return;
                // 导出图片期间不重排放映窗口层级。
                if (ZOrderGuard.Frozen) return;
                IntPtr show = _session.ShowHwnd;
                if (show == IntPtr.Zero || hwnd == show || !Native.Win32.IsWindow(show)) return;

                uint showPid;
                Native.Win32.GetWindowThreadProcessId(show, out showPid);
                uint fgPid;
                Native.Win32.GetWindowThreadProcessId(hwnd, out fgPid);
                if (showPid == 0 || fgPid != showPid) return;

                EnsureShowOnTop();
            });
        }

        /// <summary>
        /// 让放映窗口始终是 topmost：PowerPoint 的编辑窗口不是 topmost，
        /// 即使被激活也永远盖不住放映窗口。若被第三方重置，周期性恢复。
        /// </summary>
        private void EnsureShowOnTop()
        {
            if (_session == null) return;
            IntPtr show = _session.ShowHwnd;
            if (show == IntPtr.Zero || !Native.Win32.IsWindow(show)) return;
            if (Native.Win32.IsIconic(show)) return;

            bool fix = false;

            // 1) 放映窗口不是 topmost → 直接设为 topmost。
            if ((Native.Win32.GetWindowLong(show, Native.Win32.GWL_EXSTYLE) & Native.Win32.WS_EX_TOPMOST) == 0)
            {
                fix = true;
            }
            else
            {
                // 2) 已是 topmost，但正上方仍被同进程窗口（编辑窗口）压着 → 重新抬高。
                IntPtr above = Native.Win32.GetWindow(show, Native.Win32.GW_HWNDPREV);
                if (above != IntPtr.Zero)
                {
                    uint showPid;
                    Native.Win32.GetWindowThreadProcessId(show, out showPid);
                    uint abovePid;
                    Native.Win32.GetWindowThreadProcessId(above, out abovePid);
                    if (showPid != 0 && abovePid == showPid) fix = true;
                }
            }

            if (!fix) return;

            // 冷却：避免和 PowerPoint 反复抢 z 序造成界面闪烁。
            if ((DateTime.UtcNow - _lastTopFix).TotalMilliseconds < 300) return;
            _lastTopFix = DateTime.UtcNow;

            // 关键：不要抢前台（会让工具条的“更多/颜色”弹层立刻关闭），
            // 也不要重新抬升自己的 UI（会造成工具条闪烁）。
            // 直接把放映窗口插到我们最靠下的悬浮窗下面：它仍在 topmost 层里、
            // 在编辑窗口之上，而我们的 UI 全部保持在它上面，z 序不动。
            IntPtr anchor = GetBottomOverlayHwnd();
            if (anchor != IntPtr.Zero)
            {
                Native.Win32.SetWindowPos(show, anchor, 0, 0, 0, 0,
                    Native.Win32.SWP_NOMOVE | Native.Win32.SWP_NOSIZE |
                    Native.Win32.SWP_NOACTIVATE | Native.Win32.SWP_NOOWNERZORDER);
            }
            else
            {
                Native.Win32.SetTopmost(show);
            }

            if ((DateTime.UtcNow - _lastTopFixLog).TotalSeconds > 5)
            {
                _lastTopFixLog = DateTime.UtcNow;
                Log.Info("放映窗口已重新置顶（保持盖在编辑窗口之上）");
            }
        }

        /// <summary>返回我方最靠下的可见悬浮窗（z 序最低），用于把放映窗口插到它下面。</summary>
        private IntPtr GetBottomOverlayHwnd()
        {
            IntPtr bottom = IntPtr.Zero;
            IntPtr[] windows =
            {
                _guard != null && _guard.IsVisible ? _guard.Hwnd : IntPtr.Zero,
                _toolbar != null && _toolbar.IsVisible ? _toolbar.Hwnd : IntPtr.Zero,
                _pageLeft != null && _pageLeft.IsVisible ? _pageLeft.Hwnd : IntPtr.Zero,
                _pageRight != null && _pageRight.IsVisible ? _pageRight.Hwnd : IntPtr.Zero,
                _stage != null && _stage.IsVisible ? _stage.Hwnd : IntPtr.Zero
            };

            foreach (IntPtr hwnd in windows)
            {
                if (hwnd == IntPtr.Zero) continue;
                if (bottom == IntPtr.Zero || Native.Win32.IsWindowAbove(bottom, hwnd))
                    bottom = hwnd;
            }
            return bottom;
        }

        private void TryAttachSession()
        {
            string error;
            PowerPointSession session = PowerPointSession.TryAttach(out error);
            if (session == null) return;

            if (_session == null)
            {
                _session = session;
                Subscribe();
                Log.Info("已连接 PowerPoint / WPS");
                return;
            }

            // 已有连接时，只有发现另一个应用正在放映才切换，避免反复重连。
            if (!session.HasShowWindow())
            {
                session.Dispose();
                return;
            }

            Unsubscribe();
            PowerPointSession old = _session;
            _session = session;
            _missingShow = 0;
            Subscribe();
            try { old.Dispose(); } catch { }
            Log.Info("已切换连接的放映软件");
        }

        private bool HasShowWindow()
        {
            return _session != null && _session.HasShowWindow();
        }

        private void TryEnterExistingShow()
        {
            if (_session == null || _stopping) return;
            try
            {
                PowerPoint.SlideShowWindows windows = _session.App.SlideShowWindows;
                if (windows == null || windows.Count <= 0) return;
                EnterShow(windows[1]);
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                // PowerPoint 忙时（切页、动画、启动）会短暂拒绝调用，属于正常现象，
                // 不写 ERROR 日志，避免刷屏和 900ms 一轮的磁盘写入。
                uint code = unchecked((uint)ex.HResult);
                if (code != 0x80010001 && code != 0x8001010A)
                    Log.Error("检测放映窗口失败", ex);
            }
            catch (Exception ex)
            {
                Log.Error("检测放映窗口失败", ex);
            }
        }

        private void EnterShow(PowerPoint.SlideShowWindow window)
        {
            if (_stopping || _session == null) return;
            try
            {
                CloseSecondaryWindows();

                if (!_session.BeginShow(window)) return;
                _missingShow = 0;

                // 放映窗口固定为 topmost，编辑窗口无法再盖住它（其自身不是 topmost）。
                Native.Win32.SetTopmost(_session.ShowHwnd);

                // 翻页按钮靠应用级鼠标钩子命中（窗口被放映窗口压住时也能收到这一下）。
                // 先装钩子再建界面：界面的命中判定依赖钩子已经就位。
                Native.InputHook.Ensure();

                if (_toolbar != null)
                {
                    ToolbarWindow old = _toolbar;
                    _toolbar = null;
                    try { old.Close(); } catch { }
                }

                ToolbarWindow toolbar = new ToolbarWindow(_session);
                toolbar.InkRequested += OpenInk;
                toolbar.WhiteboardRequested += OpenWhiteboard;
                toolbar.OverviewRequested += OpenOverview;
                toolbar.GuardChanged += UpdateGuard;
                toolbar.Closed += (s, e) =>
                {
                    if (ReferenceEquals(_toolbar, toolbar)) _toolbar = null;
                };
                _toolbar = toolbar;

                toolbar.Show();
                toolbar.RefreshPosition();
                toolbar.UpdatePage();
                EnsurePageNav();

                UpdateGuard();
                SchedulePreload();
                Log.Info("进入放映，显示工具条");
            }
            catch (Exception ex)
            {
                Log.Error("进入放映失败", ex);
            }
        }

        private void LeaveShow()
        {
            _missingShow = 0;
            CloseSecondaryWindows();

            if (_toolbar != null)
            {
                ToolbarWindow toolbar = _toolbar;
                _toolbar = null;
                try { toolbar.Close(); } catch { }
            }

            // 防误触只对本次放映有效，放映结束即关闭，不遗传到下一次放映。
            if (SettingsStore.Current.GuardEnabled)
            {
                SettingsStore.Current.GuardEnabled = false;
                SettingsStore.Save();
            }
            if (_guardTrayItem != null) _guardTrayItem.Checked = false;

            if (_session != null) _session.EndShow();
            Native.InputHook.Release();
            Log.Info("放映结束，隐藏工具条");
        }

        private void CloseSecondaryWindows()
        {
            CloseStage();
            ClosePageNav();
            CloseGuard();
        }

        private void CloseStage()
        {
            StageWindow stage = _stage;
            _stage = null;
            if (stage == null) return;
            try { stage.Close(); } catch { }
        }

        private void EnsurePageNav()
        {
            if (_stopping || _session == null || !_session.IsShowActive) return;

            if (_pageLeft == null)
            {
                _pageLeft = new PageNavWindow(_session, PageSide.Left);
                _pageRight = new PageNavWindow(_session, PageSide.Right);
                _pageLeft.Show();
                _pageRight.Show();
            }
            else
            {
                if (!_pageLeft.IsVisible) _pageLeft.Show();
                if (!_pageRight.IsVisible) _pageRight.Show();
            }

            _pageLeft.RefreshPosition();
            _pageRight.RefreshPosition();
            _pageLeft.RefreshPage();
            _pageRight.RefreshPage();
        }

        private void HidePageNav()
        {
            if (_pageLeft != null) _pageLeft.Hide();
            if (_pageRight != null) _pageRight.Hide();
        }

        private void ClosePageNav()
        {
            PageNavWindow left = _pageLeft;
            PageNavWindow right = _pageRight;
            _pageLeft = null;
            _pageRight = null;
            try { if (left != null) left.Close(); } catch { }
            try { if (right != null) right.Close(); } catch { }
        }

        // 防误触 -----------------------------------------------------------
        private void UpdateGuard()
        {
            if (_stopping || _session == null || !_session.IsShowActive)
            {
                CloseGuard();
                return;
            }

            bool want = SettingsStore.Current.GuardEnabled
                        && _toolbar != null && _toolbar.IsVisible
                        && (_stage == null || !_stage.IsVisible);

            // 同步工具条按钮和托盘菜单的勾选状态（托盘菜单是逃生开关，必须始终一致）。
            if (_toolbar != null) _toolbar.SyncGuardState(SettingsStore.Current.GuardEnabled);
            if (_guardTrayItem != null) _guardTrayItem.Checked = SettingsStore.Current.GuardEnabled;

            if (!want)
            {
                HideGuard();
                return;
            }

            // 覆盖窗口挡触摸（点击/滑动/缩放全落在这层上）+ 鼠标钩子挡滚轮。
            if (_guard == null)
            {
                _guard = new GuardWindow(_session);
                _guard.Show();
                Log.Info("防误触已开启");
            }
            else if (!_guard.IsVisible)
            {
                _guard.Show();
            }

            _guard.RefreshBounds();
            WindowInputGuard.Apply(_session.ShowHwnd, _session.Bounds);
            _guard.SetUiHoles(GetUiHwnds());
            EnsureGuardStack();
            _guardZTimer.Start();
        }

        /// <summary>
        /// 防误触层要压在放映窗口之上，工具条/翻页按钮要压在防误触层之上。
        /// 只在层级真的被破坏时才重排，平时不做任何 SetWindowPos（避免闪烁）。
        /// </summary>
        private void EnsureGuardStack()
        {
            if (_guard == null || !_guard.IsVisible) return;

            IntPtr guard = _guard.Hwnd;
            if (guard == IntPtr.Zero) return;

            IntPtr show = _session != null ? _session.ShowHwnd : IntPtr.Zero;
            bool guardNeedsTop = show != IntPtr.Zero && Native.Win32.IsWindow(show)
                                 && !Native.Win32.IsWindowAbove(guard, show);

            bool uiNeedsTop = false;
            if (_toolbar != null && _toolbar.Hwnd != IntPtr.Zero
                && !Native.Win32.IsWindowAbove(_toolbar.Hwnd, guard)) uiNeedsTop = true;
            if (_pageLeft != null && _pageLeft.Hwnd != IntPtr.Zero
                && !Native.Win32.IsWindowAbove(_pageLeft.Hwnd, guard)) uiNeedsTop = true;
            if (_pageRight != null && _pageRight.Hwnd != IntPtr.Zero
                && !Native.Win32.IsWindowAbove(_pageRight.Hwnd, guard)) uiNeedsTop = true;

            if (!guardNeedsTop && !uiNeedsTop) return;

            if (guardNeedsTop) Native.Win32.SetTopmost(guard);

            // 置顶防误触层会把它排到 UI 之上，按“翻页按钮 → 工具条”的顺序补回来。
            if (guardNeedsTop || uiNeedsTop)
            {
                if (_pageLeft != null) Native.Win32.SetTopmost(_pageLeft.Hwnd);
                if (_pageRight != null) Native.Win32.SetTopmost(_pageRight.Hwnd);
                if (_toolbar != null) Native.Win32.SetTopmost(_toolbar.Hwnd);
            }
        }

        private void TickGuard()
        {
            if (_guard == null || !_guard.IsVisible) return;
            // 工具条“更多”弹层可能改变窗口尺寸/位置，定期同步挖空区域。
            _guard.SetUiHoles(GetUiHwnds());
            EnsureGuardStack();
        }

        /// <summary>需要从防误触蒙版上挖空的 UI 窗口句柄。</summary>
        private IntPtr[] GetUiHwnds()
        {
            var list = new System.Collections.Generic.List<IntPtr>(3);
            if (_toolbar != null && _toolbar.IsVisible) list.Add(_toolbar.Hwnd);
            if (_pageLeft != null && _pageLeft.IsVisible) list.Add(_pageLeft.Hwnd);
            if (_pageRight != null && _pageRight.IsVisible) list.Add(_pageRight.Hwnd);
            return list.ToArray();
        }

        private void HideGuard()
        {
            _guardZTimer.Stop();
            WindowInputGuard.Clear();
            if (_guard != null && _guard.IsVisible)
            {
                try { _guard.Hide(); } catch { }
            }
        }

        private void CloseGuard()
        {
            _guardZTimer.Stop();
            WindowInputGuard.Clear();
            GuardWindow guard = _guard;
            _guard = null;
            if (guard != null)
            {
                try { guard.Close(); } catch { }
            }
        }

        // 命令入口 ---------------------------------------------------------
        private void OnCommand(string command)
        {
            Post(delegate { HandleCommand(command); });
        }

        private void HandleCommand(string command)
        {
            if (_stopping) return;

            switch ((command ?? string.Empty).Trim().ToLowerInvariant())
            {
                case "show":
                    ShowToolbar();
                    break;
                case "hide":
                    HideToolbar();
                    break;
                case "whiteboard":
                    OpenWhiteboard();
                    break;
                case "overview":
                    OpenOverview();
                    break;
                case "exit":
                    ExitApp();
                    break;
                default:
                    // ping 等命令无需处理
                    break;
            }
        }

        private static void Post(Action action)
        {
            WpfApplication app = WpfApplication.Current;
            if (app == null || app.Dispatcher == null || app.Dispatcher.HasShutdownStarted)
                return;

            try { app.Dispatcher.BeginInvoke(action); }
            catch { }
        }

        // 工具条与各功能窗口 -----------------------------------------------
        private bool EnsureShowing()
        {
            if (_stopping) return false;

            if (_session == null)
            {
                TryAttachSession();
                if (_session == null)
                {
                    Notify("没有找到正在运行的 PowerPoint 或 WPS。");
                    return false;
                }
            }

            if (_session.IsShowActive && _session.IsShowDone())
            {
                Log.Info("打开面板时发现放映已结束，先清理残留状态");
                LeaveShow();
            }

            if (!_session.IsShowActive) TryEnterExistingShow();

            // 可能当前连接的应用没在放映，但用户已经切换到另一个在放映的软件。
            if (!_session.IsShowActive)
            {
                TryAttachSession();
                if (_session != null && !_session.IsShowActive) TryEnterExistingShow();
            }

            if (!_session.IsShowActive)
            {
                Notify("请先开始放映，再使用演示工具。");
                return false;
            }

            return true;
        }

        private void ShowToolbar()
        {
            if (!EnsureShowing()) return;
            CloseStage();
            ShowToolbarNow();
        }

        private void ShowToolbarNow()
        {
            if (_stopping || _session == null || !_session.IsShowActive) return;

            if (_toolbar == null)
            {
                ToolbarWindow toolbar = new ToolbarWindow(_session);
                toolbar.InkRequested += OpenInk;
                toolbar.WhiteboardRequested += OpenWhiteboard;
                toolbar.OverviewRequested += OpenOverview;
                toolbar.GuardChanged += UpdateGuard;
                toolbar.Closed += (s, e) =>
                {
                    if (ReferenceEquals(_toolbar, toolbar)) _toolbar = null;
                };
                _toolbar = toolbar;
            }

            _toolbar.Show();
            _toolbar.RefreshPosition();
            _toolbar.UpdatePage();
            EnsurePageNav();
            UpdateGuard();
        }

        private void HideToolbar()
        {
            if (_toolbar != null) _toolbar.Hide();
            HidePageNav();
            HideGuard();
        }

        private void OpenInk()
        {
            OpenStage(StageMode.Ink);
        }

        private void OpenWhiteboard()
        {
            OpenStage(StageMode.Whiteboard);
        }

        private void OpenOverview()
        {
            OpenStage(StageMode.Overview);
        }

        private void ExitShowNow()
        {
            if (_session == null) return;
            try { _session.ExitShow(); } catch { }
        }

        private void OpenStage(StageMode mode)
        {
            if (!EnsureShowing()) return;

            try
            {
                // 先收起别的悬浮 UI、退出原生笔，再显示覆盖层：
                // 覆盖层盖上之后不再对 PowerPoint 做任何 COM/窗口操作，
                // 避免在覆盖层已盖上的情况下触发 PowerPoint 弹回编辑界面。
                if (_toolbar != null)
                {
                    // 退出 PowerPoint 原生笔，避免它继续抢占鼠标导致覆盖层画不了。
                    _toolbar.ResetPointer();
                    _toolbar.Hide();
                }
                else if (_session != null)
                {
                    _session.SetPointer(PointerMode.None);
                }

                // 覆盖层自带左右翻页，角落小胶囊先隐藏，避免在窄屏上压住工具条。
                HidePageNav();
                // 关闭防误触拦截，确保它不可能拦住覆盖层的操作。
                CloseGuard();

                StageWindow stage = EnsureStage();
                if (stage == null) return;
                stage.ShowMode(mode);

                if (_pageLeft != null) _pageLeft.RefreshPosition();
                if (_pageRight != null) _pageRight.RefreshPosition();
            }
            catch (Exception ex)
            {
                Log.Error("打开演示覆盖层失败", ex);
                Notify("无法打开演示覆盖层：" + ex.Message);
            }
        }

        private StageWindow EnsureStage()
        {
            if (_session == null) return null;
            if (_stage == null)
            {
                StageWindow stage = new StageWindow(_session);
                stage.ClosedByUser += (s, e) =>
                {
                    if (ReferenceEquals(_stage, stage)) ShowToolbarNow();
                };
                _stage = stage;
            }
            return _stage;
        }

        /// <summary>
        /// 放映开始后空闲时预热标注/总览的界面，第一次打开无需现建，减少卡顿。
        /// 只预热 WPF 界面，不导出缩略图，避免影响放映性能和动画。
        /// </summary>
        private void SchedulePreload()
        {
            DispatcherTimer timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1500) };
            timer.Tick += (s, e) =>
            {
                timer.Stop();
                if (_stopping || _session == null || !_session.IsShowActive) return;
                try
                {
                    StageWindow stage = EnsureStage();
                    if (stage != null) stage.Preload();
                }
                catch (Exception ex)
                {
                    Log.Error("预热演示覆盖层失败", ex);
                }
            };
            timer.Start();
        }

        // 托盘 -------------------------------------------------------------
        private void CreateTray()
        {
            _tray = new NotifyIcon
            {
                Text = "PPTService+",
                Icon = GetTrayIcon(),
                Visible = true
            };

            ContextMenuStrip menu = new ContextMenuStrip();
            menu.Items.Add("显示工具条", null, (s, e) => ShowToolbar());
            menu.Items.Add("打开白板", null, (s, e) => OpenWhiteboard());
            menu.Items.Add("幻灯片总览", null, (s, e) => OpenOverview());

            // 逃生开关：即使防误触层盖住了画面，托盘菜单也能把它关掉。
            ToolStripMenuItem guardItem = new ToolStripMenuItem("防误触");
            guardItem.Checked = SettingsStore.Current.GuardEnabled;
            guardItem.Click += (s, e) =>
            {
                SettingsStore.Current.GuardEnabled = guardItem.Checked;
                SettingsStore.Save();
                Post(delegate { UpdateGuard(); });
            };
            _guardTrayItem = guardItem;
            menu.Items.Add(guardItem);

            menu.Items.Add("退出放映", null, (s, e) => ExitShowNow());
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("退出", null, (s, e) => ExitApp());

            _tray.ContextMenuStrip = menu;
            _tray.DoubleClick += (s, e) => ShowToolbar();
        }

        private static System.Drawing.Icon GetTrayIcon()
        {
            try
            {
                // 直接使用 exe 内嵌图标（红底白 P），保证托盘与程序/安装包一致。
                string exe = System.Windows.Forms.Application.ExecutablePath;
                System.Drawing.Icon icon = System.Drawing.Icon.ExtractAssociatedIcon(exe);
                if (icon != null) return icon;
            }
            catch { }
            return System.Drawing.SystemIcons.Application;
        }

        private void Notify(string message)
        {
            try
            {
                if (_tray != null)
                    _tray.ShowBalloonTip(2500, "PPTService+", message, ToolTipIcon.Info);
            }
            catch { }
        }

        // PowerPoint 事件 ---------------------------------------------------
        private void Subscribe()
        {
            if (_subscribed || _session == null || _session.App == null) return;
            try
            {
                _session.App.SlideShowBegin += OnSlideShowBegin;
                _session.App.SlideShowEnd += OnSlideShowEnd;
                _session.App.SlideShowNextSlide += OnSlideShowNextSlide;
                _subscribed = true;
            }
            catch (Exception ex)
            {
                Log.Error("订阅放映事件失败", ex);
            }
        }

        private void Unsubscribe()
        {
            if (!_subscribed || _session == null || _session.App == null) return;
            try
            {
                _session.App.SlideShowBegin -= OnSlideShowBegin;
                _session.App.SlideShowEnd -= OnSlideShowEnd;
                _session.App.SlideShowNextSlide -= OnSlideShowNextSlide;
            }
            catch { }
            _subscribed = false;
        }

        private void OnSlideShowBegin(PowerPoint.SlideShowWindow window)
        {
            PowerPoint.SlideShowWindow captured = window;
            Post(delegate { EnterShow(captured); });
        }

        private void OnSlideShowEnd(PowerPoint.Presentation presentation)
        {
            Log.Info("收到放映结束事件");
            Post(delegate { LeaveShow(); });
        }

        private void OnSlideShowNextSlide(PowerPoint.SlideShowWindow window)
        {
            Post(delegate
            {
                if (_stopping || _session == null || !_session.IsShowActive) return;

                if (_toolbar != null) _toolbar.UpdatePage();
                if (_pageLeft != null) _pageLeft.RefreshPage();
                if (_pageRight != null) _pageRight.RefreshPage();
                if (_stage != null) _stage.HandleSlideChanged(_session.CurrentIndex);
            });
        }

        // 生命周期 ---------------------------------------------------------
        private void Disconnect()
        {
            _missingShow = 0;
            CloseSecondaryWindows();

            if (_toolbar != null)
            {
                ToolbarWindow toolbar = _toolbar;
                _toolbar = null;
                try { toolbar.Close(); } catch { }
            }

            Unsubscribe();

            PowerPointSession session = _session;
            _session = null;
            if (session != null)
            {
                try { session.Dispose(); } catch { }
            }

            Log.Info("与 PowerPoint / WPS 断开");
        }

        private void ExitApp()
        {
            Stop();
            WpfApplication app = WpfApplication.Current;
            if (app != null) app.Shutdown();
        }

        public void Stop()
        {
            if (_stopping) return;
            _stopping = true;

            // 退出前务必关闭防误触覆盖层并卸载鼠标钩子，不残留任何状态。
            CloseGuard();
            Native.InputHook.Release();

            _showTimer.Stop();

            if (_foregroundHook != IntPtr.Zero)
            {
                try { Native.Win32.UnhookWinEvent(_foregroundHook); } catch { }
                _foregroundHook = IntPtr.Zero;
            }
            _foregroundProc = null;

            try { if (_pipe != null) _pipe.Dispose(); } catch { }
            _pipe = null;

            Disconnect();

            if (_tray != null)
            {
                try { _tray.Visible = false; } catch { }
                try { _tray.Dispose(); } catch { }
                _tray = null;
            }

            Log.Info("Overlay 已退出");
        }

        public void Dispose()
        {
            Stop();
        }
    }
}
