using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using PPTService.Next.Overlay.Native;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay.UI
{
    public enum StageMode
    {
        None,
        Ink,
        Whiteboard,
        Overview
    }

    /// <summary>
    /// 唯一的全屏覆盖层：批注、白板、总览都在同一个窗口里切换，不再分别打开新窗口。
    /// 覆盖层不激活自己（WS_EX_NOACTIVATE）：抢走前台会让 WPS 暂停放映动画/视频/动图，
    /// 快捷键改由底层键盘钩子拦截转发。
    /// </summary>
    public partial class StageWindow : OverlayWindowBase
    {
        private const int WH_KEYBOARD_LL = 13;
        private const int WM_KEYDOWN = 0x0100;
        private const int WM_SYSKEYDOWN = 0x0104;
        private const int VK_CONTROL = 0x11;

        private const int WH_MOUSE_LL = 14;
        private const int WM_RBUTTONDOWN = 0x0204;
        private const int WM_RBUTTONUP = 0x0205;
        private const int WM_RBUTTONDBLCLK = 0x0206;

        // 关闭覆盖层后继续吞掉 Esc 的宽限期：用户连按/长按 Esc 时，
        // 后续按键不能落到 PowerPoint 里把放映结束掉。
        private DispatcherTimer _hookReleaseTimer;
        private bool _escGrace;

        private readonly PowerPointSession _session;
        private InkOverlayWindow _ink;
        private OverviewWindow _overview;
        private FrameworkElement _inkContent;
        private FrameworkElement _overviewContent;
        private StageMode _mode;
        private bool _closing;
        private DateTime _lastCursorFix;

        private IntPtr _keyboardHook = IntPtr.Zero;
        private readonly KeyboardHookProc _keyboardProc;

        private IntPtr _rightHook = IntPtr.Zero;
        private readonly RightClickHookProc _rightProc;

        public event EventHandler ClosedByUser;

        public StageMode Mode
        {
            get { return _mode; }
        }

        public StageWindow(PowerPointSession session)
        {
            InitializeComponent();
            _session = session;
            _keyboardProc = OnLowLevelKey;
            _rightProc = OnRightClickHook;

            // 不激活、不抢焦点：WPS 保持前台，动画/视频/动图继续播放。
            // 也不挂到放映窗口的 Owner 上：跨进程挂 Owner 会让 WPS 的放映窗口
            // 被系统短暂恢复/重排，表现为打开时闪一下编辑界面。
            AttachTo(session.ShowHwnd, session.Bounds, true, false);
            // 用 0.01 而不是 0：透明度为 0 的层叠窗口像素对鼠标是“穿透”的，
            // 点击会落进 PowerPoint，可能把放映戳回编辑界面；0.01 肉眼不可见但可命中。
            Opacity = 0.01;
            RefreshBounds();

            // 触摸屏/笔长按一个点会被系统判成“按住并保持”→ 右键，
            // 会把正在写的笔画当成右键中断。覆盖层自行处理触控，关闭该手势。
            Stylus.SetIsPressAndHoldEnabled(this, false);
            Stylus.SetIsFlicksEnabled(this, false);

            PreviewKeyDown += OnPreviewKeyDown;
            MouseMove += OnMouseMove;
            Closed += OnClosed;
        }

        public void ShowMode(StageMode mode)
        {
            if (mode == StageMode.None) return;

            // 内容通常已在放映开始后由 Preload 预热好；这里兜底创建。
            Preload();

            if (_mode == mode)
            {
                ShowSmooth();
                EnsureKeyboardHook();
                SyncRightClickGuard();
                return;
            }

            SaveCurrent();
            if (_ink != null) _ink.ClosePopups();

            FrameworkElement content;
            switch (mode)
            {
                case StageMode.Ink:
                case StageMode.Whiteboard:
                    _ink.SetWhiteboard(mode == StageMode.Whiteboard);
                    _ink.SyncToCurrentSlide();
                    content = _inkContent;
                    break;

                case StageMode.Overview:
                    _overview.StartLoading();
                    content = _overviewContent;
                    break;

                default:
                    return;
            }

            _mode = mode;
            Host.Content = content;

            if (!IsVisible) ShowSmooth();
            else
            {
                RefreshBounds();
                try { Win32.SetTopmost(new System.Windows.Interop.WindowInteropHelper(this).Handle); } catch { }
            }
            EnsureKeyboardHook();
            SyncRightClickGuard();
            Win32.EnsureCursorVisible();
        }

        /// <summary>
        /// 后台预热标注/总览的 UI（不显示、不加载缩略图），
        /// 让第一次打开功能时不需要现建界面，减少卡顿和闪烁。
        /// </summary>
        public void Preload()
        {
            if (_ink == null)
            {
                _ink = new InkOverlayWindow(_session);
                _ink.CloseRequested += OnModeCloseRequested;
                _inkContent = Detach(_ink);
            }

            if (_overview == null)
            {
                _overview = new OverviewWindow(_session);
                _overview.CloseRequested += OnModeCloseRequested;
                _overviewContent = Detach(_overview);
            }
        }

        /// <summary>
        /// 无闪烁显示：先把窗口尺寸/位置铺到放映区域，再以 0 透明度显示，
        /// 等布局和内容都就位后的下一帧再淡入。避免打开瞬间看到错位的小窗口。
        /// </summary>
        private void ShowSmooth()
        {
            if (IsVisible) return;

            // 0.01 而非 0：保证窗口从第一帧起就能接住点击，不会穿透到放映窗口。
            Opacity = 0.01;
            RefreshBounds();
            Show();
            RefreshBounds();
            UpdateLayout();

            Dispatcher.BeginInvoke(new Action(() =>
            {
                try
                {
                    RefreshBounds();
                    Opacity = 1;
                }
                catch { }
            }), DispatcherPriority.Loaded);
        }

        public void RequestClose()
        {
            if (_closing) return;
            _closing = true;
            try
            {
                SaveCurrent();
                if (_ink != null) _ink.ClosePopups();
                if (_overview != null) _overview.Reset();
                Host.Content = null;
                _mode = StageMode.None;

                ReleaseKeyboardHook();
                ReleaseRightClickGuard();
                if (IsVisible) Hide();

                var handler = ClosedByUser;
                if (handler != null) handler(this, EventArgs.Empty);
            }
            finally
            {
                _closing = false;
            }
        }

        public void SaveCurrent()
        {
            if ((_mode == StageMode.Ink || _mode == StageMode.Whiteboard) && _ink != null)
                _ink.SaveState();
        }

        public void HandleSlideChanged(int oneBasedIndex)
        {
            if ((_mode == StageMode.Ink || _mode == StageMode.Whiteboard) && _ink != null)
                _ink.HandleSlideChanged(oneBasedIndex);
        }

        private static FrameworkElement Detach(Window window)
        {
            var element = window.Content as FrameworkElement;
            window.Content = null;
            return element;
        }

        private void OnModeCloseRequested(object sender, EventArgs e)
        {
            RequestClose();
        }

        private void OnMouseMove(object sender, MouseEventArgs e)
        {
            if ((DateTime.UtcNow - _lastCursorFix).TotalMilliseconds < 500) return;
            _lastCursorFix = DateTime.UtcNow;
            Win32.EnsureCursorVisible();
        }

        private void OnPreviewKeyDown(object sender, KeyEventArgs e)
        {
            // 兜底：万一某些环境仍把焦点给了覆盖层，快捷键照常工作。
            if (e.Key == Key.Escape)
            {
                RequestClose();
                e.Handled = true;
                return;
            }

            if ((_mode == StageMode.Ink || _mode == StageMode.Whiteboard) && _ink != null)
                _ink.HandleKey(e);
        }

        private void OnClosed(object sender, EventArgs e)
        {
            SaveCurrent();
            if (_overview != null) _overview.Reset();
            if (_hookReleaseTimer != null) _hookReleaseTimer.Stop();
            _escGrace = false;
            UnhookKeyboardNow();
            ReleaseRightClickGuard();

            // 预热出来的内容窗口从不 Show，只能在这里显式关闭：
            // 否则它们注册的鼠标钩子回调（翻页命中）会随着每次打开批注越积越多。
            try { if (_ink != null) { _ink.Close(); _ink = null; } } catch { }
            try { if (_overview != null) { _overview.Close(); _overview = null; } } catch { }
        }

        // 键盘钩子 ---------------------------------------------------------
        private delegate IntPtr KeyboardHookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, KeyboardHookProc proc, IntPtr hMod, uint threadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int key);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandle(string name);

        private void EnsureKeyboardHook()
        {
            if (_hookReleaseTimer != null)
            {
                _hookReleaseTimer.Stop();
            }
            _escGrace = false;

            if (_keyboardHook != IntPtr.Zero) return;
            try
            {
                string module = System.Diagnostics.Process.GetCurrentProcess().MainModule.ModuleName;
                _keyboardHook = SetWindowsHookEx(WH_KEYBOARD_LL, _keyboardProc, GetModuleHandle(module), 0);
                if (_keyboardHook == IntPtr.Zero)
                {
                    Log.Error("安装键盘钩子失败: SetWindowsHookEx 返回 0",
                        new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()));
                }
            }
            catch (Exception ex)
            {
                Log.Error("安装键盘钩子失败", ex);
            }
        }

        private void ReleaseKeyboardHook()
        {
            if (_keyboardHook == IntPtr.Zero) return;

            // 不立即卸载：先保留 800ms 只吞 Esc，吸收用户连按/长按 Esc 的后续按键，
            // 否则它们会传给 PowerPoint 直接结束放映（表现为偶尔“回到编辑界面”）。
            if (_hookReleaseTimer == null)
            {
                _hookReleaseTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(800) };
                _hookReleaseTimer.Tick += (s, e) =>
                {
                    _hookReleaseTimer.Stop();
                    _escGrace = false;
                    UnhookKeyboardNow();
                };
            }
            _escGrace = true;
            _hookReleaseTimer.Stop();
            _hookReleaseTimer.Start();
        }

        private void UnhookKeyboardNow()
        {
            if (_keyboardHook == IntPtr.Zero) return;
            try { UnhookWindowsHookEx(_keyboardHook); } catch { }
            _keyboardHook = IntPtr.Zero;
        }

        private IntPtr OnLowLevelKey(int nCode, IntPtr wParam, IntPtr lParam)
        {
            // 这个回调挂在系统键盘输入链上：抛出去会连带整个系统的输入一起卡顿，
            // 所以任何异常都在这里吞掉，并原样把按键放行。
            try
            {
                if (nCode >= 0 && (wParam == (IntPtr)WM_KEYDOWN || wParam == (IntPtr)WM_SYSKEYDOWN))
                {
                    int vk = Marshal.ReadInt32(lParam);

                    if (_mode == StageMode.None)
                    {
                        // 覆盖层刚关闭的宽限期内继续吞 Esc，防止连按/长按的后续按键
                        // 落到 PowerPoint 里结束放映；其它按键正常放行。
                        if (_escGrace && vk == 0x1B) return (IntPtr)1;
                        return CallNextHookEx(_keyboardHook, nCode, wParam, lParam);
                    }

                    bool ctrl = (GetKeyState(VK_CONTROL) & 0x8000) != 0;
                    bool handled = IsStageKey(vk, ctrl);

                    Dispatcher.BeginInvoke(new Action(() =>
                    {
                        if (_mode == StageMode.None) return;
                        if (vk == 0x1B) RequestClose();
                        else if ((_mode == StageMode.Ink || _mode == StageMode.Whiteboard) && _ink != null)
                            _ink.HandleVkKey(vk, ctrl);
                    }));

                    // 覆盖层自己处理的键直接吞掉，其余按键放行给 WPS。
                    if (handled) return (IntPtr)1;
                }
            }
            catch { }
            return CallNextHookEx(_keyboardHook, nCode, wParam, lParam);
        }

        // 右键屏蔽 ---------------------------------------------------------
        // 触摸屏长按会被系统/放映软件转换成右键：弹出菜单，并让正在写的笔画中断。
        // 批注期间右键没有用途，用低层鼠标钩子把覆盖层区域内的右键全部吞掉。
        private delegate IntPtr RightClickHookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        private struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, RightClickHookProc proc, IntPtr hMod, uint threadId);

        private void SyncRightClickGuard()
        {
            if (_mode == StageMode.Ink || _mode == StageMode.Whiteboard) EnsureRightClickGuard();
            else ReleaseRightClickGuard();
        }

        private void EnsureRightClickGuard()
        {
            if (_rightHook != IntPtr.Zero) return;
            try
            {
                string module = System.Diagnostics.Process.GetCurrentProcess().MainModule.ModuleName;
                _rightHook = SetWindowsHookEx(WH_MOUSE_LL, _rightProc, GetModuleHandle(module), 0);
                if (_rightHook == IntPtr.Zero)
                {
                    Log.Error("安装右键屏蔽钩子失败: SetWindowsHookEx 返回 0",
                        new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()));
                }
            }
            catch (Exception ex)
            {
                Log.Error("安装右键屏蔽钩子失败", ex);
            }
        }

        private void ReleaseRightClickGuard()
        {
            if (_rightHook == IntPtr.Zero) return;
            try { UnhookWindowsHookEx(_rightHook); } catch { }
            _rightHook = IntPtr.Zero;
        }

        private IntPtr OnRightClickHook(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && (_mode == StageMode.Ink || _mode == StageMode.Whiteboard))
                {
                    int msg = wParam.ToInt32();
                    if (msg == WM_RBUTTONDOWN || msg == WM_RBUTTONUP || msg == WM_RBUTTONDBLCLK)
                    {
                        MSLLHOOKSTRUCT data = (MSLLHOOKSTRUCT)Marshal.PtrToStructure(
                            lParam, typeof(MSLLHOOKSTRUCT));

                        RECT rect;
                        if (Win32.TryGetWindowRect(Hwnd, out rect)
                            && data.pt.X >= rect.Left && data.pt.X < rect.Right
                            && data.pt.Y >= rect.Top && data.pt.Y < rect.Bottom)
                        {
                            return (IntPtr)1;
                        }
                    }
                }
            }
            catch { }
            return CallNextHookEx(_rightHook, nCode, wParam, lParam);
        }

        private static bool IsStageKey(int vk, bool ctrl)
        {
            if (vk == 0x1B) return true;                                   // Esc：关闭覆盖层
            if (ctrl && (vk == 0x5A || vk == 0x59)) return true;           // Ctrl+Z / Ctrl+Y
            return vk == 0x22 || vk == 0x27 || vk == 0x20 || vk == 0x0D    // PgDn/→/Space/Enter
                || vk == 0x21 || vk == 0x25 || vk == 0x08;                 // PgUp/←/Backspace
        }
    }
}
