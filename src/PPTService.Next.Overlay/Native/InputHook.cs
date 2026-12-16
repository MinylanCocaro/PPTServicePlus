using System;
using System.Runtime.InteropServices;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay.Native
{
    /// <summary>
    /// 应用级低级鼠标钩子：只关心“左键按下”这一个消息。
    ///
    /// 为什么需要它：覆盖层是不激活的置顶窗口（WS_EX_NOACTIVATE + TOPMOST），
    /// 而放映窗口本身也是置顶窗口，PowerPoint/WPS 在切页、播动画、恢复激活时
    /// 会把自己的窗口重新提到置顶组最前面。那一瞬间覆盖层被压在下面，
    /// 点击就落进了放映窗口——表现就是“翻页要点两下”。
    ///
    /// 钩子在系统把消息投递给任何窗口之前就能看到点击坐标，因此只要点在我们
    /// 自己的按钮矩形内，就由界面消费掉并返回 1 吞掉这条消息，
    /// 完全不依赖窗口层级、激活状态和 WPF 的路由/捕获。
    /// </summary>
    public static class InputHook
    {
        private const int WH_MOUSE_LL = 14;
        private const int WM_LBUTTONDOWN = 0x0201;
        private const int WM_LBUTTONUP = 0x0202;

        // 按下被我们吞掉之后，紧随其后的抬起也要一起吞：
        // 否则放映窗口会收到一个没有按下的“落单抬起”，可能被当成一次点击。
        private static bool _swallowUp;

        // 同一次物理点击的“已处理”护栏。钩子消费了按下之后，WPF 侧仍然可能收到
        // 同一个点击的 Click（触摸提升为鼠标事件、钩子链上更靠前的钩子先拦截等），
        // 界面再响应一次就会翻两页。护栏在对应的抬起之后保留很短的一段时间。
        private static bool _guardArmed;
        private static int _guardUntilTick;
        // UI 线程忙的时候 Click 可能晚一点才被处理，护栏留宽一点；
        // 期间如果有新的按下，护栏会被重新评估（消费则续期，不消费则立即清零）。
        private const int UiGuardMs = 600;

        private delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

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
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc proc, IntPtr hMod, uint threadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandle(string name);

        private static IntPtr _hook;
        // 必须持有委托引用：一旦被 GC 回收，系统回调进来就是野指针。
        private static HookProc _proc;

        /// <summary>
        /// 左键按下。参数是屏幕物理像素坐标；返回 true 表示这次点击已被界面消费，
        /// 钩子会吞掉消息，不再传给放映窗口。
        /// 实现方必须足够快（只做矩形比较），真正的翻页放到 Dispatcher 里执行。
        /// </summary>
        public static Func<int, int, bool> LeftDown;

        public static bool IsInstalled
        {
            get { return _hook != IntPtr.Zero; }
        }

        /// <summary>
        /// 界面侧（WPF Click）要不要忽略这一次点击。
        /// 钩子消费了按下之后，同一次物理点击仍可能补发一个 Click（触摸提升为鼠标事件、
        /// 钩子链上更靠前的钩子先放行等），界面再响应一次就翻两页。
        /// 护栏只由“钩子消费过按下”打开，且在对应抬起后 600ms 内有效，
        /// 所以钩子不在时（安装失败 / 被系统摘掉）按钮照常由 Click 兜底，不会失灵。
        /// </summary>
        public static bool ShouldIgnoreUiClick()
        {
            return unchecked(Environment.TickCount - _guardUntilTick) < 0;
        }

        public static void Ensure()
        {
            if (_hook != IntPtr.Zero) return;
            try
            {
                _proc = OnHook;
                string module = System.Diagnostics.Process.GetCurrentProcess().MainModule.ModuleName;
                _hook = SetWindowsHookEx(WH_MOUSE_LL, _proc, GetModuleHandle(module), 0);
                if (_hook == IntPtr.Zero)
                {
                    Log.Error("安装鼠标钩子失败: SetWindowsHookEx 返回 0",
                        new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()));
                }
            }
            catch (Exception ex)
            {
                Log.Error("安装鼠标钩子失败", ex);
            }
        }

        public static void Release()
        {
            if (_hook == IntPtr.Zero) return;
            try { UnhookWindowsHookEx(_hook); } catch { }
            _hook = IntPtr.Zero;
            _proc = null;
            _swallowUp = false;
            _guardArmed = false;
            _guardUntilTick = 0;
        }

        /// <summary>
        /// 重新安装（自愈）。低级鼠标钩子的回调跑在装钩子的线程上：这个线程如果被
        /// PowerPoint 的 COM 调用卡住超过系统阈值（LowLevelHooksTimeout，默认约 300ms），
        /// Windows 会**静默卸载**钩子且不通知任何人。表现就是“用了一会儿之后又开始点两下”。
        ///
        /// 必须先卸旧的再装新的：同时存在两个钩子时，一次点击会进两次回调，
        /// 一次点击翻两页。中间的空窗只有几个微秒，落在空窗里的点击会退回到
        /// WPF 的 Click（见 ShouldIgnoreUiClick），不会丢。
        /// </summary>
        public static void Renew()
        {
            IntPtr old = _hook;
            _hook = IntPtr.Zero;
            if (old != IntPtr.Zero)
            {
                try { UnhookWindowsHookEx(old); } catch { }
            }
            Ensure();
        }

        private static IntPtr OnHook(int nCode, IntPtr wParam, IntPtr lParam)
        {
            // 这个回调挂在系统输入链上：抛异常会连带整个系统的鼠标一起卡顿，
            // 所以任何异常都吞掉并原样放行。
            try
            {
                if (nCode >= 0)
                {
                    int msg = wParam.ToInt32();
                    if (msg == WM_LBUTTONUP)
                    {
                        if (_swallowUp)
                        {
                            _swallowUp = false;
                            _guardArmed = false;
                            _guardUntilTick = Environment.TickCount + UiGuardMs;
                            return (IntPtr)1;
                        }
                        // 按下是我们消费的、抬起却没吞掉：界面侧仍可能补一次 Click，护栏照常打开。
                        if (_guardArmed)
                        {
                            _guardArmed = false;
                            _guardUntilTick = Environment.TickCount + UiGuardMs;
                        }
                    }
                    else if (msg == WM_LBUTTONDOWN)
                    {
                        bool consumed = false;
                        Func<int, int, bool> handler = LeftDown;
                        if (handler != null)
                        {
                            MSLLHOOKSTRUCT data = (MSLLHOOKSTRUCT)Marshal.PtrToStructure(
                                lParam, typeof(MSLLHOOKSTRUCT));

                            Delegate[] list = handler.GetInvocationList();
                            for (int i = 0; i < list.Length; i++)
                            {
                                var fn = list[i] as Func<int, int, bool>;
                                if (fn != null && fn(data.pt.X, data.pt.Y)) { consumed = true; break; }
                            }
                        }

                        _swallowUp = consumed;
                        if (consumed)
                        {
                            _guardArmed = true;
                            return (IntPtr)1;
                        }

                        // 这一下不是我们消费的：界面侧的 Click 照常处理，护栏必须让开。
                        _guardArmed = false;
                        _guardUntilTick = 0;
                    }
                }
            }
            catch { }
            return CallNextHookEx(_hook, nCode, wParam, lParam);
        }
    }
}
