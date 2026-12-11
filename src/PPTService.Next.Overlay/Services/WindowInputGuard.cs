using System;
using System.Runtime.InteropServices;
using System.Windows.Interop;
using PPTService.Next.Overlay.Native;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>
    /// 防误触的输入屏蔽实现：
    ///
    /// 1) 全局 WH_MOUSE_LL 钩子：吞掉放映区域内的点击/滚轮。
    ///
    /// 2) WM_TOUCH 通道注销：枚举放映软件进程的**全部顶层窗口**及其子窗口
    ///    （触摸接收窗口可能是同进程的独立透明窗口，不在放映窗口的子窗口树里），
    ///    逐个 UnregisterTouchWindow，堵住 WM_TOUCH/WM_GESTURE 老通道。
    ///
    /// 3) 指针目标抢占（仅管理员权限时）：PowerPoint 会用 RegisterPointerInputTarget
    ///    全局注册 PT_TOUCH，触摸绕过窗口 z 序直接路由给 PPT。普通权限注册会
    ///    返回 ERROR_ACCESS_DENIED(5)，所以只有以管理员运行时才尝试；
    ///    成功后触摸被吸到本程序的隐藏接收窗口吞掉，落在本工具 UI 上的转成
    ///    一次鼠标点击。
    ///
    /// 4) GuardWindow 覆盖窗口（topmost + 高频重排）：吞掉 z 序命中的鼠标/触摸。
    /// </summary>
    public static class WindowInputGuard
    {
        private const int WH_MOUSE_LL = 14;

        private const int WM_LBUTTONDOWN = 0x0201;
        private const int WM_LBUTTONUP = 0x0202;
        private const int WM_LBUTTONDBLCLK = 0x0203;
        private const int WM_RBUTTONDOWN = 0x0204;
        private const int WM_RBUTTONUP = 0x0205;
        private const int WM_RBUTTONDBLCLK = 0x0206;
        private const int WM_MBUTTONDOWN = 0x0207;
        private const int WM_MBUTTONUP = 0x0208;
        private const int WM_MBUTTONDBLCLK = 0x0209;
        private const int WM_MOUSEWHEEL = 0x020A;
        private const int WM_XBUTTONDOWN = 0x020B;
        private const int WM_XBUTTONUP = 0x020C;
        private const int WM_MOUSEHWHEEL = 0x020E;

        private const int WM_POINTERUPDATE = 0x0245;
        private const int WM_POINTERDOWN = 0x0246;
        private const int WM_POINTERUP = 0x0247;
        private const int WM_POINTERENTER = 0x0249;
        private const int WM_POINTERLEAVE = 0x024A;

        private const ushort PT_TOUCH = 2;
        private const ushort PT_PEN = 3;

        private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
        private const uint MOUSEEVENTF_LEFTUP = 0x0004;

        [StructLayout(LayoutKind.Sequential)]
        private struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINTER_INFO
        {
            public uint pointerType;
            public uint pointerId;
            public uint frameId;
            public uint pointerFlags;
            public IntPtr sourceDevice;
            public IntPtr hwndTarget;
            public POINT ptPixelLocation;
            public POINT ptHimetricLocation;
            public POINT ptPixelLocationRaw;
            public POINT ptHimetricLocationRaw;
            public uint dwTime;
            public uint historyCount;
            public int InputState;
            public uint dwKeyStates;
            public ulong PerformanceCount;
            public int ButtonChangeType;
        }

        private delegate IntPtr MouseHookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, MouseHookProc proc, IntPtr hMod, uint threadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern IntPtr WindowFromPoint(POINT pt);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandle(string name);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetPointerInfo(uint pointerId, out POINTER_INFO info);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool RegisterPointerInputTarget(IntPtr hwnd, ushort pointerType);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnregisterPointerInputTarget(IntPtr hwnd, ushort pointerType);

        [DllImport("user32.dll")]
        private static extern bool SetCursorPos(int x, int y);

        [DllImport("user32.dll")]
        private static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extraInfo);

        private static IntPtr _hook = IntPtr.Zero;
        private static MouseHookProc _proc;
        private static RECT _bounds;
        private static uint _ownPid;
        private static bool _hookErrorLogged;
        private static HwndSource _sink;
        private static IntPtr _sinkHwnd = IntPtr.Zero;
        private static bool _touchRegistered;
        private static bool _penRegistered;
        private static bool _isAdmin;

        public static bool IsActive
        {
            get { return _hook != IntPtr.Zero; }
        }

        /// <summary>开启防误触。</summary>
        public static void Apply(IntPtr showHwnd, RECT bounds)
        {
            _bounds = bounds;
            _ownPid = (uint)System.Diagnostics.Process.GetCurrentProcess().Id;
            _isAdmin = IsUserAnAdmin();
            _hookErrorLogged = false;

            if (_hook == IntPtr.Zero)
            {
                try
                {
                    _proc = OnMouseHook;
                    _hook = SetWindowsHookEx(WH_MOUSE_LL, _proc, GetModuleHandle(null), 0);
                    if (_hook == IntPtr.Zero && !_hookErrorLogged)
                    {
                        _hookErrorLogged = true;
                        Log.Error("防误触：安装鼠标钩子失败（错误码 " + Marshal.GetLastWin32Error() + "）");
                    }
                }
                catch (Exception ex)
                {
                    if (!_hookErrorLogged)
                    {
                        _hookErrorLogged = true;
                        Log.Error("防误触：安装鼠标钩子失败", ex);
                    }
                }
            }

            BlockNativeTouch(showHwnd);

            if (_isAdmin)
            {
                EnsureSink();
                RegisterPointerTarget(PT_TOUCH, ref _touchRegistered, "触摸");
                RegisterPointerTarget(PT_PEN, ref _penRegistered, "笔");
            }

            Log.Info("防误触已开启（管理员=" + _isAdmin + "，鼠标钩子=" + (_hook != IntPtr.Zero)
                     + "，触摸=" + (_isAdmin ? (_touchRegistered ? "指针抢占" : "抢占失败") : "覆盖窗口+WM_TOUCH 注销") + "）");
        }

        /// <summary>放映窗口位置变化时刷新拦截区域；钩子掉了就重装。</summary>
        public static void Refresh(IntPtr showHwnd, RECT bounds)
        {
            _bounds = bounds;
            if (_hook == IntPtr.Zero)
            {
                Apply(showHwnd, bounds);
                return;
            }

            // 静默维护（不刷日志）：
            // PPT 可能重新注册 WM_TOUCH 通道 / 新建触摸窗口，每轮同步再堵一次。
            BlockNativeTouch(showHwnd);

            if (_isAdmin)
            {
                EnsureSink();
                if (!_touchRegistered)
                    RegisterPointerTarget(PT_TOUCH, ref _touchRegistered, "触摸");
                if (!_penRegistered)
                    RegisterPointerTarget(PT_PEN, ref _penRegistered, "笔");
            }
        }

        /// <summary>关闭防误触：全部还原，PPT 立即恢复全部交互。</summary>
        public static void Clear()
        {
            if (_hook != IntPtr.Zero)
            {
                try { UnhookWindowsHookEx(_hook); } catch { }
                _hook = IntPtr.Zero;
            }

            if (_sinkHwnd != IntPtr.Zero)
            {
                if (_touchRegistered)
                {
                    try { UnregisterPointerInputTarget(_sinkHwnd, PT_TOUCH); } catch { }
                }
                if (_penRegistered)
                {
                    try { UnregisterPointerInputTarget(_sinkHwnd, PT_PEN); } catch { }
                }
            }
            _touchRegistered = false;
            _penRegistered = false;

            if (_sink != null)
            {
                try { _sink.RemoveHook(SinkHook); } catch { }
                try { _sink.Dispose(); } catch { }
                _sink = null;
            }
            _sinkHwnd = IntPtr.Zero;
        }

        private static bool IsUserAnAdmin()
        {
            try
            {
                using (var id = System.Security.Principal.WindowsIdentity.GetCurrent())
                {
                    var p = new System.Security.Principal.WindowsPrincipal(id);
                    return p.IsInRole(System.Security.Principal.WindowsBuiltInRole.Administrator);
                }
            }
            catch
            {
                return false;
            }
        }

        private static void RegisterPointerTarget(ushort type, ref bool flag, string name)
        {
            if (_sinkHwnd == IntPtr.Zero) return;
            try
            {
                flag = RegisterPointerInputTarget(_sinkHwnd, type);
                if (!flag && !_hookErrorLogged)
                    Log.Error("防误触：" + name + "拦截注册失败（错误码 " + Marshal.GetLastWin32Error() + "）");
            }
            catch (Exception ex)
            {
                if (!_hookErrorLogged)
                    Log.Error("防误触：" + name + "拦截注册失败", ex);
            }
        }

        /// <summary>
        /// 注销放映软件进程内所有窗口的 WM_TOUCH 通道。
        /// 触摸接收窗口可能是同进程的独立顶层窗口（不在放映窗口的子窗口树里），
        /// 所以用 EnumWindows 全量枚举 + 每个窗口再枚举子窗口。
        /// </summary>
        private static void BlockNativeTouch(IntPtr showHwnd)
        {
            if (showHwnd == IntPtr.Zero) return;

            uint showPid;
            Win32.GetWindowThreadProcessId(showHwnd, out showPid);
            if (showPid == 0) return;

            try
            {
                Win32.EnumWindows((h, l) =>
                {
                    uint pid;
                    Win32.GetWindowThreadProcessId(h, out pid);
                    if (pid != showPid) return true;

                    try { Win32.UnregisterTouchWindow(h); } catch { }
                    Win32.EnumChildWindows(h, (c, _) =>
                    {
                        try { Win32.UnregisterTouchWindow(c); } catch { }
                        return true;
                    }, IntPtr.Zero);
                    return true;
                }, IntPtr.Zero);
            }
            catch { }
        }

        private static bool InShowArea(POINT pt)
        {
            RECT r = _bounds;
            return r.Width > 0 && r.Height > 0
                   && pt.X >= r.Left && pt.X < r.Right
                   && pt.Y >= r.Top && pt.Y < r.Bottom;
        }

        private static bool IsOwnUi(POINT pt)
        {
            try
            {
                IntPtr hwnd = WindowFromPoint(pt);
                if (hwnd == IntPtr.Zero) return false;
                uint pid;
                Win32.GetWindowThreadProcessId(hwnd, out pid);
                return pid == _ownPid;
            }
            catch
            {
                return false;
            }
        }

        private static bool IsMouseKeyMessage(int msg)
        {
            switch (msg)
            {
                case WM_LBUTTONDOWN:
                case WM_LBUTTONUP:
                case WM_LBUTTONDBLCLK:
                case WM_RBUTTONDOWN:
                case WM_RBUTTONUP:
                case WM_RBUTTONDBLCLK:
                case WM_MBUTTONDOWN:
                case WM_MBUTTONUP:
                case WM_MBUTTONDBLCLK:
                case WM_MOUSEWHEEL:
                case WM_MOUSEHWHEEL:
                case WM_XBUTTONDOWN:
                case WM_XBUTTONUP:
                    return true;
                default:
                    return false;
            }
        }

        private static IntPtr OnMouseHook(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && IsMouseKeyMessage(wParam.ToInt32()))
                {
                    MSLLHOOKSTRUCT data = (MSLLHOOKSTRUCT)Marshal.PtrToStructure(
                        lParam, typeof(MSLLHOOKSTRUCT));

                    if (InShowArea(data.pt) && !IsOwnUi(data.pt))
                        return (IntPtr)1;
                }
            }
            catch { }

            return CallNextHookEx(_hook, nCode, wParam, lParam);
        }

        private static void EnsureSink()
        {
            if (_sink != null) return;

            try
            {
                var parameters = new HwndSourceParameters("PPTService.Next.GuardSink")
                {
                    Width = 1,
                    Height = 1,
                    PositionX = -32000,
                    PositionY = -32000,
                    WindowStyle = unchecked((int)0x90000000), // WS_POPUP | WS_VISIBLE
                    ExtendedWindowStyle = 0x00000080 | 0x08000000 // TOOLWINDOW | NOACTIVATE
                };

                _sink = new HwndSource(parameters);
                _sink.AddHook(SinkHook);
                _sinkHwnd = _sink.Handle;
            }
            catch (Exception ex)
            {
                Log.Error("防误触：创建触摸接收窗口失败", ex);
            }
        }

        private static IntPtr SinkHook(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            switch (msg)
            {
                case WM_POINTERDOWN:
                    handled = true;
                    try
                    {
                        uint id = (uint)(wParam.ToInt64() & 0xFFFF); // GET_POINTERID_WPARAM
                        POINTER_INFO info;
                        if (GetPointerInfo(id, out info))
                        {
                            // 落在本工具 UI 上的触摸转成一次鼠标点击；其余全部吞掉。
                            if (IsOwnUi(info.ptPixelLocation))
                                Tap(info.ptPixelLocation);
                        }
                    }
                    catch { }
                    return IntPtr.Zero;

                case WM_POINTERUP:
                case WM_POINTERUPDATE:
                case WM_POINTERENTER:
                case WM_POINTERLEAVE:
                    handled = true;
                    return IntPtr.Zero;
            }

            return IntPtr.Zero;
        }

        private static void Tap(POINT pt)
        {
            try
            {
                SetCursorPos(pt.X, pt.Y);
                mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, UIntPtr.Zero);
                mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, UIntPtr.Zero);
            }
            catch { }
        }
    }
}
