using System;
using System.Runtime.InteropServices;

namespace PPTService.Next.Overlay.Native
{
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;

        public int Width { get { return Right - Left; } }
        public int Height { get { return Bottom - Top; } }
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct POINT
    {
        public int X;
        public int Y;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct CURSORINFO
    {
        public int cbSize;
        public int flags;
        public IntPtr hCursor;
        public POINT ptScreenPos;
    }

    internal static class Win32
    {
        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_NOACTIVATE = 0x08000000;
        public const int WS_EX_TOPMOST = 0x00000008;

        public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);

        public delegate bool EnumChildProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool EnumChildWindows(IntPtr hWndParent, EnumChildProc proc, IntPtr lParam);

        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc proc, IntPtr lParam);

        public delegate void WinEventDelegate(IntPtr hWinEventHook, uint eventType, IntPtr hwnd,
            int idObject, int idChild, uint idEventThread, uint ms);

        public const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
        public const uint WINEVENT_OUTOFCONTEXT = 0x0000;

        [DllImport("user32.dll")]
        public static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc,
            WinEventDelegate lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);

        [DllImport("user32.dll")]
        public static extern bool UnhookWinEvent(IntPtr hWinEventHook);

        /// <summary>
        /// 取消窗口的 WM_TOUCH 接收。WPS/PPT 的触摸翻页、双指缩放走的是
        /// RegisterTouchWindow 注册的 WM_TOUCH/WM_GESTURE 通道，完全绕过
        /// WM_POINTER 和鼠标钩子；注销后触摸会回到默认的 WM_POINTER 路由，
        /// 才能被 RegisterPointerInputTarget 重定向拦截。
        /// </summary>
        [DllImport("user32.dll")]
        public static extern bool UnregisterTouchWindow(IntPtr hWnd);

        public const uint TWF_FINETOUCH = 0x00000001;

        /// <summary>把窗口注册为触摸接收窗口：触摸以 WM_TOUCH 原始消息发来。</summary>
        [DllImport("user32.dll")]
        public static extern bool RegisterTouchWindow(IntPtr hWnd, uint flags);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        public const uint GW_HWNDPREV = 3;
        public const uint GW_HWNDNEXT = 2;

        [DllImport("user32.dll")]
        public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetTopWindow(IntPtr hWnd);

        /// <summary>
        /// 判断 a 是否在 z 序上位于 b 之上。用于按需重排层级：
        /// 只有当防误触层真的被放映窗口盖住时才重新置顶，避免高频反复
        /// SetWindowPos 造成的闪烁。
        /// </summary>
        public static bool IsWindowAbove(IntPtr a, IntPtr b)
        {
            if (a == IntPtr.Zero || b == IntPtr.Zero) return false;
            if (a == b) return true;

            IntPtr h = GetTopWindow(IntPtr.Zero);
            int limit = 4096;
            while (h != IntPtr.Zero && limit-- > 0)
            {
                if (h == a) return true;
                if (h == b) return false;
                h = GetWindow(h, GW_HWNDNEXT);
            }
            return false;
        }

        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_SHOWWINDOW = 0x0040;
        public const uint SWP_NOOWNERZORDER = 0x0200;

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int x, int y, int cx, int cy, uint flags);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        public const int SW_RESTORE = 9;

        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        public const int CURSOR_SHOWING = 0x00000001;
        private const int IDC_ARROW = 32512;

        [DllImport("user32.dll")]
        private static extern int ShowCursor(bool bShow);

        [DllImport("user32.dll")]
        private static extern bool GetCursorInfo(ref CURSORINFO pci);

        [DllImport("user32.dll")]
        private static extern IntPtr LoadCursor(IntPtr hInstance, int lpCursorName);

        [DllImport("user32.dll")]
        private static extern IntPtr SetCursor(IntPtr hCursor);

        /// <summary>
        /// PowerPoint 放映会把系统光标隐藏；覆盖层显示时把它强制恢复为箭头。
        /// </summary>
        public static void EnsureCursorVisible()
        {
            try
            {
                CURSORINFO info = new CURSORINFO();
                info.cbSize = Marshal.SizeOf(typeof(CURSORINFO));
                bool showing = GetCursorInfo(ref info) && (info.flags & CURSOR_SHOWING) != 0;
                if (!showing)
                {
                    for (int i = 0; i < 8; i++)
                    {
                        if (ShowCursor(true) >= 0) break;
                    }
                }
            }
            catch { }
        }

        public static void MakeNoActivate(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            int ex = GetWindowLong(hwnd, GWL_EXSTYLE);
            SetWindowLong(hwnd, GWL_EXSTYLE, ex | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE);
        }

        public static void SetTopmost(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            // 不要带 SWP_SHOWWINDOW：WPS 放映时反复 Show 会造成整窗重绘闪烁。
            SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
        }

        [DllImport("user32.dll")]
        public static extern bool IsWindow(IntPtr hWnd);

        public static bool TryGetWindowRect(IntPtr hwnd, out RECT rect)
        {
            rect = default(RECT);
            if (hwnd == IntPtr.Zero) return false;
            try { return GetWindowRect(hwnd, out rect); }
            catch { return false; }
        }
    }
}
