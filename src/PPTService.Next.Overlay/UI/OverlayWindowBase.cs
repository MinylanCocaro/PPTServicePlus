using System;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using PPTService.Next.Overlay.Native;

namespace PPTService.Next.Overlay.UI
{
    /// <summary>
    /// 全局 z 序冻结开关。导出图片这类需要独占屏幕、又会让 PowerPoint 长时间忙的操作期间，
    /// 暂停所有“保持置顶 / 维护层级”的定时器，操作结束后恢复。
    /// 用计数支持嵌套，最外层退出时才真正恢复。
    /// </summary>
    public static class ZOrderGuard
    {
        private static int _depth;

        public static bool Frozen
        {
            get { return _depth > 0; }
        }

        public static void Freeze()
        {
            _depth++;
        }

        public static void Thaw()
        {
            if (_depth > 0) _depth--;
        }
    }

    public abstract class OverlayWindowBase : Window
    {
        protected IntPtr OwnerHandle;
        protected RECT ShowBounds;
        protected bool AllowActivate;
        private bool _fullScreen;
        private DispatcherTimer _topmostTimer;

        /// <summary>是否需要置顶。防误触覆盖层要插到放映窗口正上方而不是置顶，
        /// 保证同为置顶的工具条/翻页按钮始终压在它上面。</summary>
        protected virtual bool UseTopmost
        {
            get { return true; }
        }

        protected OverlayWindowBase()
        {
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            ShowInTaskbar = false;
            Topmost = true;
            ShowActivated = false;
            WindowStartupLocation = WindowStartupLocation.Manual;
            UseLayoutRounding = true;
            SnapsToDevicePixels = true;
        }

        public void AttachTo(IntPtr owner, RECT bounds, bool fullScreen, bool setOwner = true)
        {
            OwnerHandle = owner;
            ShowBounds = bounds;
            _fullScreen = fullScreen;

            if (setOwner && owner != IntPtr.Zero)
            {
                try { new WindowInteropHelper(this).Owner = owner; }
                catch { }
            }

            if (fullScreen)
            {
                Width = 10;
                Height = 10;
            }

            Loaded += (s, e) =>
            {
                ApplyPosition(fullScreen);
                if (AllowActivate)
                {
                    try { Activate(); } catch { }
                }
                StartTopmostKeepAlive();
            };
        }

        /// <summary>
        /// 置顶保持。PowerPoint / WPS 的放映窗口本身就是置顶窗口，它每次被激活、
        /// 每次切页都会把自己的窗口提到置顶组最前面，把工具条和翻页胶囊压到下面；
        /// 而覆盖层带 WS_EX_NOACTIVATE，点击不会把它重新提起来。结果就是第一下
        /// 点在了放映窗口上、第二下才落到按钮上——看起来像“要点两次”。
        /// 这里定时把窗口重新提到置顶组最前（不带 SWP_SHOWWINDOW，不会引起重绘）。
        /// </summary>
        private void StartTopmostKeepAlive()
        {
            if (!UseTopmost || _topmostTimer != null) return;

            _topmostTimer = new DispatcherTimer(DispatcherPriority.Background)
            {
                Interval = TimeSpan.FromMilliseconds(800)
            };
            _topmostTimer.Tick += (s, e) =>
            {
                // 导出图片期间不抢 z 序：反复 SetWindowPos 会让分层窗口不停重绘。
                if (ZOrderGuard.Frozen) return;
                try { Win32.SetTopmost(Hwnd); }
                catch { }
            };
            _topmostTimer.Start();

            Closed += (s, e) =>
            {
                if (_topmostTimer != null) _topmostTimer.Stop();
            };
        }

        protected override void OnSourceInitialized(EventArgs e)
        {
            base.OnSourceInitialized(e);
            try
            {
                IntPtr handle = new WindowInteropHelper(this).Handle;
                int ex = Win32.GetWindowLong(handle, Win32.GWL_EXSTYLE);
                ex |= Win32.WS_EX_TOOLWINDOW;
                if (!AllowActivate) ex |= Win32.WS_EX_NOACTIVATE;
                Win32.SetWindowLong(handle, Win32.GWL_EXSTYLE, ex);
                if (UseTopmost) Win32.SetTopmost(handle);

                HwndSource source = HwndSource.FromHwnd(handle);
                if (source != null) source.AddHook(OnOverlayMessage);
            }
            catch { }
        }

        private const int WM_MOUSEACTIVATE = 0x0021;
        private const int MA_NOACTIVATE = 3;

        /// <summary>
        /// 点击落到我们窗口上时立刻把自己提回置顶组最前，但不激活。
        /// WS_EX_NOACTIVATE 的窗口点击不会被系统抬起，而放映窗口每次被点都会自己抬到前面，
        /// 不补这一下，下一次点击又会落进放映窗口——这就是“要点两次”的循环。
        /// 其余消息一律放行。
        /// </summary>
        private IntPtr OnOverlayMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            if (msg != WM_MOUSEACTIVATE) return IntPtr.Zero;

            if (!ZOrderGuard.Frozen)
            {
                try { if (UseTopmost) Win32.SetTopmost(hwnd); } catch { }
            }
            if (!AllowActivate)
            {
                handled = true;
                return new IntPtr(MA_NOACTIVATE);
            }
            return IntPtr.Zero;
        }

        protected void Place(double left, double top, double width, double height)
        {
            // 位置没变就不要重复 SetWindowPos：WPS 下会引发闪烁。
            if (double.IsNaN(Width) || Math.Abs(Width - width) > 0.5) Width = width;
            if (double.IsNaN(Height) || Math.Abs(Height - height) > 0.5) Height = height;
            if (double.IsNaN(Left) || Math.Abs(Left - left) > 0.5) Left = left;
            if (double.IsNaN(Top) || Math.Abs(Top - top) > 0.5) Top = top;
        }

        /// <summary>
        /// 把窗口矩形夹进容器（一般是放映窗口所在的那块区域）里，
        /// 保证工具条/翻页胶囊这类“固定尺寸小组件”永远不会露出屏幕边界。
        /// 容器比组件还窄时，宁可缩到容器宽度，也不越界。
        /// </summary>
        protected static void ClampInto(ref double left, ref double top, ref double width, ref double height,
            double areaLeft, double areaTop, double areaWidth, double areaHeight)
        {
            if (areaWidth <= 0 || areaHeight <= 0) return;

            if (width > areaWidth) width = areaWidth;
            if (height > areaHeight) height = areaHeight;
            if (left + width > areaLeft + areaWidth) left = areaLeft + areaWidth - width;
            if (top + height > areaTop + areaHeight) top = areaTop + areaHeight - height;
            if (left < areaLeft) left = areaLeft;
            if (top < areaTop) top = areaTop;
        }

        protected void ApplyPosition(bool fullScreen)
        {
            if (!fullScreen)
            {
                UpdateCompactPosition();
                return;
            }

            DpiScale dpi = VisualTreeHelper.GetDpi(this);
            double sx = dpi.DpiScaleX <= 0 ? 1 : dpi.DpiScaleX;
            double sy = dpi.DpiScaleY <= 0 ? 1 : dpi.DpiScaleY;

            if (ShowBounds.Width > 0 && ShowBounds.Height > 0)
            {
                Place(ShowBounds.Left / sx, ShowBounds.Top / sy,
                    ShowBounds.Width / sx, ShowBounds.Height / sy);
            }
            else
            {
                Rect work = SystemParameters.WorkArea;
                Place(work.Left, work.Top, work.Width, work.Height);
            }
        }

        protected virtual void UpdateCompactPosition() { }

        public IntPtr Hwnd
        {
            get
            {
                try { return new WindowInteropHelper(this).Handle; }
                catch { return IntPtr.Zero; }
            }
        }

        public void RefreshBounds()
        {
            if (ZOrderGuard.Frozen) return;

            RECT rect;
            if (Win32.TryGetWindowRect(OwnerHandle, out rect))
            {
                ShowBounds = rect;
                ApplyPosition(_fullScreen);
            }
        }
    }
}
