using System;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using PPTService.Next.Overlay.Native;

namespace PPTService.Next.Overlay.UI
{
    public abstract class OverlayWindowBase : Window
    {
        protected IntPtr OwnerHandle;
        protected RECT ShowBounds;
        protected bool AllowActivate;
        private bool _fullScreen;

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
            }
            catch { }
        }

        protected void Place(double left, double top, double width, double height)
        {
            // 位置没变就不要重复 SetWindowPos：WPS 下会引发闪烁。
            if (double.IsNaN(Width) || Math.Abs(Width - width) > 0.5) Width = width;
            if (double.IsNaN(Height) || Math.Abs(Height - height) > 0.5) Height = height;
            if (double.IsNaN(Left) || Math.Abs(Left - left) > 0.5) Left = left;
            if (double.IsNaN(Top) || Math.Abs(Top - top) > 0.5) Top = top;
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
            RECT rect;
            if (Win32.TryGetWindowRect(OwnerHandle, out rect))
            {
                ShowBounds = rect;
                ApplyPosition(_fullScreen);
            }
        }
    }
}
