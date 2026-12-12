using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using PPTService.Next.Overlay.Native;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay.UI
{
    public enum PageSide
    {
        Left,
        Right
    }

    public partial class PageNavWindow : OverlayWindowBase
    {
        private readonly PowerPointSession _session;
        private readonly PageSide _side;

        public PageNavWindow(PowerPointSession session, PageSide side)
        {
            InitializeComponent();
            _session = session;
            _side = side;
            AttachTo(session.ShowHwnd, session.Bounds, false);
            RefreshPage();
        }

        protected override void UpdateCompactPosition()
        {
            double left, top, width, height;
            if (ShowBounds.Width <= 0 || ShowBounds.Height <= 0)
            {
                Rect work = SystemParameters.WorkArea;
                left = work.Left;
                top = work.Top;
                width = work.Width;
                height = work.Height;
            }
            else
            {
                DpiScale dpi = VisualTreeHelper.GetDpi(this);
                double sx = dpi.DpiScaleX <= 0 ? 1 : dpi.DpiScaleX;
                double sy = dpi.DpiScaleY <= 0 ? 1 : dpi.DpiScaleY;
                left = ShowBounds.Left / sx;
                top = ShowBounds.Top / sy;
                width = ShowBounds.Width / sx;
                height = ShowBounds.Height / sy;
            }

            // 与底部工具条同一基线、同一高度：左右两端各放一个小胶囊。
            // 窄屏时工具条会更靠近两侧，翻页胶囊上移一行避免压住工具条。
            double lift = width < 980 ? 64 : 0;
            double navW = 106;
            double navH = 64;
            double navLeft = _side == PageSide.Left ? left + 22 : left + width - navW - 22;
            double navTop = top + height - navH - 26 - lift;
            // 夹进放映窗口范围：窗口再窄，胶囊也不会跑到屏幕外。
            ClampInto(ref navLeft, ref navTop, ref navW, ref navH, left, top, width, height);
            Place(navLeft, navTop, navW, navH);
        }

        public void RefreshPosition()
        {
            try
            {
                _session.RefreshBounds();
                ShowBounds = _session.Bounds;
            }
            catch { }
            UpdateCompactPosition();
        }

        public void RefreshPage()
        {
            try
            {
                // 不能按“是否最后一页”禁用：同一页里还有动画/分步，Next 仍需推进步骤。
                bool active = _session.SlideCount > 0;
                PrevButton.IsEnabled = active;
                NextButton.IsEnabled = active;
            }
            catch { }
        }

        private void Prev_Click(object sender, RoutedEventArgs e)
        {
            _session.Previous();
            ScheduleRefresh();
        }

        private void Next_Click(object sender, RoutedEventArgs e)
        {
            _session.Next();
            ScheduleRefresh();
        }

        private void ScheduleRefresh()
        {
            DispatcherTimer timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(160) };
            timer.Tick += (s, e) =>
            {
                timer.Stop();
                RefreshPage();
            };
            timer.Start();
        }

        private void Window_MouseEnter(object sender, MouseEventArgs e)
        {
            Win32.EnsureCursorVisible();
        }
    }
}
