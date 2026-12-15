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

        // 与工具条翻页一致：按下即响应，Click 由 300ms 去重吃掉，避免“要点两下”。
        private DateTime _lastTurnAt = DateTime.MinValue;

        /// <summary>
        /// 鼠标捕获没释放时点击会被送到捕获元素，按钮收不到。
        /// 窗口级 Preview（隧道起点）一定收得到，用 IsMouseOver（按指针实际位置）
        /// 判断落在哪个按钮上，先释放捕获再翻页。
        /// </summary>
        private void Window_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            bool prev = PrevButton.IsMouseOver;
            bool next = NextButton.IsMouseOver;
            if (!prev && !next) return;

            if (Mouse.Captured != null) Mouse.Capture(null);
            Turn(prev ? -1 : 1);
        }

        private void Prev_Press(object sender, MouseButtonEventArgs e) { Turn(-1); }

        private void Next_Press(object sender, MouseButtonEventArgs e) { Turn(1); }

        private void Prev_Click(object sender, RoutedEventArgs e) { Turn(-1); }

        private void Next_Click(object sender, RoutedEventArgs e) { Turn(1); }

        /// <summary>走 PowerPoint 原生语义（页内动画优先），这里只保证这一下不丢。</summary>
        private void Turn(int delta)
        {
            if ((DateTime.UtcNow - _lastTurnAt).TotalMilliseconds < 300) return;
            _lastTurnAt = DateTime.UtcNow;

            if (delta < 0) _session.Previous();
            else _session.Next();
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
