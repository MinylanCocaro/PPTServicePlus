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

            // 应用级鼠标钩子按屏幕坐标判定点击，不再依赖窗口是否被放映窗口盖住。
            InputHook.LeftDown += TryTurnAt;
            Closed += (s, e) => InputHook.LeftDown -= TryTurnAt;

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

        // 与工具条翻页一致：点击位置由全局钩子按屏幕矩形判定（不依赖窗口层级），
        // 钩子吞掉这一下后 WPF 不会再收到 Click，所以不存在“按下+抬起各翻一次”的重复。
        /// <summary>钩子回调：只做矩形比较，真正的翻页丢回 Dispatcher 执行。</summary>
        private bool TryTurnAt(int x, int y)
        {
            if (!IsVisible) return false;
            // 导出图片期间不接管点击：那时前台是保存对话框，翻页也不该响应。
            if (ZOrderGuard.Frozen) return false;

            int delta = 0;
            if (HitTest(PrevButton, x, y)) delta = -1;
            else if (HitTest(NextButton, x, y)) delta = 1;
            if (delta == 0) return false;

            Dispatcher.BeginInvoke(new Action(() => Turn(delta)), DispatcherPriority.Input);
            return true;
        }

        /// <summary>
        /// 屏幕物理像素命中判定。两个角点都走 PointToScreen：
        /// 这一步同时包含 DPI 换算和祖先变换（工具条在 Viewbox 里会被等比缩放），
        /// 用 ActualWidth 乘 DPI 会在缩放过的工具条上算大一圈，压到旁边的按钮。
        /// </summary>
        internal static bool HitTest(FrameworkElement element, int x, int y)
        {
            try
            {
                if (element == null || !element.IsVisible || !element.IsEnabled) return false;
                if (element.ActualWidth <= 0 || element.ActualHeight <= 0) return false;

                Point p0 = element.PointToScreen(new Point(0, 0));
                Point p1 = element.PointToScreen(new Point(element.ActualWidth, element.ActualHeight));
                double left = Math.Min(p0.X, p1.X);
                double top = Math.Min(p0.Y, p1.Y);
                double right = Math.Max(p0.X, p1.X);
                double bottom = Math.Max(p0.Y, p1.Y);
                if (right - left < 1 || bottom - top < 1) return false;

                return x >= left && x < right && y >= top && y < bottom;
            }
            catch { return false; }
        }

        // 鼠标点击正常由钩子发起翻页；WPF 仍然可能为同一次物理点击补发 Click
        // （触摸提升、钩子链上更靠前的钩子先放行等），这里必须让开，否则一次点击翻两页。
        private void Prev_Click(object sender, RoutedEventArgs e)
        {
            if (InputHook.ShouldIgnoreUiClick()) return;
            Turn(-1);
        }

        private void Next_Click(object sender, RoutedEventArgs e)
        {
            if (InputHook.ShouldIgnoreUiClick()) return;
            Turn(1);
        }

        /// <summary>走 PowerPoint 原生语义（页内动画优先），这里只保证这一下不丢。</summary>
        private void Turn(int delta)
        {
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
