using System;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using PPTService.Next.Overlay.Native;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay.UI
{
    public partial class ToolbarWindow : OverlayWindowBase
    {
        private readonly PowerPointSession _session;
        private readonly AppSettings _settings;

        public event Action InkRequested;
        public event Action WhiteboardRequested;
        public event Action OverviewRequested;

        public event Action GuardChanged;

        public ToolbarWindow(PowerPointSession session)
        {
            InitializeComponent();
            _session = session;
            _settings = SettingsStore.Current;
            AttachTo(session.ShowHwnd, session.Bounds, false);
            UpdateColorDot();
            UpdatePage();
            BtnGuard.IsChecked = _settings.GuardEnabled;

            Closed += (s, e) =>
            {
                ColorPopup.IsOpen = false;
                MorePopup.IsOpen = false;
            };

            UseLayoutRounding = true;
        }

        protected override void UpdateCompactPosition()
        {
            if (ShowBounds.Width <= 0 || ShowBounds.Height <= 0)
            {
                // WPS 或特殊环境下拿不到放映窗口位置时，退回主屏工作区。
                Rect work = SystemParameters.WorkArea;
                double panelWidth = Math.Min(1220, Math.Max(900, work.Width - 80));
                double fallbackLeft = work.Left + (work.Width - panelWidth) / 2;
                double fallbackTop = work.Bottom - 64 - 40;
                double fallbackHeight = 64;
                ClampInto(ref fallbackLeft, ref fallbackTop, ref panelWidth, ref fallbackHeight,
                    work.Left, work.Top, work.Width, work.Height);
                Place(fallbackLeft, fallbackTop, panelWidth, fallbackHeight);
                return;
            }

            DpiScale dpi = VisualTreeHelper.GetDpi(this);
            double sx = dpi.DpiScaleX <= 0 ? 1 : dpi.DpiScaleX;
            double sy = dpi.DpiScaleY <= 0 ? 1 : dpi.DpiScaleY;
            double left = ShowBounds.Left / sx;
            double top = ShowBounds.Top / sy;
            double width = ShowBounds.Width / sx;
            double height = ShowBounds.Height / sy;

            double w = Math.Min(1220, Math.Max(900, width - 80));
            double h = 64;
            double x = left + (width - w) / 2;
            double y = top + height - 64 - 26;
            // 屏幕比工具条还窄时缩到屏幕宽度（内容居中，两侧会被窗口裁掉一点），
            // 但窗口本身绝不越界。
            ClampInto(ref x, ref y, ref w, ref h, left, top, width, height);
            Place(x, y, w, h);
        }

        private void Window_MouseEnter(object sender, System.Windows.Input.MouseEventArgs e)
        {
            Win32.EnsureCursorVisible();
        }

        private void ApplyPointer(PointerMode mode)
        {
            _session.SetPointer(mode, mode == PointerMode.Pen ? _settings.PenColor : (Color?)null);
            BtnNativePen.IsChecked = mode == PointerMode.Pen;
            BtnEraser.IsChecked = mode == PointerMode.Eraser;
        }

        private void Select_Click(object sender, RoutedEventArgs e)
        {
            ApplyPointer(PointerMode.None);
        }

        private void NativePen_Click(object sender, RoutedEventArgs e)
        {
            ApplyPointer(BtnNativePen.IsChecked == true ? PointerMode.Pen : PointerMode.None);
            MorePopup.IsOpen = false;
        }

        private void Eraser_Click(object sender, RoutedEventArgs e)
        {
            ApplyPointer(BtnEraser.IsChecked == true ? PointerMode.Eraser : PointerMode.None);
            MorePopup.IsOpen = false;
        }

        private void More_Click(object sender, RoutedEventArgs e)
        {
            MorePopup.IsOpen = !MorePopup.IsOpen;
        }

        private void Ink_Click(object sender, RoutedEventArgs e)
        {
            if (InkRequested != null) InkRequested();
        }

        private void Whiteboard_Click(object sender, RoutedEventArgs e)
        {
            if (WhiteboardRequested != null) WhiteboardRequested();
        }

        private void Overview_Click(object sender, RoutedEventArgs e)
        {
            if (OverviewRequested != null) OverviewRequested();
        }

        private void ExitShow_Click(object sender, RoutedEventArgs e)
        {
            try { _session.ExitShow(); } catch { }
        }

        private void Guard_Click(object sender, RoutedEventArgs e)
        {
            _settings.GuardEnabled = BtnGuard.IsChecked == true;
            SettingsStore.Save();
            var handler = GuardChanged;
            if (handler != null) handler();
        }

        /// <summary>
        /// 外部（托盘菜单等）切换防误触后，同步按钮的勾选状态；不触发 Click，避免循环。
        /// </summary>
        public void SyncGuardState(bool enabled)
        {
            if (BtnGuard.IsChecked != enabled) BtnGuard.IsChecked = enabled;
        }

        public void ResetPointer()
        {
            ApplyPointer(PointerMode.None);
        }

        private void Color_Click(object sender, RoutedEventArgs e)
        {
            ColorPopup.IsOpen = !ColorPopup.IsOpen;
        }

        private void PickColor_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as System.Windows.Controls.Button;
            if (button == null) return;
            string hex = button.Tag as string;
            if (string.IsNullOrEmpty(hex)) return;

            _settings.PenColorHex = hex;
            _settings.InkColorHex = hex;
            SettingsStore.Save();
            UpdateColorDot();
            ColorPopup.IsOpen = false;

            if (BtnNativePen.IsChecked == true)
                _session.SetPointer(PointerMode.Pen, _settings.PenColor);
        }

        private void UpdateColorDot()
        {
            ColorDot.Background = new SolidColorBrush(_settings.PenColor);
        }

        public void UpdatePage()
        {
            try
            {
                int total = _session.SlideCount;
                int current = _session.CurrentIndex;
                PageText.Text = (total <= 0 ? "0 / 0" : current + " / " + total);
            }
            catch
            {
                PageText.Text = "— / —";
            }
        }

        public void RefreshPosition()
        {
            _session.RefreshBounds();
            UpdateCompactPosition();
        }
    }
}
