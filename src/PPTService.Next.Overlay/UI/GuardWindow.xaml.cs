using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using PPTService.Next.Overlay.Native;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay.UI
{
    /// <summary>
    /// 防误触蒙版：除工具条/左右翻页按钮区域外，整屏盖一层几乎不可见的输入蒙版。
    ///
    /// 触摸拦截的关键点：
    /// 1) 蒙版像素 alpha&gt;0（#03000000，约 1% 黑），鼠标/触摸命中测试都不会穿透。
    /// 2) UI 区域在蒙版上挖空（像素 alpha=0），输入直接落到工具条/翻页按钮上，
    ///    所以开启防误触后 UI 始终可控、也能把防误触关掉。
    /// 3) 窗口注册为触摸接收窗口（RegisterTouchWindow + TWF_FINETOUCH），
    ///    触摸以 WM_TOUCH 消息发给本窗口，WPF 处理并终结于此。
    /// 4) 所有鼠标/触摸/笔事件在预览阶段就标记 handled，绝不外泄。
    /// 滚轮由 WindowInputGuard 的低级鼠标钩子补充拦截。
    /// </summary>
    public partial class GuardWindow : OverlayWindowBase
    {
        private IntPtr[] _uiHwnds = new IntPtr[0];
        private readonly List<Rect> _holeRects = new List<Rect>();
        private bool _maskBuilt;

        public GuardWindow(PowerPointSession session)
        {
            InitializeComponent();
            // 铺满放映区域；不挂 Owner、不激活（基类默认 AllowActivate=false）。
            AttachTo(session.ShowHwnd, session.Bounds, true, false);
            // 窗口尺寸确定后再按当前 UI 位置重建一次蒙版。
            SizeChanged += (s, e) => RebuildMask(true);
        }

        /// <summary>传入需要从蒙版上挖空的 UI 窗口（工具条、左右翻页按钮）。</summary>
        public void SetUiHoles(params IntPtr[] hwnds)
        {
            _uiHwnds = hwnds ?? new IntPtr[0];
            RebuildMask(false);
        }

        private void RebuildMask(bool force)
        {
            if (MaskPath == null) return;

            double w = ActualWidth;
            double h = ActualHeight;
            if (w <= 0 || h <= 0) return;

            List<Rect> rects = new List<Rect>();
            RECT my;
            if (Win32.TryGetWindowRect(Hwnd, out my) && my.Width > 0 && my.Height > 0)
            {
                DpiScale dpi = VisualTreeHelper.GetDpi(this);
                double sx = dpi.DpiScaleX <= 0 ? 1 : dpi.DpiScaleX;
                double sy = dpi.DpiScaleY <= 0 ? 1 : dpi.DpiScaleY;

                foreach (IntPtr hwnd in _uiHwnds)
                {
                    RECT r;
                    if (!Win32.TryGetWindowRect(hwnd, out r)) continue;
                    if (r.Width <= 0 || r.Height <= 0) continue;

                    Rect rect = new Rect(
                        (r.Left - my.Left) / sx,
                        (r.Top - my.Top) / sy,
                        r.Width / sx,
                        r.Height / sy);

                    if (rect.Right <= 0 || rect.Bottom <= 0 || rect.Left >= w || rect.Top >= h) continue;
                    rects.Add(rect);
                }
            }

            // 位置没变就不重建几何，避免不必要的重绘。
            if (!force && _maskBuilt && SameRects(rects)) return;

            Geometry full = new RectangleGeometry(new Rect(0, 0, w, h));
            if (rects.Count == 0)
            {
                MaskPath.Data = full;
            }
            else
            {
                GeometryGroup holes = new GeometryGroup();
                foreach (Rect rect in rects)
                {
                    // 略微外扩 2px，避免 UI 窗口边缘 1px 被蒙版盖住。
                    Rect grown = new Rect(rect.Left - 2, rect.Top - 2, rect.Width + 4, rect.Height + 4);
                    holes.Children.Add(new RectangleGeometry(grown, 8, 8));
                }
                MaskPath.Data = new CombinedGeometry(GeometryCombineMode.Exclude, full, holes);
            }

            _holeRects.Clear();
            _holeRects.AddRange(rects);
            _maskBuilt = true;
        }

        private bool SameRects(List<Rect> rects)
        {
            if (rects.Count != _holeRects.Count) return false;
            for (int i = 0; i < rects.Count; i++)
            {
                Rect a = rects[i];
                Rect b = _holeRects[i];
                if (Math.Abs(a.X - b.X) > 0.5 || Math.Abs(a.Y - b.Y) > 0.5 ||
                    Math.Abs(a.Width - b.Width) > 0.5 || Math.Abs(a.Height - b.Height) > 0.5)
                    return false;
            }
            return true;
        }

        protected override void OnSourceInitialized(EventArgs e)
        {
            base.OnSourceInitialized(e);
            try
            {
                IntPtr handle = Hwnd;
                if (handle != IntPtr.Zero)
                    Win32.RegisterTouchWindow(handle, Win32.TWF_FINETOUCH);
            }
            catch { }
        }

        protected override void OnClosed(EventArgs e)
        {
            try
            {
                IntPtr handle = Hwnd;
                if (handle != IntPtr.Zero)
                    Win32.UnregisterTouchWindow(handle);
            }
            catch { }
            base.OnClosed(e);
        }

        // 全部输入都在预览阶段吞掉：点击、触摸、笔一律不进放映窗口。
        private void OnPreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            e.Handled = true;
        }

        private void OnMouseDown(object sender, MouseButtonEventArgs e)
        {
            e.Handled = true;
        }

        private void OnPreviewTouchDown(object sender, TouchEventArgs e)
        {
            e.Handled = true;
        }

        private void OnTouchDown(object sender, TouchEventArgs e)
        {
            e.Handled = true;
        }

        private void OnPreviewStylusDown(object sender, StylusDownEventArgs e)
        {
            e.Handled = true;
        }

        private void OnStylusDown(object sender, StylusDownEventArgs e)
        {
            e.Handled = true;
        }
    }
}
