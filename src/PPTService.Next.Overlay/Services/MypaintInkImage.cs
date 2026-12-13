using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Ink;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>
    /// 把 libmypaint 的渲染结果接到 WPF：位图封装 + 笔画数据到渲染参数的转换。
    /// 屏幕、落笔后重绘、PNG 导出共用这里，保证三处一模一样。
    /// </summary>
    internal static class MypaintInkImage
    {
        public const int CanvasWidth = 1600;
        public const int CanvasHeight = 900;

        /// <summary>实时预览缓冲/位图的像素尺寸（已含超采样倍数）。</summary>
        public const int LivePixelWidth = CanvasWidth * MypaintPainter.RenderScale;
        public const int LivePixelHeight = CanvasHeight * MypaintPainter.RenderScale;

        /// <summary>“中/英”风格下的画笔走 libmypaint；荧光笔仍是矢量半透明。</summary>
        public static bool Applies(InkStyle style, bool highlighter)
        {
            // 测试项：把“中/英”切到“中”的 perfect-freehand 矢量轮廓，
            // 暂时不再走 libmypaint 位图；改回 true 即可恢复。
            return false;
        }

        public static List<MypaintSample> ToSamples(Stroke stroke)
        {
            var samples = new List<MypaintSample>(stroke.StylusPoints.Count);
            foreach (StylusPoint point in stroke.StylusPoints)
                samples.Add(new MypaintSample((float)point.X, (float)point.Y, point.PressureFactor));
            return samples;
        }

        public static BitmapSource ToBitmap(MypaintRaster raster)
        {
            if (raster == null) return null;
            BitmapSource bitmap = BitmapSource.Create(raster.Width, raster.Height, 96, 96,
                PixelFormats.Pbgra32, null, raster.Pixels, raster.Stride);
            bitmap.Freeze();
            return bitmap;
        }

        /// <summary>
        /// 按存储的笔画数据重绘成位图；返回 null 表示不该/不能走 libmypaint，
        /// 调用方退回 perfect-freehand 的矢量轮廓。
        /// </summary>
        public static BitmapSource RenderStroke(Stroke stroke, InkStyle style, out Rect bounds)
        {
            bounds = Rect.Empty;
            if (stroke == null || stroke.StylusPoints.Count == 0) return null;
            if (!Applies(style, stroke.DrawingAttributes.IsHighlighter)) return null;

            try
            {
                DrawingAttributes attributes = stroke.DrawingAttributes;
                Color color = attributes.Color;
                MypaintRaster raster = MypaintPainter.RenderStroke(ToSamples(stroke), attributes.Width,
                    color.R / 255f, color.G / 255f, color.B / 255f, CanvasWidth, CanvasHeight);
                if (raster == null) return null;

                // 位图是 2× 超采样的，画布坐标要除回去。
                double scale = raster.Scale <= 0 ? 1 : raster.Scale;
                bounds = new Rect(raster.Left / scale, raster.Top / scale,
                    raster.Width / scale, raster.Height / scale);
                return ToBitmap(raster);
            }
            catch (Exception ex)
            {
                // 任何原生侧异常都退回矢量轮廓，不能让批注界面/导出挂掉。
                Log.Error("libmypaint 渲染笔迹失败", ex);
                return null;
            }
        }
    }
}
