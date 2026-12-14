using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Ink;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace PPTService.Next.Overlay.Services
{
    internal static class InkStore
    {
        public static StrokeCollection LoadStrokes(string path)
        {
            try
            {
                if (File.Exists(path) && new FileInfo(path).Length > 0)
                {
                    using (var stream = File.OpenRead(path))
                    {
                        var strokes = new StrokeCollection(stream);
                        EnsureCompatible(strokes);
                        return strokes;
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("读取墨迹失败: " + path, ex);
            }
            return new StrokeCollection();
        }

        public static void SaveStrokes(StrokeCollection strokes, string path)
        {
            string tempPath = path + ".tmp";
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                // 先写临时文件，成功关闭流后再原子替换；直接 File.Create 会先截断原文件，
                // 写到一半崩溃或磁盘满会把整页批注变成 0 字节。
                using (var stream = File.Create(tempPath))
                    strokes.Save(stream);
                if (File.Exists(path))
                    File.Replace(tempPath, path, null);
                else
                    File.Move(tempPath, path);
            }
            catch (Exception ex)
            {
                Log.Error("保存墨迹失败: " + path, ex);
                try
                {
                    if (File.Exists(tempPath)) File.Delete(tempPath);
                }
                catch { }
            }
        }

        /// <summary>
        /// InkCanvas 里的笔迹只作为数据，颜色统一透明；可见轮廓由 InkOverlayWindow
        /// 的 perfect-freehand 轮廓层绘制，兼容旧版透明/可见两种存档。
        /// </summary>
        public static void EnsureCompatible(StrokeCollection strokes)
        {
            if (strokes == null) return;
            foreach (Stroke stroke in strokes)
            {
                DrawingAttributes attributes = stroke.DrawingAttributes;
                Color c = attributes.Color;
                DrawingAttributes fixedAttributes = attributes.Clone();
                fixedAttributes.Color = Color.FromArgb(0, c.R, c.G, c.B);
                fixedAttributes.IgnorePressure = true;
                stroke.DrawingAttributes = fixedAttributes;
            }
        }

        public static BitmapSource LoadBitmap(string path)
        {
            try
            {
                if (!File.Exists(path)) return null;
                var bitmap = new BitmapImage();
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.UriSource = new Uri(path, UriKind.Absolute);
                bitmap.EndInit();
                bitmap.Freeze();
                return bitmap;
            }
            catch
            {
                return null;
            }
        }

        public static BitmapSource Render(BitmapSource background, StrokeCollection strokes, int width, int height, Color backgroundFill)
        {
            var visual = new DrawingVisual();
            RenderOptions.SetBitmapScalingMode(visual, BitmapScalingMode.HighQuality);
            using (DrawingContext dc = visual.RenderOpen())
            {
                var rect = new Rect(0, 0, width, height);
                dc.DrawRectangle(new SolidColorBrush(backgroundFill), null, rect);
                if (background != null)
                    dc.DrawImage(background, rect);
                if (strokes != null)
                {
                    foreach (Stroke stroke in strokes)
                        DrawPerfectStroke(dc, stroke);
                }
            }

            var target = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
            target.Render(visual);
            target.Freeze();
            return target;
        }

        private static void DrawPerfectStroke(DrawingContext dc, Stroke stroke)
        {
            DrawingAttributes attributes = stroke.DrawingAttributes;
            Color c = attributes.Color;
            Color color = attributes.IsHighlighter
                ? Color.FromArgb(InkStrokeStyle.HighlighterAlpha, c.R, c.G, c.B)
                : Color.FromRgb(c.R, c.G, c.B);

            InkStyle style = InkStrokeStyle.ParseStyle(SettingsStore.Current.InkStyle);

            // “中/英”的画笔笔迹已经切回矢量轮廓，压感字段里存的是逐点笔宽系数。
            Rect mypaintBounds;
            BitmapSource mypaint = MypaintInkImage.RenderStroke(stroke, style, out mypaintBounds);
            if (mypaint != null)
            {
                dc.DrawImage(mypaint, mypaintBounds);
                return;
            }

            var points = new List<PerfectFreehand.InputPoint>();
            foreach (StylusPoint p in stroke.StylusPoints)
                points.Add(new PerfectFreehand.InputPoint(p.X, p.Y,
                    InkStrokeStyle.VectorPressure(p.PressureFactor, attributes.Width, style)));

            double length = InkStrokeStyle.PathLength(points);
            var brush = new SolidColorBrush(color);
            brush.Freeze();

            // 打点/短笔画：和屏幕一致，导出成圆头粗线。
            if (length < InkStrokeStyle.ShortLength(attributes.Width) && stroke.StylusPoints.Count > 0)
            {
                StylusPoint first = stroke.StylusPoints[0];
                StylusPoint lastPoint = stroke.StylusPoints[stroke.StylusPoints.Count - 1];
                Geometry shortGeometry = InkStrokeStyle.BuildShortStroke(
                    new Point(first.X, first.Y), new Point(lastPoint.X, lastPoint.Y),
                    InkStrokeStyle.ShortStrokeWidth(attributes.Width, style, attributes.IsHighlighter));
                dc.DrawGeometry(brush, null, shortGeometry);
                return;
            }

            PerfectFreehand.Options options =
                InkStrokeStyle.Create(attributes.Width, attributes.IsHighlighter, true, length,
                    InkStrokeStyle.ParseStyle(SettingsStore.Current.InkStyle));
            Geometry geometry = BuildOutlineGeometry(PerfectFreehand.GetStroke(points, options));
            if (geometry == null) return;

            dc.DrawGeometry(brush, null, geometry);
        }

        private static Geometry BuildOutlineGeometry(List<Point> outline)
        {
            if (outline == null || outline.Count < 2) return null;

            var geometry = new StreamGeometry { FillRule = FillRule.Nonzero };
            using (StreamGeometryContext context = geometry.Open())
            {
                context.BeginFigure(outline[0], true, true);
                for (int i = 1; i < outline.Count; i++)
                    context.LineTo(outline[i], true, false);
            }
            geometry.Freeze();
            return geometry;
        }

        public static void SavePng(BitmapSource bitmap, string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using (var stream = File.Create(path))
                encoder.Save(stream);
        }

        public static void SaveBitmapAsPng(BitmapSource bitmap, string path)
        {
            SavePng(bitmap, path);
        }
    }
}
