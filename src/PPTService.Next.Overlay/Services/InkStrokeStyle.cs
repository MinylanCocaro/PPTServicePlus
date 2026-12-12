using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Media;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>笔迹风格：中文（原有毛笔感）/ 中兼英（折角补正、略收敛笔锋）/ 英文（硬笔感）。</summary>
    internal enum InkStyle
    {
        Chinese = 0,
        Mixed = 1,
        English = 2
    }

    /// <summary>
    /// 笔迹外观参数：实时笔迹、落笔后的轮廓、PNG 导出必须共用同一套。
    /// 起收笔的 taper 就是“笔锋”，按笔宽取一个很小的比例。
    /// </summary>
    internal static class InkStrokeStyle
    {
        public const double PenThinning = 0.62;
        public const double HighlighterThinning = 0;
        public const double Smoothing = 0.5;
        public const double Streamline = 0.5;

        public static InkStyle ParseStyle(string value)
        {
            if (string.Equals(value, "mixed", StringComparison.OrdinalIgnoreCase)) return InkStyle.Mixed;
            if (string.Equals(value, "english", StringComparison.OrdinalIgnoreCase)) return InkStyle.English;
            return InkStyle.Chinese;
        }

        public static string StyleKey(InkStyle style)
        {
            if (style == InkStyle.Mixed) return "mixed";
            if (style == InkStyle.English) return "english";
            return "chinese";
        }

        /// <summary>小于这个长度（画布坐标）的笔画按“打点”处理，画成圆点。</summary>
        public const double DotLength = 2.0;

        /// <summary>
        /// 短于这个长度按“短笔画”处理：画成圆头粗线。
        /// 否则 perfect-freehand 的起收笔 taper 会在这么短的距离里收成一个菱形。
        /// </summary>
        public static double ShortLength(double width)
        {
            return Math.Max(12, Math.Max(1, width) * 1.8);
        }

        /// <summary>
        /// 圆头粗线几何：两端半圆 + 中间矩形。长度接近 0 时就是一个圆点。
        /// </summary>
        public static Geometry BuildShortStroke(Point a, Point b, double width)
        {
            double r = Math.Max(0.5, width / 2);
            Vector d = b - a;
            if (d.Length < 0.01)
            {
                var dot = new EllipseGeometry(a, r, r);
                dot.Freeze();
                return dot;
            }

            d.Normalize();
            var n = new Vector(-d.Y, d.X) * r;
            Point a1 = a + n, b1 = b + n, b2 = b - n, a2 = a - n;

            var geometry = new StreamGeometry { FillRule = FillRule.Nonzero };
            using (StreamGeometryContext context = geometry.Open())
            {
                context.BeginFigure(a1, true, true);
                context.LineTo(b1, true, false);
                context.ArcTo(b2, new Size(r, r), 0, false, SweepDirection.Counterclockwise, true, false);
                context.LineTo(a2, true, false);
                context.ArcTo(a1, new Size(r, r), 0, false, SweepDirection.Counterclockwise, true, false);
            }
            geometry.Freeze();
            return geometry;
        }

        /// <summary>笔画总长度，用来判断打点和短笔画的笔锋衰减。</summary>
        public static double PathLength(IList<PerfectFreehand.InputPoint> points)
        {
            if (points == null || points.Count < 2) return 0;
            double length = 0;
            for (int i = 1; i < points.Count; i++)
            {
                double dx = points[i].X - points[i - 1].X;
                double dy = points[i].Y - points[i - 1].Y;
                length += Math.Sqrt(dx * dx + dy * dy);
            }
            return length;
        }

        public static PerfectFreehand.Options Create(double width, bool highlighter, bool last,
            double pathLength = double.MaxValue, InkStyle style = InkStyle.Chinese)
        {
            double size = Math.Max(1.0, width);
            // 12px 以内保持短笔锋；12~20px 平滑加长，粗笔不会像被削尖一样机械。
            double thick = Math.Max(0, Math.Min(1, (size - 12) / 8.0));
            // 很短的一笔（近似打点）如果保留完整笔锋，会缩成一个奇怪的尖角，
            // 这里把笔锋缩到 30%（减轻 70%）。
            double taper = pathLength < Math.Max(8, size * 2) ? 0.3 : 1.0;

            // 三种风格的差异集中在这里；中文完全保持 1.6.1 的手感。
            double smoothing = Smoothing;
            double streamline = Streamline;
            double thinning = PenThinning;
            double pressureMax = 0.3;
            double taperScale = 1.0;
            bool miter = false;
            double miterLimit = 2.0;
            bool skipLeading = true;

            switch (style)
            {
                case InkStyle.Mixed:
                    // 中兼英：直角补正、笔锋与压感都收一点，中文仍然像毛笔。
                    smoothing = 0.45;
                    streamline = 0.32;
                    thinning = 0.45;
                    pressureMax = 0.6;
                    taperScale = 0.55;
                    miter = true;
                    miterLimit = 1.8;
                    skipLeading = false;
                    break;

                case InkStyle.English:
                    // 英文：直线更直、粗细更稳、两端不做笔锋，接近硬笔/白板笔。
                    smoothing = 0.35;
                    streamline = 0.18;
                    thinning = 0.18;
                    pressureMax = 0.9;
                    taperScale = 0;
                    miter = true;
                    miterLimit = 2.4;
                    skipLeading = false;
                    break;
            }

            return new PerfectFreehand.Options
            {
                Size = size,
                Thinning = highlighter ? HighlighterThinning : thinning,
                Smoothing = highlighter ? Smoothing : smoothing,
                Streamline = highlighter ? Streamline : streamline,
                SimulatePressure = highlighter ? false : true,
                // 慢笔压力封顶：慢写保持基准粗细，快写仍然变细。
                SimulatedPressureMax = highlighter ? 1.0 : pressureMax,
                Last = last,
                // 起笔一点点笔锋，收笔保留一小段 taper；粗笔用更长的笔锋。
                StartTaper = highlighter ? 0 : Math.Max(0.3, size * (0.06 + 0.08 * thick)) * taper * taperScale,
                EndTaper = highlighter ? 0 : Math.Max(0.3, size * (0.10 + 0.14 * thick)) * taper * taperScale,
                StartTaperExponent = size > 12 ? 0.65 : 1.0,
                Miter = !highlighter && miter,
                MiterLimit = miterLimit,
                SkipLeadingLength = highlighter || skipLeading
            };
        }
    }
}

