using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Media;

namespace PPTService.Next.Overlay.Services
{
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
            double pathLength = double.MaxValue)
        {
            double size = Math.Max(1.0, width);
            // 12px 以内保持短笔锋；12~20px 平滑加长，粗笔不会像被削尖一样机械。
            double thick = Math.Max(0, Math.Min(1, (size - 12) / 8.0));
            // 很短的一笔（近似打点）如果保留完整笔锋，会缩成一个奇怪的尖角，
            // 这里把笔锋缩到 30%（减轻 70%）。
            double taper = pathLength < Math.Max(8, size * 2) ? 0.3 : 1.0;
            return new PerfectFreehand.Options
            {
                Size = size,
                Thinning = highlighter ? HighlighterThinning : PenThinning,
                Smoothing = Smoothing,
                Streamline = Streamline,
                SimulatePressure = true,
                // 慢笔压力封顶在 0.5：慢写保持基准粗细，快写仍然变细。
                SimulatedPressureMax = 0.3,
                Last = last,
                // 起笔一点点笔锋，收笔保留一小段 taper；粗笔用更长的笔锋。
                StartTaper = highlighter ? 0 : Math.Max(0.3, size * (0.06 + 0.08 * thick)) * taper,
                EndTaper = highlighter ? 0 : Math.Max(0.3, size * (0.10 + 0.14 * thick)) * taper,
                StartTaperExponent = size > 12 ? 0.65 : 1.0
            };
        }
    }
}

