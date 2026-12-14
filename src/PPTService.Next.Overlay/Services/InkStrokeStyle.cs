using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Media;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>笔迹风格：中（毛笔笔锋）/ 中英（直角补正，笔宽随书写速度变化）。</summary>
    internal enum InkStyle
    {
        Chinese = 0,
        Mixed = 1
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

        /// <summary>荧光笔颜色透明度：0x88 叠在幻灯片上偏深，压到 0x55（约 33%）更像马克笔。</summary>
        public const byte HighlighterAlpha = 0x55;

        /// <summary>速度造成的变粗上限（直径）：最粗最多比最快时粗 5px，慢写仍然看得出变粗。</summary>
        public const double MaxWidthVariation = 5.0;

        /// <summary>“中”风格模拟压力的上限，与 Create 里传给引擎的值保持一致。</summary>
        private const double SimulatedPressureMax = 0.3;

        public static InkStyle ParseStyle(string value)
        {
            if (string.Equals(value, "mixed", StringComparison.OrdinalIgnoreCase)) return InkStyle.Mixed;
            // 中间试过一版独立的“快慢”风格，现在并进“中/英”，旧设置值直接当“中/英”。
            if (string.Equals(value, "speed", StringComparison.OrdinalIgnoreCase)) return InkStyle.Mixed;
            return InkStyle.Chinese;
        }

        public static string StyleKey(InkStyle style)
        {
            if (style == InkStyle.Mixed) return "mixed";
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

        /// <summary>
        /// 打点/极短笔画没有可信的速度数据，用“最粗一档”画，
        /// 但不能超过整笔允许的粗细范围，否则点会比笔画粗出一大截、糊成一坨。
        /// </summary>
        public static double ShortStrokeWidth(double width, InkStyle style, bool highlighter)
        {
            double minDiameter, maxDiameter;
            WidthBand(width, style, highlighter, out minDiameter, out maxDiameter);
            return maxDiameter;
        }

        /// <summary>
        /// 当前笔宽下允许的笔画直径范围。最快时是基准（最细），写慢可以变粗，
        /// 但变粗的幅度最多 <see cref="MaxWidthVariation"/> px：
        /// 快起笔、慢收笔时笔画会自然变粗，又不会因为慢写糊成一坨。
        /// </summary>
        public static void WidthBand(double width, InkStyle style, bool highlighter,
            out double minDiameter, out double maxDiameter)
        {
            double size = Math.Max(1.0, width);
            if (highlighter)
            {
                minDiameter = maxDiameter = size;
                return;
            }

            // “中”与“中/英”共用同一套速度档位：慢 0.82、中 0.60、快 0.40。
            minDiameter = size * MypaintPainter.BandWidthScale(2);
            maxDiameter = size * MypaintPainter.BandWidthScale(0);

            // 只压“变粗”的一侧：细的基准不动，粗的上限 = 最细 + 允许的变粗幅度。
            if (maxDiameter > minDiameter + MaxWidthVariation)
                maxDiameter = minDiameter + MaxWidthVariation;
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

        /// <summary>
        /// 压感字段里存的是逐点笔宽系数（0.5=满宽，1=最细），两种画笔共用同一套换算：
        /// 轮廓 thinning 取 1，半径 = 笔宽 × 系数 / 2，速度档位就是最终粗细。
        /// 旧版“中”笔画把该字段固定写成 0.5，这里按中档 0.60 解释，保持旧批注观感。
        /// </summary>
        public static float VectorPressure(float encodedScale, double width, InkStyle style)
        {
            if (style == InkStyle.Chinese && Math.Abs(encodedScale - 0.5f) < 0.001f)
                return MypaintPainter.BandWidthScale(1) * 0.5f;

            float scale = MypaintPainter.DecodeWidthScaleValue(encodedScale, (float)width);
            return Math.Max(0f, Math.Min(0.5f, scale * 0.5f));
        }

        public static PerfectFreehand.Options Create(double width, bool highlighter, bool last,
            double pathLength = double.MaxValue, InkStyle style = InkStyle.Chinese)
        {
            double size = Math.Max(1.0, width);

            // 速度造成的变粗幅度统一限制在 MaxWidthVariation 以内，实时预览、落笔重绘、导出共用同一份范围。
            double minDiameter, maxDiameter;
            WidthBand(size, style, highlighter, out minDiameter, out maxDiameter);
            // 12px 以内保持短笔锋；12~20px 平滑加长，粗笔不会像被削尖一样机械。
            double thick = Math.Max(0, Math.Min(1, (size - 12) / 8.0));
            // 很短的一笔（近似打点）如果保留完整笔锋，会缩成一个奇怪的尖角，
            // 这里把笔锋缩到 30%（减轻 70%）。
            double taper = pathLength < Math.Max(8, size * 2) ? 0.3 : 1.0;

            // 两种画笔的粗细都由速度档位逐点决定，引擎不再自己模拟压力。
            double thinning = 1.0;
            double pressureMax = SimulatedPressureMax;
            double taperScale = 1.0;
            bool miter = false;
            double miterLimit = 2.0;
            bool skipLeading = true;

            switch (style)
            {
                case InkStyle.Mixed:
                    // 测试项：轮廓、折角与“中”一致，只去掉起笔裁剪。
                    skipLeading = false;
                    // 直角补角：不开会在 90° 折角处被两侧法线“咬掉”一块，看起来像笔画折断。
                    miter = true;
                    miterLimit = 1.8;
                    break;
            }

            // “中/英”当前测试版：起收笔留一点点笔尖，笔锋保留最小半径。
            double startTaper = highlighter
                ? 0
                : Math.Max(0.3, size * (0.06 + 0.08 * thick)) * taper * taperScale;
            double endTaper = highlighter
                ? 0
                : Math.Max(0.3, size * (0.10 + 0.14 * thick)) * taper * taperScale;
            double taperFloor = 0;

            if (style == InkStyle.Mixed)
            {
                startTaper = highlighter ? 0 : size * 1.0;
                endTaper = highlighter ? 0 : size * 1.6;
                taperFloor = highlighter ? 0 : 0.56;
            }

            return new PerfectFreehand.Options
            {
                Size = size,
                Thinning = highlighter ? HighlighterThinning : thinning,
                Smoothing = Smoothing,
                Streamline = Streamline,
                // “中”与“中/英”都按速度档位给笔宽，不再由引擎模拟压力。
                SimulatePressure = false,
                SimulatedPressureMax = highlighter ? 1.0 : pressureMax,
                Last = last,
                // 起笔一点点笔锋，收笔保留一小段 taper；粗笔用更长的笔锋。
                StartTaper = startTaper,
                EndTaper = endTaper,
                TaperFloor = taperFloor,
                StartTaperExponent = size > 12 ? 0.65 : 1.0,
                Miter = !highlighter && miter,
                MiterLimit = miterLimit,
                SkipLeadingLength = highlighter || skipLeading,
                // 笔宽只允许在 [minDiameter, maxDiameter] 内变化，超出部分由引擎逐点夹住。
                RadiusMin = minDiameter / 2.0,
                RadiusMax = maxDiameter / 2.0
            };
        }
    }
}

