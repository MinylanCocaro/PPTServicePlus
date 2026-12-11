using System;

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

        public static PerfectFreehand.Options Create(double width, bool highlighter, bool last)
        {
            double size = Math.Max(1.0, width);
            // 12px 以内保持短笔锋；12~20px 平滑加长，粗笔不会像被削尖一样机械。
            double thick = Math.Max(0, Math.Min(1, (size - 12) / 8.0));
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
                StartTaper = highlighter ? 0 : Math.Max(0.3, size * (0.06 + 0.08 * thick)),
                EndTaper = highlighter ? 0 : Math.Max(0.3, size * (0.10 + 0.14 * thick)),
                StartTaperExponent = size > 12 ? 0.65 : 1.0
            };
        }
    }
}
