using System.Collections.Generic;

namespace PPTService.Next.Overlay.UI
{
    internal static class Palette
    {
        public const string Red = "#FF4D6D";
        public const string Orange = "#FFB86B";
        public const string Green = "#38D6C2";
        public const string Blue = "#5B8CFF";
        public const string Purple = "#B39DFF";
        public const string White = "#FFFFFF";
        public const string Black = "#111111";

        public static readonly IList<string> Colors = new List<string>
        {
            Red, Orange, Green, Blue, Purple, White, Black
        };
    }
}
