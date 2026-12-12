using System;
using System.Runtime.InteropServices;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>MyPaintSurface::draw_dab 回调。</summary>
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    internal delegate int MypaintDrawDabDelegate(IntPtr self, float x, float y, float radius,
        float colorR, float colorG, float colorB, float opaque, float hardness,
        float alphaEraser, float aspectRatio, float angle, float lockAlpha, float colorize);

    /// <summary>MyPaintSurface::get_color 回调，画笔（smudge 类）取色时调用。</summary>
    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    internal delegate void MypaintGetColorDelegate(IntPtr self, float x, float y, float radius,
        ref float colorR, ref float colorG, ref float colorB, ref float colorA);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    internal delegate void MypaintBeginAtomicDelegate(IntPtr self);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    internal delegate void MypaintEndAtomicDelegate(IntPtr self, IntPtr roi);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    internal delegate void MypaintDestroyDelegate(IntPtr self);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    internal delegate void MypaintSavePngDelegate(IntPtr self, IntPtr path, int x, int y, int width, int height);

    /// <summary>
    /// libmypaint 1.6.1 的最小 P/Invoke 封装（ISC 许可，见 THIRD-PARTY-NOTICES.md）。
    /// 只用到笔刷引擎 + MyPaintSurface v1 抽象，表面由托管代码实现。
    /// DLL 随程序分发（libmypaint-0.dll 及其依赖），缺失时由调用方降级，不能抛到 UI。
    /// </summary>
    internal static class MypaintNative
    {
        internal const string Lib = "libmypaint-0";

        // MyPaintBrushSetting：libmypaint 1.6.1 里顺序固定，见 mypaint-brush-settings-gen.h
        internal const int SettingOpaque = 0;
        internal const int SettingOpaqueMultiply = 1;
        internal const int SettingRadiusLogarithmic = 3;
        internal const int SettingHardness = 4;
        internal const int SettingAntiAliasing = 5;
        internal const int SettingDabsPerBasicRadius = 6;
        internal const int SettingDabsPerActualRadius = 7;
        internal const int SettingDabsPerSecond = 8;
        internal const int SettingRadiusByRandom = 9;
        internal const int SettingSpeed1Slowness = 10;
        internal const int SettingSpeed2Slowness = 11;
        internal const int SettingOffsetByRandom = 14;
        internal const int SettingSlowTracking = 17;
        internal const int SettingTrackingNoise = 19;
        internal const int SettingColorH = 20;
        internal const int SettingColorS = 21;
        internal const int SettingColorV = 22;
        internal const int SettingStrokeThreshold = 33;
        internal const int SettingEllipticalDabRatio = 38;
        internal const int SettingEllipticalDabAngle = 39;
        internal const int SettingSnapToPixel = 43;

        internal const int InputPressure = 0;

        // MyPaintSurface：6 个函数指针 + int refcount，见 mypaint-surface.h
        internal static readonly int SurfaceSize = 6 * IntPtr.Size + 8;

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern IntPtr mypaint_brush_new();

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern void mypaint_brush_unref(IntPtr brush);

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern void mypaint_brush_from_defaults(IntPtr brush);

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern void mypaint_brush_set_base_value(IntPtr brush, int setting, float value);

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern void mypaint_brush_set_mapping_n(IntPtr brush, int setting, int input, int n);

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern void mypaint_brush_set_mapping_point(IntPtr brush, int setting, int input,
            int index, float x, float y);

        [DllImport(Lib, CallingConvention = CallingConvention.Cdecl)]
        internal static extern int mypaint_brush_stroke_to(IntPtr brush, IntPtr surface, float x, float y,
            float pressure, float xtilt, float ytilt, double dtime);

        /// <summary>
        /// 在非托管内存里拼一个 MyPaintSurface 结构，让 C 侧能稳定拿到同一份 self 指针。
        /// 函数指针来自托管委托，调用方必须自己保活这些委托。
        /// </summary>
        internal static IntPtr CreateSurface(MypaintDrawDabDelegate drawDab,
            MypaintGetColorDelegate getColor,
            MypaintBeginAtomicDelegate beginAtomic,
            MypaintEndAtomicDelegate endAtomic,
            MypaintDestroyDelegate destroy,
            MypaintSavePngDelegate savePng)
        {
            IntPtr memory = Marshal.AllocHGlobal(SurfaceSize);
            WritePointer(memory, 0, drawDab);
            WritePointer(memory, 1, getColor);
            WritePointer(memory, 2, beginAtomic);
            WritePointer(memory, 3, endAtomic);
            WritePointer(memory, 4, destroy);
            WritePointer(memory, 5, savePng);
            Marshal.WriteInt32(memory, 6 * IntPtr.Size, 1);
            return memory;
        }

        private static void WritePointer(IntPtr memory, int index, Delegate callback)
        {
            Marshal.WriteIntPtr(memory, index * IntPtr.Size, Marshal.GetFunctionPointerForDelegate(callback));
        }
    }
}
