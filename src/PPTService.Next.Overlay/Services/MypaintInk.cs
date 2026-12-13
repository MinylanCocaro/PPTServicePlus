using System;
using System.Collections.Generic;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>一笔上的一个采样点（画布坐标，压感 0~1）。</summary>
    internal struct MypaintSample
    {
        public float X;
        public float Y;
        public float Pressure;

        public MypaintSample(float x, float y, float pressure)
        {
            X = x;
            Y = y;
            Pressure = pressure;
        }
    }

    /// <summary>
    /// 渲染结果：一段笔迹的 BGRA（预乘 alpha）位图。
    /// Left/Top/Width/Height 都是位图像素，除以 Scale 才是画布坐标。
    /// </summary>
    internal sealed class MypaintRaster
    {
        public byte[] Pixels;
        public int Width;
        public int Height;
        public int Left;
        public int Top;
        public int Scale = 1;

        public int Stride
        {
            get { return Width * 4; }
        }
    }

    /// <summary>
    /// libmypaint 笔刷渲染器：把轨迹喂给笔刷引擎，自己在托管内存里实现 MyPaintSurface，
    /// 把每个 dab 光栅化成预乘 BGRA 像素（可直接给 Pbgra32 位图）。
    ///
    /// 只用于“中/英”风格：硬笔尖、圆头，粗细随手写速度变化，笔画交点和直角不会被削掉。
    /// DLL 不在（旧安装包/32 位）时 IsSupported 为 false，调用方退回 perfect-freehand。
    /// </summary>
    internal sealed class MypaintPainter : IDisposable
    {
        private const double DefaultHardness = 0.9;

        /// <summary>
        /// 超采样倍数：笔迹按 2×2 像素渲染，再交给界面缩小显示。
        /// 1:1 渲染时，屏幕上放大一点儿边缘就是台阶（锯齿）；2× 之后缩放都平滑。
        /// </summary>
        public const int RenderScale = 2;

        /// <summary>
        /// 轨迹重采样步长（画布像素）：输入点之间按二次贝塞尔补点，每 1.2px 一个。
        /// 点足够密，dab 才能沿着弧线均匀铺开，边缘是一条光滑的线而不是串珠。
        /// </summary>
        private const float SampleStep = 1.2f;

        /// <summary>
        /// 传 0：笔刷引擎按“实时”语义计算速度类参数，批量回放时传固定值会让它
        /// 认为时间倒流（内部时钟对不上）。速度相关设置我们都关了，传 0 没有副作用。
        /// </summary>
        private const double DabInterval = 0.0;

        private static int _probe;

        private IntPtr _brush;
        private IntPtr _surface;
        private IntPtr _scratch;
        private bool _primed;
        private bool _disposed;

        private readonly MypaintDrawDabDelegate _drawDab;
        private readonly MypaintGetColorDelegate _getColor;
        private readonly MypaintBeginAtomicDelegate _beginAtomic;
        private readonly MypaintEndAtomicDelegate _endAtomic;
        private readonly MypaintDestroyDelegate _destroy;
        private readonly MypaintSavePngDelegate _savePng;
        private readonly MypaintDrawDabDelegate _scratchDab;

        private readonly byte[] _pixels;
        private readonly int _width;
        private readonly int _height;
        private readonly int _stride;
        private readonly float _originX;
        private readonly float _originY;
        private readonly float _radius;
        private readonly float _colorR;
        private readonly float _colorG;
        private readonly float _colorB;

        // 快慢笔：写快变细、写慢变粗。速度由界面按真实时间识别成“慢/中/快”三档，
        // 再逐点编码进笔画（见 EncodeWidthScale），实时预览、落笔重绘、导出、重开文件都一样。
        public const float WidthMinScale = 0.40f;     // 最快一档 = 满宽的 40%
        private const float MinWidthPx = 1.3f;        // 再细也要有 1.3px 直径，否则看不见

        // 三档笔宽：慢 / 中 / 快。上限压到 0.82，慢写不会糊成一坨；
        // 区间收窄到约 1 : 2，换档时不会突然粗一倍。
        private static readonly float[] BandScales = { 0.82f, 0.60f, 0.40f };

        // 收笔锋：最后这一段逐渐收细，提笔处是尖的（参考图里“C”的收笔就是这个形状）。
        // 具体收到多尖随速度变化，见 Sharpness()。

        private readonly float _baseWidth;
        private float _speedScale = 1f;
        private float _taperScale = 1f;
        private float _travel;

        // 轨迹重采样：相邻采样点之间用二次贝塞尔连起来（过中点、以原始点为控制点），
        // 相邻两段在中点处切线一致，所以采样再稀也是一条连续的弧，不会在采样点折一下。
        private float _curveX;
        private float _curveY;
        private float _ctrlX;
        private float _ctrlY;
        private float _lastScale = 1f;
        private float _emitX;
        private float _emitY;
        private bool _emitted;

        // 收笔锋要“提前知道后面还有多少”，所以轨迹先排队、滞后一个笔锋长度再画。
        private readonly Queue<QueuedPoint> _queue = new Queue<QueuedPoint>();

        private struct QueuedPoint
        {
            public float X;
            public float Y;
            public float Width;   // 笔宽系数 × 起笔收尖
            public float Arc;     // 累计弧长，用来决定收笔从哪儿开始收
        }

        /// <summary>笔锋长度（画布像素）：起笔和收笔的过渡都在这段距离内完成。越快收得越长。</summary>
        private float TailLengthFor(float sharp)
        {
            return Math.Max(10f + 16f * sharp, _baseWidth * (1.8f + 2.6f * sharp));
        }

        private int _dirtyLeft;
        private int _dirtyTop;
        private int _dirtyRight;
        private int _dirtyBottom;
        private int _pendingLeft;
        private int _pendingTop;
        private int _pendingRight;
        private int _pendingBottom;

        private float _rawX;
        private float _rawY;
        private bool _hasPoint;

        /// <summary>libmypaint 是否可用（只探测一次；缺 DLL / 位数不对都算不可用）。</summary>
        public static bool IsSupported
        {
            get
            {
                if (_probe == 0) _probe = Probe() ? 1 : 2;
                return _probe == 1;
            }
        }

        private static bool Probe()
        {
            try
            {
                IntPtr brush = MypaintNative.mypaint_brush_new();
                if (brush == IntPtr.Zero) return false;
                MypaintNative.mypaint_brush_unref(brush);
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        /// <summary>
        /// buffer 传入时复用调用方的画布级缓冲（实时预览用），否则按 bufferWidth×bufferHeight 新分配。
        /// bufferWidth/bufferHeight 是画布单位，内部按 RenderScale 放大成实际像素。
        /// </summary>
        public MypaintPainter(double width, float colorR, float colorG, float colorB,
            int bufferWidth, int bufferHeight, int originX, int originY, byte[] buffer = null)
        {
            _baseWidth = (float)Math.Max(1.0, width);
            _width = Math.Max(1, bufferWidth) * RenderScale;
            _height = Math.Max(1, bufferHeight) * RenderScale;
            _stride = _width * 4;
            _originX = originX;
            _originY = originY;
            _pixels = buffer != null && buffer.Length >= _stride * _height
                ? buffer
                : new byte[_stride * _height];
            ResetRect(ref _dirtyLeft, ref _dirtyTop, ref _dirtyRight, ref _dirtyBottom);
            ResetRect(ref _pendingLeft, ref _pendingTop, ref _pendingRight, ref _pendingBottom);

            _drawDab = DrawDab;
            _getColor = GetColor;
            _beginAtomic = DoNothing;
            _endAtomic = EndAtomic;
            _destroy = DoNothing;
            _savePng = SavePng;
            _scratchDab = DiscardDab;

            _brush = MypaintNative.mypaint_brush_new();
            if (_brush == IntPtr.Zero) throw new InvalidOperationException("libmypaint: mypaint_brush_new 返回空。");

            _surface = MypaintNative.CreateSurface(_drawDab, _getColor, _beginAtomic, _endAtomic, _destroy, _savePng);
            _scratch = MypaintNative.CreateSurface(_scratchDab, _getColor, _beginAtomic, _endAtomic, _destroy, _savePng);

            MypaintNative.mypaint_brush_from_defaults(_brush);

            // 硬笔：全不透明、等宽、圆头，关掉所有随机/速度扰动，
            // 这样英文直角的两条边在交点处都是完整的圆，不会被斜接“咬掉”。
            double radius = Math.Max(0.4, width / 2.0);
            _radius = (float)radius;
            _colorR = colorR;
            _colorG = colorG;
            _colorB = colorB;
            Set(MypaintNative.SettingOpaque, 1.0f);
            // 必须为 1：引擎默认（from_defaults）是 0，dab 永远叠不到全不透明，
            // 一笔画出来只有一半浓度；1 表示“不按压感衰减”。
            Set(MypaintNative.SettingOpaqueMultiply, 1.0f);
            Set(MypaintNative.SettingRadiusLogarithmic, (float)Math.Log(radius));
            Set(MypaintNative.SettingHardness, (float)DefaultHardness);
            Set(MypaintNative.SettingAntiAliasing, 1.0f);
            // 半径会随速度缩到 20%，dab 间距必须按最细的半径算，否则细的地方会断成虚线。
            Set(MypaintNative.SettingDabsPerBasicRadius, 15.0f);
            Set(MypaintNative.SettingDabsPerActualRadius, 0);
            Set(MypaintNative.SettingDabsPerSecond, 0);
            Set(MypaintNative.SettingRadiusByRandom, 0);
            Set(MypaintNative.SettingSpeed1Slowness, 0);
            Set(MypaintNative.SettingSpeed2Slowness, 0);
            Set(MypaintNative.SettingOffsetByRandom, 0);
            Set(MypaintNative.SettingSlowTracking, 0);
            Set(MypaintNative.SettingTrackingNoise, 0);
            Set(MypaintNative.SettingStrokeThreshold, 0);
            Set(MypaintNative.SettingEllipticalDabRatio, 1);
            Set(MypaintNative.SettingEllipticalDabAngle, 0);
            Set(MypaintNative.SettingSnapToPixel, 0);

            float h, s, v;
            RgbToHsv(colorR, colorG, colorB, out h, out s, out v);
            Set(MypaintNative.SettingColorH, h);
            Set(MypaintNative.SettingColorS, s);
            Set(MypaintNative.SettingColorV, v);
        }

        public byte[] Pixels
        {
            get { return _pixels; }
        }

        public int Stride
        {
            get { return _stride; }
        }

        /// <summary>
        /// 把轨迹上的下一个点喂给笔刷引擎。
        /// pressure 在这个类里不是压感，而是“笔宽系数”的编码（见 EncodeWidthScale）：
        /// 由界面按真实书写速度算好、逐点存进笔画，回放时原样读出，所以松手前后完全一致。
        /// 相邻点之间用二次贝塞尔补成一条弧，笔宽沿弧线线性过渡，不会在采样点处折一下或突变。
        /// </summary>
        public void StrokeTo(float x, float y, float pressure)
        {
            if (_disposed || _brush == IntPtr.Zero) return;

            float scale = DecodeWidthScale(pressure);
            _rawX = x;
            _rawY = y;

            if (!_hasPoint)
            {
                _hasPoint = true;
                _curveX = x;
                _curveY = y;
                _ctrlX = x;
                _ctrlY = y;
                _lastScale = scale;
                Emit(x, y, scale);
                return;
            }

            // 二次贝塞尔：从上一个“中点”出发，以当前原始点为控制点，走到新的“中点”。
            // 相邻两段在中点处切线相同（C1 连续），所以采样再稀笔迹也是一条连续的弧，
            // 不会出现一段一段的折线——这就是之前“折断感”的来源。
            float midX = (x + _ctrlX) * 0.5f;
            float midY = (y + _ctrlY) * 0.5f;
            EmitCurve(_curveX, _curveY, _ctrlX, _ctrlY, midX, midY, _lastScale, scale);

            _curveX = midX;
            _curveY = midY;
            _ctrlX = x;
            _ctrlY = y;
            _lastScale = scale;
        }

        /// <summary>沿二次贝塞尔按固定步长补点，笔宽沿同一条曲线线性过渡。</summary>
        private void EmitCurve(float x0, float y0, float cx, float cy, float x1, float y1,
            float scale0, float scale1)
        {
            float dx = x1 - x0;
            float dy = y1 - y0;
            float chord = (float)Math.Sqrt(dx * dx + dy * dy);

            int steps = (int)Math.Ceiling(chord / SampleStep);
            if (steps < 2) steps = 2;
            if (steps > 24) steps = 24;

            for (int i = 1; i <= steps; i++)
            {
                float t = (float)i / steps;
                float mt = 1f - t;
                float x = mt * mt * x0 + 2f * mt * t * cx + t * t * x1;
                float y = mt * mt * y0 + 2f * mt * t * cy + t * t * y1;
                Emit(x, y, scale0 + (scale1 - scale0) * t);
            }
        }

        private void Emit(float x, float y, float scale)
        {
            if (_emitted)
            {
                float dx = x - _emitX;
                float dy = y - _emitY;
                _travel += (float)Math.Sqrt(dx * dx + dy * dy);
            }
            _emitted = true;
            _emitX = x;
            _emitY = y;

            // 起笔形状随速度变化：慢写几乎落笔即满宽（圆头），快写从 8% 起、坡道拉到 8 倍笔宽（尖头）。
            float sharp = Sharpness(scale);
            float startW = 0.72f - 0.64f * sharp;
            float startLen = Math.Max(9f, _baseWidth * (2.2f + 2.8f * sharp));
            float taper = Math.Min(1f, startW + _travel / startLen * (1f - startW));

            _queue.Enqueue(new QueuedPoint { X = x, Y = y, Width = scale * taper, Arc = _travel });

            // 离开笔尖超过一个笔锋长度的点先画出去，剩下的留到收笔时按尖锋收细。
            float tail = TailLengthFor(sharp);
            while (_queue.Count > 0 && _travel - _queue.Peek().Arc > tail)
                Pump(_queue.Dequeue(), 1f);
        }

        /// <summary>把排队的一个点真正喂给引擎；taper 是收笔时叠加的宽度系数。</summary>
        private void Pump(QueuedPoint p, float taper)
        {
            _speedScale = p.Width * taper;
            _taperScale = 1f;
            Feed(p.X, p.Y);
        }

        /// <summary>笔宽系数 → 存进笔画压感字段的编码：0.5 是满宽（和历史笔画一致），1.0 是最细。</summary>
        public static float EncodeWidthScale(float scale)
        {
            float t = (1f - scale) / (1f - WidthMinScale);
            if (t < 0) t = 0;
            if (t > 1) t = 1;
            return 0.5f + 0.5f * t;
        }

        /// <summary>速度档位（0=慢 1=中 2=快）→ 笔宽系数。</summary>
        public static float BandWidthScale(int band)
        {
            if (band < 0) band = 0;
            if (band > BandScales.Length - 1) band = BandScales.Length - 1;
            return BandScales[band];
        }

        /// <summary>0 = 慢（笔尖圆钝），1 = 快（笔尖收成尖）。</summary>
        private static float Sharpness(float scale)
        {
            float slow = BandScales[0];
            float fast = BandScales[BandScales.Length - 1];
            float t = (slow - scale) / (slow - fast);
            if (t < 0) t = 0;
            if (t > 1) t = 1;
            return t;
        }

        /// <summary>编码值 → 笔宽系数；细笔缩得再狠也留 1.6px 直径，否则会看不见。</summary>
        public static float DecodeWidthScaleValue(float pressure, float baseWidth)
        {
            if (float.IsNaN(pressure)) return 1f;
            float t = (pressure - 0.5f) * 2f;
            if (t < 0) t = 0;
            if (t > 1) t = 1;
            float thin = Math.Max(WidthMinScale, Math.Min(1f, MinWidthPx / Math.Max(1f, baseWidth)));
            return 1f - (1f - thin) * t;
        }

        private float DecodeWidthScale(float pressure)
        {
            return DecodeWidthScaleValue(pressure, _baseWidth);
        }

        /// <summary>
        /// 收笔：先把曲线从最后一个中点补到真正的终点（否则每一笔都短半格），
        /// 再把队列里剩下的这一段按尖锋画完——提笔处收成一个尖，和参考图一致。
        /// </summary>
        public void Finish()
        {
            if (_disposed || _brush == IntPtr.Zero || !_hasPoint) return;

            EmitCurve(_curveX, _curveY, _ctrlX, _ctrlY, _rawX, _rawY, _lastScale, _lastScale);

            // 收笔也随速度：慢写几乎不收（圆尾），快写收成 6% 并拉长（尖尾）。
            float sharp = Sharpness(_lastScale);
            float tailEnd = 0.62f - 0.56f * sharp;
            float tail = TailLengthFor(sharp);

            // 太短的一笔（点、短横）整笔都在“笔锋”范围内，不再收尖，否则会细成一根丝。
            bool taperTail = _travel > tail * 2f;
            float last = _travel;

            while (_queue.Count > 0)
            {
                QueuedPoint p = _queue.Dequeue();
                float factor = 1f;
                if (taperTail)
                {
                    float t = (last - p.Arc) / tail;      // 0 = 笔尖，1 = 笔锋起点
                    if (t < 0) t = 0;
                    if (t > 1) t = 1;
                    factor = tailEnd + (1f - tailEnd) * t;
                }
                Pump(p, factor);
            }
        }

        private void Feed(float x, float y)
        {
            // 引擎只负责按半径铺 dab；压感固定 0.5，免得默认压感曲线再把宽度改一遍。
            const float EnginePressure = 0.5f;
            if (!_primed)
            {
                _primed = true;
                // 笔刷内部位置初始是 (0,0)，直接 draw 会从原点拉一条直线过来。
                // 先在一个丢弃型表面上走一步，把位置对齐到起点，再画真实表面。
                MypaintNative.mypaint_brush_stroke_to(_brush, _scratch, x, y, EnginePressure, 0, 0, DabInterval);
            }
            MypaintNative.mypaint_brush_stroke_to(_brush, _surface, x, y, EnginePressure, 0, 0, DabInterval);
        }

        /// <summary>
        /// 落笔处补一个圆点：引擎要等轨迹累计到一个 dab 间距才出墨，
        /// 单击（打点）或极短的一笔会什么都画不出来。
        /// </summary>
        public void Dot(float x, float y)
        {
            if (_disposed) return;
            // 单击的圆点跟“慢写”同宽，避免点一下比最慢的一笔还粗。
            _speedScale = BandScales[0];
            _taperScale = 1f;
            DrawDab(IntPtr.Zero, x, y, _radius, _colorR, _colorG, _colorB,
                1f, (float)DefaultHardness, 0, 1f, 0, 0, 0);
        }

        /// <summary>这一笔是否已经落下过墨（没有就需要补圆点）。</summary>
        public bool HasInk
        {
            get { return _dirtyRight > _dirtyLeft && _dirtyBottom > _dirtyTop; }
        }

        /// <summary>画过的范围（位图像素），实时预览用它在复用位图上清掉上一笔的残留。</summary>
        public bool TryGetDirtyBounds(out int left, out int top, out int right, out int bottom)
        {
            left = _dirtyLeft;
            top = _dirtyTop;
            right = _dirtyRight;
            bottom = _dirtyBottom;
            return right > left && bottom > top;
        }

        /// <summary>取走“上次刷新后新增”的脏矩形（缓冲坐标，右/下为开区间），用于增量刷屏。</summary>
        public bool TakePending(out int left, out int top, out int right, out int bottom)
        {
            left = _pendingLeft;
            top = _pendingTop;
            right = _pendingRight;
            bottom = _pendingBottom;
            ResetRect(ref _pendingLeft, ref _pendingTop, ref _pendingRight, ref _pendingBottom);
            return right > left && bottom > top;
        }

        /// <summary>裁剪出整笔的位图（位图像素，除以 RenderScale 才是画布坐标）；没墨时返回 null。</summary>
        public MypaintRaster Extract()
        {
            if (_dirtyRight <= _dirtyLeft || _dirtyBottom <= _dirtyTop) return null;

            // 对齐到偶数像素：宽高都是 2 的整数倍，回画布坐标就是整数，
            // 位图既不会落在 x.5 的位置、也不会被按 0.5 倍的错位比例重采样。
            // （半像素错位会把干净的边缘重新插值成台阶，看起来又是一层锯齿。）
            int left = _dirtyLeft & ~1;
            int top = _dirtyTop & ~1;
            int right = Math.Min(_width, (_dirtyRight + 1) & ~1);
            int bottom = Math.Min(_height, (_dirtyBottom + 1) & ~1);

            int w = right - left;
            int h = bottom - top;
            if (w <= 0 || h <= 0) return null;

            var pixels = new byte[w * 4 * h];
            for (int row = 0; row < h; row++)
            {
                int source = (top + row) * _stride + left * 4;
                Buffer.BlockCopy(_pixels, source, pixels, row * w * 4, w * 4);
            }

            return new MypaintRaster
            {
                Pixels = pixels,
                Width = w,
                Height = h,
                Left = left + (int)(_originX * RenderScale),
                Top = top + (int)(_originY * RenderScale),
                Scale = RenderScale
            };
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;

            if (_brush != IntPtr.Zero)
            {
                MypaintNative.mypaint_brush_unref(_brush);
                _brush = IntPtr.Zero;
            }
            if (_surface != IntPtr.Zero)
            {
                System.Runtime.InteropServices.Marshal.FreeHGlobal(_surface);
                _surface = IntPtr.Zero;
            }
            if (_scratch != IntPtr.Zero)
            {
                System.Runtime.InteropServices.Marshal.FreeHGlobal(_scratch);
                _scratch = IntPtr.Zero;
            }
            GC.KeepAlive(_drawDab);
            GC.KeepAlive(_getColor);
            GC.KeepAlive(_scratchDab);
        }

        private void Set(int setting, float value)
        {
            MypaintNative.mypaint_brush_set_base_value(_brush, setting, value);
        }

        /// <summary>渲染一整笔（导出、以及落笔后重绘用）：先按轨迹算包围盒，只分配这么大的缓冲。</summary>
        public static MypaintRaster RenderStroke(IList<MypaintSample> points, double width,
            float colorR, float colorG, float colorB, int canvasWidth, int canvasHeight)
        {
            if (points == null || points.Count == 0 || !IsSupported) return null;

            double radius = Math.Max(0.5, width / 2.0);
            double minX = double.MaxValue, minY = double.MaxValue;
            double maxX = double.MinValue, maxY = double.MinValue;
            for (int i = 0; i < points.Count; i++)
            {
                if (points[i].X < minX) minX = points[i].X;
                if (points[i].Y < minY) minY = points[i].Y;
                if (points[i].X > maxX) maxX = points[i].X;
                if (points[i].Y > maxY) maxY = points[i].Y;
            }

            int left = (int)Math.Floor(minX - radius - 2);
            int top = (int)Math.Floor(minY - radius - 2);
            int right = (int)Math.Ceiling(maxX + radius + 2);
            int bottom = (int)Math.Ceiling(maxY + radius + 2);
            if (left < 0) left = 0;
            if (top < 0) top = 0;
            if (right > canvasWidth) right = canvasWidth;
            if (bottom > canvasHeight) bottom = canvasHeight;
            if (right <= left || bottom <= top) return null;

            using (var painter = new MypaintPainter(width, colorR, colorG, colorB,
                right - left, bottom - top, left, top))
            {
                for (int i = 0; i < points.Count; i++)
                    painter.StrokeTo(points[i].X, points[i].Y, points[i].Pressure);
                painter.Finish();
                // 单击/极短的一笔引擎一个 dab 都不出，这里补一个圆点。
                if (!painter.HasInk) painter.Dot(points[0].X, points[0].Y);
                return painter.Extract();
            }
        }

        private int DrawDab(IntPtr self, float x, float y, float radius, float colorR, float colorG, float colorB,
            float opaque, float hardness, float alphaEraser, float aspectRatio, float angle,
            float lockAlpha, float colorize)
        {
            float w = _speedScale * _taperScale;
            // 档位再细、笔锋再尖，也留一点直径，收笔处才不会断成虚线；
            // 但下限要够低，否则“尖头”会被这层保底削成圆头。
            float minW = MinWidthPx * 0.35f / _baseWidth;
            if (w < minW) w = minW;

            // 半径用我们自己的（引擎传进来的是经过默认压感曲线衰减后的值，
            // 只剩设定宽度的六成左右，会把“粗”的那一档也压瘦，粗细区间整个被压扁）。
            double r = _radius * w * RenderScale;
            if (r < 0.05 || opaque <= 0.0001f) return 0;

            double cx = (x - _originX) * RenderScale;
            double cy = (y - _originY) * RenderScale;

            int left = (int)Math.Floor(cx - r - 0.5);
            int top = (int)Math.Floor(cy - r - 0.5);
            int right = (int)Math.Ceiling(cx + r + 0.5);
            int bottom = (int)Math.Ceiling(cy + r + 0.5);
            if (left < 0) left = 0;
            if (top < 0) top = 0;
            if (right > _width) right = _width;
            if (bottom > _height) bottom = _height;
            if (right <= left || bottom <= top) return 0;

            int baseR = ToByte(colorR);
            int baseG = ToByte(colorG);
            int baseB = ToByte(colorB);

            for (int py = top; py < bottom; py++)
            {
                double dy = py + 0.5 - cy;
                double dy2 = dy * dy;

                int row = py * _stride;
                for (int px = left; px < right; px++)
                {
                    double dx = px + 0.5 - cx;
                    double dist = Math.Sqrt(dx * dx + dy2);

                    // 覆盖率 = 像素中心到圆周的距离，正好是一个像素宽的过渡带（盒式抗锯齿）。
                    // 圆内实心、圆周半透明、圆外 0.5px 内渐隐。
                    // 之前用 hardness 衰减和距离线性衰减相乘，过渡带只剩零点几个像素，
                    // 缩回画布尺寸后就退化成硬台阶——这正是“锯齿”的来源。
                    double coverage = r - dist + 0.5;
                    if (coverage <= 0) continue;
                    if (coverage > 1) coverage = 1;

                    double alpha = opaque * coverage;
                    int ia = (int)(alpha * 255 + 0.5);
                    if (ia <= 0) continue;

                    int index = row + px * 4;
                    // 不透明笔尖画出来就是这串圆盘的“并集”，重叠处取最大覆盖率。
                    // 若按 source-over 叠加，相邻 dab 的抗锯齿边会互相加重，
                    // 边缘就出现一层颗粒/串珠——这正是之前“颗粒感重”的根源。
                    if (_pixels[index + 3] >= ia) continue;
                    _pixels[index] = (byte)(baseB * ia / 255);
                    _pixels[index + 1] = (byte)(baseG * ia / 255);
                    _pixels[index + 2] = (byte)(baseR * ia / 255);
                    _pixels[index + 3] = (byte)ia;
                }
            }

            Union(ref _dirtyLeft, ref _dirtyTop, ref _dirtyRight, ref _dirtyBottom, left, top, right, bottom);
            Union(ref _pendingLeft, ref _pendingTop, ref _pendingRight, ref _pendingBottom, left, top, right, bottom);
            return 1;
        }

        private void GetColor(IntPtr self, float x, float y, float radius,
            ref float colorR, ref float colorG, ref float colorB, ref float colorA)
        {
            // 表面是整笔独立缓冲，取色就当“空白纸”，不会把上一笔的颜色吸进来。
            colorR = 0;
            colorG = 0;
            colorB = 0;
            colorA = 0;
        }

        private void EndAtomic(IntPtr self, IntPtr roi)
        {
        }

        private void SavePng(IntPtr self, IntPtr path, int x, int y, int width, int height)
        {
        }

        private void DoNothing(IntPtr self)
        {
        }

        private int DiscardDab(IntPtr self, float x, float y, float radius, float colorR, float colorG, float colorB,
            float opaque, float hardness, float alphaEraser, float aspectRatio, float angle,
            float lockAlpha, float colorize)
        {
            return 0;
        }

        private static void ResetRect(ref int left, ref int top, ref int right, ref int bottom)
        {
            left = int.MaxValue;
            top = int.MaxValue;
            right = int.MinValue;
            bottom = int.MinValue;
        }

        private static void Union(ref int left, ref int top, ref int right, ref int bottom,
            int l, int t, int r, int b)
        {
            if (l < left) left = l;
            if (t < top) top = t;
            if (r > right) right = r;
            if (b > bottom) bottom = b;
        }

        private static int ToByte(float value)
        {
            int v = (int)(value * 255f + 0.5f);
            if (v < 0) return 0;
            if (v > 255) return 255;
            return v;
        }

        /// <summary>RGB(0~1) → HSV(0~1)，libmypaint 的 COLOR_H/S/V 用同一套。</summary>
        private static void RgbToHsv(float r, float g, float b, out float h, out float s, out float v)
        {
            if (r < 0) r = 0; else if (r > 1) r = 1;
            if (g < 0) g = 0; else if (g > 1) g = 1;
            if (b < 0) b = 0; else if (b > 1) b = 1;

            float max = Math.Max(r, Math.Max(g, b));
            float min = Math.Min(r, Math.Min(g, b));
            v = max;
            s = max <= 0.0001f ? 0 : (max - min) / max;

            if (s <= 0.0001f)
            {
                h = 0;
                return;
            }

            float delta = max - min;
            if (max == r) h = (g - b) / delta;
            else if (max == g) h = 2 + (b - r) / delta;
            else h = 4 + (r - g) / delta;

            h /= 6f;
            if (h < 0) h += 1;
        }
    }
}
