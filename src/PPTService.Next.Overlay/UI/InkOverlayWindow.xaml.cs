using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Ink;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Windows.Interop;
using PPTService.Next.Overlay.Native;
using PPTService.Next.Overlay.Services;
using Microsoft.Win32;
using ShapePath = System.Windows.Shapes.Path;

namespace PPTService.Next.Overlay.UI
{
    public partial class InkOverlayWindow : OverlayWindowBase
    {
        private enum ToolMode { Pen, Highlighter, Eraser }

        private readonly PowerPointSession _session;
        private readonly AppSettings _settings;
        private readonly Stack<StrokeCollection> _undo = new Stack<StrokeCollection>();
        private readonly Stack<StrokeCollection> _redo = new Stack<StrokeCollection>();
        private int _index;
        private bool _restoring;
        private bool _loading;
        private bool _hasLoaded;
        private ToolMode _mode = ToolMode.Pen;
        private StrokeCollection _last;
        private StrokeCollection _attached;
        private bool _whiteboard;
        private bool _handMode;
        private bool _updatingWidth;
        private InkStyle _style;
        private List<PerfectFreehand.InputPoint> _activePoints;
        private List<float> _activeScales;
        private readonly System.Diagnostics.Stopwatch _strokeClock = new System.Diagnostics.Stopwatch();
        private long _lastSampleTicks;
        private Point _lastSpeedPoint;
        private float _speedScale = 1f;
        // 换档限速用的累计距离：每走 1px 才允许笔宽变化约 1.2%。
        private double _scaleTravel;
        private double _smoothSpeed;
        private int _speedBand = 1;
        // 触摸屏压感笔：平滑后的压力，只轻微影响笔宽，且不会细过 75%。
        private float _penPressure = 1f;
        private bool _penHasPressure;
        private ShapePath _activePath;
        private readonly Dictionary<Stroke, UIElement> _inkPaths = new Dictionary<Stroke, UIElement>();

        // libmypaint 实时预览：画布大小的缓冲区 + 位图复用，避免每一笔都新分配 5.7MB。
        private MypaintPainter _mpPainter;
        private Image _mpLiveImage;
        private WriteableBitmap _mpLiveBitmap;
        private byte[] _mpBuffer;
        private bool _mypaintBroken;
        private RectangleGeometry _mpClip;
        private Int32Rect _mpDirtyRect;
        private bool _erasing;
        private Point _lastPoint;
        private bool _drawing;
        private bool _samplingFrames;
        private bool _historyPushed;
        private Point _lastErasePoint;
        private bool _touchEraser;
        // 落笔时锁定的绘制参数：即使画到一半切换了工具，这一笔仍按落笔时的画笔/荧光笔提交。
        private DrawingAttributes _activeAttributes;
        // 笔尖停住 1 秒自动拉直：计时器 + 最后一次真正移动的时间。
        private DispatcherTimer _straightenTimer;
        private DateTime _strokeStillSince;
        private Point _stillAnchor;
        private bool _straightened;
        private double _touchEraserSize;
        private readonly HashSet<int> _eraserTouches = new HashSet<int>();
        private readonly HashSet<int> _activeTouches = new HashSet<int>();
        private static readonly double[] EraserSizes = { 12, 22, 36, 52 };
        private int _pendingSlideIndex;
        private System.Windows.Threading.DispatcherTimer _reloadTimer;
        private int _reloadAttempts;

        public event EventHandler CloseRequested;

        public InkOverlayWindow(PowerPointSession session)
        {
            InitializeComponent();
            _session = session;
            _settings = SettingsStore.Current;

            // 这个窗口本身从不 Show：Content 会被 StageWindow 接管。
            // 所以关闭 Popup 的鼠标事件必须挂在内容根节点上，挂在 Window 上永远收不到。
            RootLayer.AddHandler(PreviewMouseDownEvent,
                new MouseButtonEventHandler(Window_PreviewMouseDown), true);
            RootLayer.AddHandler(PreviewTouchDownEvent,
                new EventHandler<TouchEventArgs>(Window_PreviewTouchDown), true);
            // 粗细滑杆不走 Thumb 拖动：弹层是独立窗口，鼠标捕获不可靠，
            // 直接在外层面板上跟踪按下/移动/抬起。
            WidthPanel.AddHandler(PreviewMouseMoveEvent,
                new MouseEventHandler(RootLayer_PreviewMouseMove), true);
            WidthPanel.AddHandler(PreviewMouseUpEvent,
                new MouseButtonEventHandler(RootLayer_PreviewMouseUp), true);

            // 触摸屏/笔长按一个点不动，会被系统识别成“按住并保持”→ 右键（RightTap），
            // 写字写到一半就被判成右键并中断笔画。批注界面完全自己处理触控，
            // 这里关掉系统手势，并吞掉可能残留的右键/上下文菜单事件。
            Stylus.SetIsPressAndHoldEnabled(RootLayer, false);
            Stylus.SetIsFlicksEnabled(RootLayer, false);
            RootLayer.AddHandler(StylusSystemGestureEvent,
                new StylusSystemGestureEventHandler(RootLayer_StylusSystemGesture), true);
            RootLayer.AddHandler(PreviewMouseRightButtonDownEvent,
                new MouseButtonEventHandler(RootLayer_PreviewRightButton), true);
            RootLayer.AddHandler(PreviewMouseRightButtonUpEvent,
                new MouseButtonEventHandler(RootLayer_PreviewRightButton), true);
            RootLayer.AddHandler(ContextMenuOpeningEvent,
                new ContextMenuEventHandler(RootLayer_ContextMenuOpening), true);
            _index = Math.Max(1, session.CurrentIndex);

            // 永远不激活：窗口只作为 Stage 的内容宿主，绝不抢放映窗口的焦点。

            BuildColorPanel();
            UpdateEraserButton();
            _style = InkStrokeStyle.ParseStyle(_settings.InkStyle);
            RefreshStyleButtons();
            LoadPage(_index);

            // 画笔/荧光笔大小滑杆同步到已保存的数值（按当前工具决定用哪个）。
            SyncWidthControls();

            Closed += OnClosed;
        }

        private void BuildColorPanel()
        {
            foreach (string hex in Palette.Colors)
            {
                var color = AppSettings.ParseColor(hex, Colors.Red);
                var button = new Button
                {
                    Style = (Style)FindResource("SwatchButton"),
                    Background = new SolidColorBrush(color),
                    Tag = hex,
                    ToolTip = hex
                };
                button.Click += (s, e) =>
                {
                    string value = (string)((Button)s).Tag;
                    _settings.InkColorHex = value;
                    SettingsStore.Save();
                    ApplyMode(_mode);
                };
                ColorPanel.Children.Add(button);
            }
        }

        private void LoadPage(int oneBasedIndex)
        {
            if (_loading) return;
            if (_reloadTimer != null) _reloadTimer.Stop();
            _loading = true;
            try
            {
                if (_hasLoaded) SaveCurrentPage();

                _index = Math.Max(1, Math.Min(oneBasedIndex, Math.Max(1, _session.SlideCount)));
                string file = PageFile(_index);
                var strokes = InkStore.LoadStrokes(file);

                _restoring = true;
                Ink.Strokes = strokes;
                AttachStrokeEvents(strokes);
                _restoring = false;
                RefreshInkLayer();
                _last = Ink.Strokes.Clone();
                _hasLoaded = true;

                _undo.Clear();
                _redo.Clear();
                UpdatePageText();
                BoardLayer.Visibility = _whiteboard ? Visibility.Visible : Visibility.Collapsed;
                BtnBoard.IsChecked = _whiteboard;
                if (_whiteboard)
                {
                    SlideImage.Source = null;
                    SlideRoot.Background = Brushes.White;
                }
                else
                {
                    // 不再截取幻灯片做底图：保持窗口透明，让 PowerPoint 自己渲染动画和步骤。
                    SlideImage.Source = null;
                    SlideRoot.Background = Brushes.Transparent;
                }

                if (_handMode)
                {
                    Ink.EditingMode = InkCanvasEditingMode.None;
                    BtnHand.IsChecked = true;
                    SlideRoot.Cursor = Cursors.Arrow;
                }
                else
                {
                    ApplyMode(_mode);
                }
            }
            catch (Exception ex)
            {
                Log.Error("加载批注页失败", ex);
            }
            finally
            {
                _loading = false;

                // 加载期间 PowerPoint 又翻了一页：把最后一次目标补上，避免“第一次点击丢失”。
                if (_pendingSlideIndex > 0)
                {
                    int pending = _pendingSlideIndex;
                    _pendingSlideIndex = 0;
                    if (pending != _index)
                    {
                        Dispatcher.BeginInvoke(new Action(() => HandleSlideChanged(pending)),
                            System.Windows.Threading.DispatcherPriority.Background);
                    }
                }
            }
        }

        private void LoadBackground(int oneBasedIndex)
        {
            SlideImage.Source = null;
            SlideRoot.Background = Brushes.White;
            try
            {
                string path = Path.Combine(AppPaths.Temp, "ink-" + Guid.NewGuid().ToString("N") + ".png");
                _session.ExportSlide(oneBasedIndex, path, 1600, 900);
                var bitmap = InkStore.LoadBitmap(path);
                SlideImage.Source = bitmap;
                try { File.Delete(path); } catch { }
            }
            catch (Exception ex)
            {
                Log.Error("截取幻灯片作为批注底图失败", ex);
            }
        }

        private string PageFile(int oneBasedIndex)
        {
            string prefix = _whiteboard ? "board-" : "slide-";
            return Path.Combine(AppPaths.AnnotationDir(_session.DeckKey), prefix + oneBasedIndex + ".isf");
        }

        public void SetWhiteboard(bool whiteboard)
        {
            if (_whiteboard == whiteboard) return;
            if (_hasLoaded) SaveCurrentPage();
            _whiteboard = whiteboard;
            _hasLoaded = false;
            LoadPage(_index);
        }

        private void Board_Click(object sender, RoutedEventArgs e)
        {
            SetWhiteboard(BtnBoard.IsChecked == true);
        }

        private void AttachStrokeEvents(StrokeCollection collection)
        {
            if (_attached != null) _attached.StrokesChanged -= OnStrokesChanged;
            _attached = collection;
            if (_attached != null) _attached.StrokesChanged += OnStrokesChanged;
        }

        private void SaveCurrentPage()
        {
            try
            {
                if (!_hasLoaded || _session == null || string.IsNullOrEmpty(_session.DeckKey) || _index <= 0) return;
                InkStore.SaveStrokes(Ink.Strokes, PageFile(_index));
            }
            catch (Exception ex)
            {
                Log.Error("保存批注失败", ex);
            }
        }

        private void PushHistory()
        {
            if (_last != null) _undo.Push(_last);
            if (_undo.Count > 40)
            {
                var keep = _undo.ToArray();
                _undo.Clear();
                for (int i = Math.Min(keep.Length, 40) - 1; i >= 0; i--)
                    _undo.Push(keep[i]);
            }
            _redo.Clear();
        }

        private void OnStrokesChanged(object sender, StrokeCollectionChangedEventArgs e)
        {
            if (_restoring || _loading || _drawing || _erasing || _touchEraser) return;
            try
            {
                PushHistory();
                _last = Ink.Strokes.Clone();
                RefreshInkLayer();
                SaveCurrentPage();
            }
            catch (Exception ex)
            {
                Log.Error("记录批注历史失败", ex);
            }
        }

        private void ApplyMode(ToolMode mode)
        {
            _mode = mode;
            _handMode = false;
            BtnHand.IsChecked = false;
            BtnPen.IsChecked = mode == ToolMode.Pen;
            BtnHighlighter.IsChecked = mode == ToolMode.Highlighter;
            BtnEraser.IsChecked = mode == ToolMode.Eraser;

            if (mode == ToolMode.Eraser)
            {
                // 自己处理鼠标输入，避免 InkCanvas 在透明/缩放下收不到笔。
                Ink.EditingMode = InkCanvasEditingMode.None;
                SlideRoot.Cursor = Cursors.Cross;
                return;
            }

            HideEraserRing();

            Color baseColor = _settings.InkColor;
            var attributes = new DrawingAttributes
            {
                // InkCanvas 只存数据；可见轮廓由 InkLayer 用 perfect-freehand 填充。
                Color = Color.FromArgb(0, baseColor.R, baseColor.G, baseColor.B),
                Width = mode == ToolMode.Highlighter ? _settings.HighlighterWidth : _settings.InkWidth,
                Height = mode == ToolMode.Highlighter ? _settings.HighlighterWidth : _settings.InkWidth,
                FitToCurve = false,
                IgnorePressure = true,
                IsHighlighter = mode == ToolMode.Highlighter
            };
            Ink.DefaultDrawingAttributes = attributes;
            Ink.EditingMode = InkCanvasEditingMode.None;
            SlideRoot.Cursor = Cursors.Pen;

            // 切到荧光笔时，粗细面板要跟着显示荧光笔自己的大小。
            SyncWidthControls();
        }

        private void Pen_Click(object sender, RoutedEventArgs e) { ApplyMode(ToolMode.Pen); }
        private void Highlighter_Click(object sender, RoutedEventArgs e) { ApplyMode(ToolMode.Highlighter); }
        private void Eraser_Click(object sender, RoutedEventArgs e) { ApplyMode(ToolMode.Eraser); }

        private void Hand_Click(object sender, RoutedEventArgs e)
        {
            _handMode = BtnHand.IsChecked == true;
            if (_handMode)
            {
                Ink.EditingMode = InkCanvasEditingMode.None;
                SlideRoot.Cursor = Cursors.Arrow;
                BtnPen.IsChecked = false;
                BtnHighlighter.IsChecked = false;
                BtnEraser.IsChecked = false;
            }
            else
            {
                ApplyMode(_mode);
            }
        }

        // 直接用鼠标构造 Stroke：透明覆盖层 + Viewbox 缩放下比 InkCanvas 自带输入可靠。
        private void Surface_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _penHasPressure = false;
            _penPressure = 1f;
            UpdatePenPressure(e);

            // 这一下如果只是用来收起粗细弹层，就不落笔。
            if (_skipSurfaceDown)
            {
                _skipSurfaceDown = false;
                if (_skipSurfaceTimer != null) _skipSurfaceTimer.Stop();
                e.Handled = true;
                return;
            }

            // 触控橡皮手势期间忽略鼠标（第一根手指提升出的鼠标事件），全部走触摸擦除。
            if (_touchEraser)
            {
                e.Handled = true;
                return;
            }

            if (_handMode)
            {
                e.Handled = true;
                _session.Next();
                return;
            }

            Point p = e.GetPosition(Ink);
            _lastPoint = p;

            if (_mode == ToolMode.Eraser)
            {
                _erasing = true;
                _historyPushed = false;
                _lastErasePoint = p;
                ShowEraserRing(p);
                EraseAt(p);
                SlideRoot.CaptureMouse();
                e.Handled = true;
                return;
            }

            // perfect-freehand：实时把轨迹点转成一圈轮廓，由 InkLayer 填充。
            _drawing = true;
            _historyPushed = false;
            // 锁定落笔时的绘制参数，并开始监听“笔尖停住”。
            _activeAttributes = Ink.DefaultDrawingAttributes.Clone();
            _straightened = false;
            _stillAnchor = p;
            _strokeStillSince = DateTime.UtcNow;
            StartStraightenWatch();
            // 落笔时还没有速度数据：从中档偏细起步，避免起笔处鼓出一个圆疙瘩。
            float startScale = MypaintPainter.EncodeWidthScale(0.62f);
            _activePoints = new List<PerfectFreehand.InputPoint>
            {
                new PerfectFreehand.InputPoint(p.X, p.Y,
                    InkStrokeStyle.VectorPressure(startScale, _settings.InkWidth, _style))
            };
            _activeScales = new List<float> { startScale };
            _speedScale = 0.62f;
            _scaleTravel = 0;
            _smoothSpeed = 0.30;
            _speedBand = 1;
            _lastSpeedPoint = p;
            _strokeClock.Restart();
            _lastSampleTicks = _strokeClock.ElapsedTicks;
            StartFrameSampling();

            Color baseColor = _settings.InkColor;
            Color inkColor = _mode == ToolMode.Highlighter
                ? Color.FromArgb(InkStrokeStyle.HighlighterAlpha, baseColor.R, baseColor.G, baseColor.B)
                : baseColor;

            // “中/英”的画笔交给 libmypaint 实时渲染；荧光笔和“中”仍走矢量轮廓。
            bool mypaint = UseMypaint();
            if (mypaint)
            {
                StartMypaintPreview(inkColor);
                mypaint = _mpPainter != null;
            }

            if (mypaint)
            {
                _activePath = null;
                FeedMypaint(p, _activeScales[0]);
                FlushMypaintPreview();
            }
            else
            {
                _activePath = new ShapePath
                {
                    Fill = new SolidColorBrush(inkColor),
                    IsHitTestVisible = false
                };
                InkLayer.Children.Add(_activePath);
                UpdateActivePath(false);
            }

            SlideRoot.CaptureMouse();
            e.Handled = true;
        }

        private void Surface_MouseMove(object sender, MouseEventArgs e)
        {
            if (_touchEraser) return;
            if (!_drawing && !_erasing) return;

            try
            {
                if (e.LeftButton != MouseButtonState.Pressed)
                {
                    FinishStroke();
                    return;
                }

                Point p = e.GetPosition(Ink);
                // 小幅抖动直接忽略；阈值不宜过大，否则慢写时笔迹会显得断续。
                if (Math.Abs(p.X - _lastPoint.X) < 0.4 && Math.Abs(p.Y - _lastPoint.Y) < 0.4)
                    return;
                _lastPoint = p;
                UpdatePenPressure(e);

                if (_erasing)
                {
                    if (_mode == ToolMode.Eraser) ShowEraserRing(p);
                    // 不需要每个像素都做命中检测，走一小段查一次，滑动更顺滑。
                    if ((p - _lastErasePoint).Length >= 5)
                    {
                        _lastErasePoint = p;
                        EraseAt(p);
                    }
                    return;
                }

                if (_activePoints != null)
                    AddActivePoint(p);
            }
            catch (Exception ex)
            {
                // 单次移动异常不应该让整页写不了：记录后把笔迹状态复位。
                Log.Error("笔迹移动处理失败", ex);
                ResetStrokeState();
            }
        }

        /// <summary>
        /// 追加一个轨迹采样点；重复位置直接忽略，避免生成零长度线段。
        /// </summary>
        private void AddActivePoint(Point p)
        {
            if (_activePoints == null) return;
            // 已经拉直：不再追加轨迹点，让直线保持稳定。
            if (_straightened) return;
            if (_activePoints.Count > 0)
            {
                PerfectFreehand.InputPoint last = _activePoints[_activePoints.Count - 1];
                if (Math.Abs(p.X - last.X) < 0.25 && Math.Abs(p.Y - last.Y) < 0.25) return;
            }

            // 只把超过 8px 的位移算作“还在移动”，避免手/笔的细微抖动把停笔计时一次次清零。
            if ((p - _stillAnchor).Length >= 8.0)
            {
                _stillAnchor = p;
                _strokeStillSince = DateTime.UtcNow;
            }

            // 先算速度档位，再把这档的笔宽系数当作该点的轮廓半径；
            // 三档宽度逐点写进轨迹，实时预览与松手后的重绘一致。
            float width = TrackSpeed(p);
            _activePoints.Add(new PerfectFreehand.InputPoint(p.X, p.Y,
                InkStrokeStyle.VectorPressure(width, _settings.InkWidth, _style)));
            if (_activeScales != null) _activeScales.Add(width);
            if (_mpPainter != null) FeedMypaint(p, width);
            else UpdateActivePath(false);
        }

        /// <summary>
        /// 按真实时间算书写速度（px/ms），自动判定“慢/中/快”三档，再编码成能存进笔画的值。
        /// 时间只在这里用：结果逐点存进笔画，回放、导出、重开文件都直接读这份数据，
        /// 所以不会出现“写的时候一种粗细、松手后另一种”。
        /// </summary>
        /// <summary>
        /// 读取触摸屏压感笔的压力并做平滑；压力只做轻微笔宽修正，不参与三档判定。
        /// </summary>
        private void UpdatePenPressure(MouseEventArgs e)
        {
            try
            {
                StylusDevice stylus = e.StylusDevice;
                if (stylus == null || stylus.TabletDevice == null) return;
                if (stylus.TabletDevice.Type != TabletDeviceType.Stylus) return;
                StylusPointCollection points = stylus.GetStylusPoints(Ink);
                if (points == null || points.Count == 0) return;
                float value = points[points.Count - 1].PressureFactor;
                if (float.IsNaN(value)) return;
                _penHasPressure = true;
                _penPressure += (Math.Max(0f, Math.Min(1f, value)) - _penPressure) * 0.3f;
            }
            catch (Exception)
            {
                // 设备断开或取不到点：当作没有压感，不影响书写。
            }
        }

        private float TrackSpeed(Point p)
        {
            double dist = (p - _lastSpeedPoint).Length;
            double dtMs = 0;
            // 移动不足 1px 的采样（按帧补的点、笔尖抖动）不参与测速，
            // 否则会算出“速度≈0”，笔迹一帧粗一帧细，边缘就成了颗粒状。
            if (dist >= 1.0)
            {
                long now = _strokeClock.ElapsedTicks;
                dtMs = _lastSampleTicks == 0
                    ? 0
                    : (now - _lastSampleTicks) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
                _lastSampleTicks = now;
                _lastSpeedPoint = p;
            }
            // 同一帧里的多个事件算不出速度，按 2ms 垫底；长停顿按 40ms 封顶。
            if (dtMs < 2) dtMs = 2;
            if (dtMs > 40) dtMs = 40;

            if (dist >= 1.0)
            {
                double speed = dist / dtMs;                 // px/ms
                // 平滑系数调小：慢写时每帧速度抖动大，收得太快会让笔宽一跳一跳，
                // 落在纸面上就是“颗粒感”。
                _smoothSpeed += (speed - _smoothSpeed) * 0.28;
                _speedBand = ClassifyBand(_smoothSpeed, _speedBand);
                // 只累计有效采样（≥1px）的距离，避免亚像素抖动被重复计入。
                _scaleTravel += dist;
            }

            float target = MypaintPainter.BandWidthScale(_speedBand);

            // 触摸屏压感笔：轻按轻微收细，但压到 0 也只到 75%，
            // 提笔瞬间压力掉下去也不会把收笔压成尖锋；鼠标没有压感，不受影响。
            if (_penHasPressure)
                target = Math.Min(target, 0.75f + 0.25f * _penPressure);

            // 换档过渡 ~28ms：档位是分明的，但笔画上不会出现硬台阶。
            double k = 1 - Math.Exp(-dtMs / 28.0);
            float next = _speedScale + (float)((target - _speedScale) * k);

            // 换档限速按“走过的距离”算，而不是按采样点：高采样率时相邻点只差 1px，
            // 按点限速会让十几个像素就把笔画收成尖锋。现在约每像素最多变 1.2%，
            // 慢↔快整档（42%）至少铺开约 35px，收笔是缓坡而不是尖刺。
            float maxStep = (float)(_scaleTravel * 0.012);
            if (maxStep > 0.035f) maxStep = 0.035f;

            float delta = next - _speedScale;
            if (delta > maxStep) delta = maxStep;
            else if (delta < -maxStep) delta = -maxStep;
            _speedScale += delta;
            _scaleTravel = Math.Max(0, _scaleTravel - Math.Abs(delta) / 0.012);
            return MypaintPainter.EncodeWidthScale(_speedScale);
        }

        /// <summary>
        /// 速度分三档（0=慢 1=中 2=快）。上行、下行用不同阈值（迟滞），
        /// 速度在临界点附近抖动时不会来回换档、把笔画切成一节一节。
        /// </summary>
        private static int ClassifyBand(double speed, int band)
        {
            double up = band == 0 ? 0.32 : 0.80;    // 升档阈值
            double down = band == 2 ? 0.60 : 0.24;  // 降档阈值
            if (speed > up) return Math.Min(2, band + 1);
            if (speed < down) return Math.Max(0, band - 1);
            return band;
        }

        /// <summary>“中/英”风格 + 画笔 + libmypaint 可用时才用位图笔迹。</summary>
        private bool UseMypaint()
        {
            if (_mypaintBroken) return false;
            return MypaintInkImage.Applies(_style, _mode == ToolMode.Highlighter);
        }

        private void StartMypaintPreview(Color color)
        {
            try
            {
                int bytes = MypaintInkImage.LivePixelWidth * MypaintInkImage.LivePixelHeight * 4;
                if (_mpLiveBitmap == null)
                {
                    _mpLiveBitmap = new WriteableBitmap(MypaintInkImage.LivePixelWidth,
                        MypaintInkImage.LivePixelHeight, 96, 96, PixelFormats.Pbgra32, null);
                }
                if (_mpBuffer == null || _mpBuffer.Length != bytes) _mpBuffer = new byte[bytes];
                else ClearMypaintBuffer(_mpDirtyRect);

                // 位图是复用的：先把上一笔画过的那块清掉，否则新笔画旁边会挂着旧墨迹。
                ClearMypaintBitmap(_mpDirtyRect);

                _mpPainter = new MypaintPainter(_settings.InkWidth,
                    color.R / 255f, color.G / 255f, color.B / 255f,
                    MypaintInkImage.CanvasWidth, MypaintInkImage.CanvasHeight, 0, 0, _mpBuffer);

                _mpClip = new RectangleGeometry();
                _mpLiveImage = new Image
                {
                    Source = _mpLiveBitmap,
                    // 位图是 2× 超采样，显示回画布大小由 WPF 缩小，顺带把边缘磨平。
                    Width = MypaintInkImage.CanvasWidth,
                    Height = MypaintInkImage.CanvasHeight,
                    IsHitTestVisible = false,
                    // 位图是整块画布，只让“已经画过的范围”参与合成，
                    // 否则每帧都要混合一张半透明大图。
                    Clip = _mpClip
                };
                RenderOptions.SetBitmapScalingMode(_mpLiveImage, BitmapScalingMode.HighQuality);
                InkLayer.Children.Add(_mpLiveImage);
            }
            catch (Exception ex)
            {
                _mypaintBroken = true;
                Log.Error("libmypaint 预览初始化失败，退回矢量笔迹", ex);
                StopMypaintPreview();
            }
        }

        /// <summary>清掉复用缓冲里上一笔的像素（只在它画过的范围内清，不必整块 23MB 抹一遍）。</summary>
        private void ClearMypaintBuffer(Int32Rect area)
        {
            if (_mpBuffer == null || area.Width <= 0 || area.Height <= 0) return;
            int stride = MypaintInkImage.LivePixelWidth * 4;
            for (int row = 0; row < area.Height; row++)
                Array.Clear(_mpBuffer, (area.Y + row) * stride + area.X * 4, area.Width * 4);
        }

        private void ClearMypaintBitmap(Int32Rect area)
        {
            if (_mpLiveBitmap == null || area.Width <= 0 || area.Height <= 0) return;
            var zeros = new byte[area.Width * area.Height * 4];
            _mpLiveBitmap.WritePixels(area, zeros, area.Width * 4, 0);
        }

        private void FeedMypaint(Point p, float widthCode)
        {
            if (_mpPainter == null) return;
            // widthCode 是笔宽系数的编码（0.5=满宽，1=最细），由 TrackSpeed 按速度算好。
            _mpPainter.StrokeTo((float)p.X, (float)p.Y, widthCode);
            FlushMypaintPreview();
        }

        private void FlushMypaintPreview()
        {
            if (_mpPainter == null || _mpLiveBitmap == null) return;

            int left, top, right, bottom;
            if (!_mpPainter.TakePending(out left, out top, out right, out bottom)) return;

            _mpLiveBitmap.WritePixels(new Int32Rect(left, top, right - left, bottom - top),
                _mpPainter.Pixels, _mpPainter.Stride, top * _mpPainter.Stride + left * 4);

            if (_mpClip != null)
            {
                // Clip 用的是画布坐标，脏矩形要除回超采样倍数。
                int scale = MypaintPainter.RenderScale;
                Rect area = new Rect(left / (double)scale, top / (double)scale,
                    (right - left) / (double)scale, (bottom - top) / (double)scale);
                Rect current = _mpClip.Rect;
                _mpClip.Rect = current.IsEmpty ? area : Rect.Union(current, area);
            }
        }

        private void StopMypaintPreview()
        {
            if (_mpLiveImage != null)
            {
                InkLayer.Children.Remove(_mpLiveImage);
                _mpLiveImage = null;
            }
            if (_mpPainter != null)
            {
                int left, top, right, bottom;
                if (_mpPainter.TryGetDirtyBounds(out left, out top, out right, out bottom))
                {
                    // 记住这一笔画到哪儿，下一次落笔只清这一块。
                    _mpDirtyRect = new Int32Rect(left, top, right - left, bottom - top);
                }
                _mpPainter.Dispose();
                _mpPainter = null;
            }
        }

        /// <summary>
        /// Windows 会把高速移动的 MouseMove 合并掉，快速写逗号时点会太少。
        /// 落笔期间每帧再补采一次鼠标位置，相当于把采样率提到刷新率。
        /// </summary>
        private void StartFrameSampling()
        {
            if (_samplingFrames) return;
            _samplingFrames = true;
            CompositionTarget.Rendering += OnSamplingFrame;
        }

        private void StopFrameSampling()
        {
            if (!_samplingFrames) return;
            _samplingFrames = false;
            CompositionTarget.Rendering -= OnSamplingFrame;
        }

        private void OnSamplingFrame(object sender, EventArgs e)
        {
            if (!_drawing || _activePoints == null || _touchEraser) return;
            if (_mode == ToolMode.Eraser) return;
            AddActivePoint(Mouse.GetPosition(Ink));
        }

        /// <summary>
        /// 笔尖停住 1.5 秒自动拉直：每 100ms 检查一次，期间移动超过 2px 就重新计时。
        /// 荧光笔按“重点划线”的习惯吸附成与屏幕水平或垂直的直线。
        /// </summary>
        private void StartStraightenWatch()
        {
            if (_straightenTimer == null)
            {
                _straightenTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
                _straightenTimer.Tick += (s, e) => TryStraightenStroke();
            }
            _straightenTimer.Start();
        }

        private void StopStraightenWatch()
        {
            if (_straightenTimer != null) _straightenTimer.Stop();
        }

        private void TryStraightenStroke()
        {
            if (!_drawing || _straightened || _activePath == null || _activePoints == null) return;
            if (_activePoints.Count < 2) return;
            if ((DateTime.UtcNow - _strokeStillSince).TotalMilliseconds < 1500) return;

            PerfectFreehand.InputPoint first = _activePoints[0];
            PerfectFreehand.InputPoint last = _activePoints[_activePoints.Count - 1];
            double startX = first.X;
            double startY = first.Y;
            double endX = last.X;
            double endY = last.Y;
            double dx = endX - startX;
            double dy = endY - startY;
            // 起终点太近多半是打点/短笔画，保持原样，不拉成一条线。
            if (Math.Sqrt(dx * dx + dy * dy) < 20) return;

            // 荧光笔：手画的重点线不可能完全直，停留后吸附成水平或垂直直线。
            // 方向判断与松手吸附共用一套：主方向不够明显（接近 45° 斜线）就不吸附，避免误判。
            if (_activeAttributes != null && _activeAttributes.IsHighlighter)
            {
                Point snapStart, snapEnd;
                if (!TrySnapHighlighterToAxis(_activePoints, out snapStart, out snapEnd)) return;
                startX = snapStart.X;
                startY = snapStart.Y;
                endX = snapEnd.X;
                endY = snapEnd.Y;
            }

            float scale = _activeScales != null && _activeScales.Count > 0
                ? _activeScales[_activeScales.Count - 1]
                : 0.5f;

            // 把整笔替换成起点 → 当前点的直线，抬起后按这条直线提交。
            _activePoints = new List<PerfectFreehand.InputPoint>
            {
                new PerfectFreehand.InputPoint(startX, startY, first.Pressure),
                new PerfectFreehand.InputPoint(endX, endY, last.Pressure)
            };
            _activeScales = new List<float> { scale, scale };
            _straightened = true;
            StopStraightenWatch();
            UpdateActivePath(true);
        }

        /// <summary>
        /// 荧光笔吸附成“从起笔点到收笔点”的直线：先判断这一笔到底想画横线还是竖直线，
        /// 只有方向足够明确时才吸附；斜着画的重点线、拐弯的笔画一律保持原样，避免误判。
        /// 返回 true 时 start 为起笔点，end 为吸附后的收笔点（另一坐标与起笔点对齐）。
        /// </summary>
        private static bool TrySnapHighlighterToAxis(List<PerfectFreehand.InputPoint> points,
            out Point start, out Point end)
        {
            start = default(Point);
            end = default(Point);
            if (points == null || points.Count < 2) return false;

            PerfectFreehand.InputPoint first = points[0];
            PerfectFreehand.InputPoint last = points[points.Count - 1];
            double dx = last.X - first.X;
            double dy = last.Y - first.Y;
            // 起终点太近：打点/短笔画，不吸附。
            if (Math.Sqrt(dx * dx + dy * dy) < 24) return false;

            double minX = first.X, maxX = first.X;
            double minY = first.Y, maxY = first.Y;
            for (int i = 1; i < points.Count; i++)
            {
                PerfectFreehand.InputPoint p = points[i];
                if (p.X < minX) minX = p.X;
                if (p.X > maxX) maxX = p.X;
                if (p.Y < minY) minY = p.Y;
                if (p.Y > maxY) maxY = p.Y;
            }

            double spanX = maxX - minX;
            double spanY = maxY - minY;
            // 包围盒跨度至少是另一方向的 1.7 倍（偏离坐标轴约 30° 以内）才算“想画横/竖线”；
            // 同时起终点连线也要同向，防止“先横后竖”的拐弯笔画被硬掰成直线。
            const double Dominance = 1.7;
            const double ChordRatio = 1.4;

            start = new Point(first.X, first.Y);
            if (dx != 0 && spanX >= spanY * Dominance && Math.Abs(dx) >= Math.Abs(dy) * ChordRatio)
            {
                end = new Point(last.X, first.Y);
                return Math.Abs(end.X - start.X) >= 24;
            }

            if (dy != 0 && spanY >= spanX * Dominance && Math.Abs(dy) >= Math.Abs(dx) * ChordRatio)
            {
                end = new Point(first.X, last.Y);
                return Math.Abs(end.Y - start.Y) >= 24;
            }

            return false;
        }

        private void Surface_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (_touchEraser) return;

            try
            {
                // 抬起位置也要算一个采样点：极快的一笔可能只有 Down/Up 两个点。
                if (_drawing) AddActivePoint(e.GetPosition(Ink));

                FinishStroke();
            }
            catch (Exception ex)
            {
                // 提交失败时不能把 _drawing 留在 true，否则后续事件会反复走坏路径。
                Log.Error("笔迹提交失败", ex);
                ResetStrokeState();
            }
            e.Handled = true;
        }

        private void Surface_MouseWheel(object sender, MouseWheelEventArgs e)
        {
            // 白板 / 书写中 / 擦除中 / 防误触 / 触控橡皮期间不响应滚轮；
            // 画笔和橡皮擦模式下滚轮也不翻页，避免批注时误触翻页（翻页用两侧按钮）。
            if (_whiteboard || _drawing || _erasing || _touchEraser
                || SettingsStore.Current.GuardEnabled
                || _mode == ToolMode.Pen || _mode == ToolMode.Eraser)
                return;
            try
            {
                if (e.Delta < 0) _session.Next();
                else _session.Previous();
            }
            catch { }
            e.Handled = true;
        }

        private void Surface_LostMouseCapture(object sender, MouseEventArgs e)
        {
            FinishStroke();
        }

        private void FinishStroke()
        {
            StopFrameSampling();
            StopStraightenWatch();

            if (_drawing)
            {
                UpdateActivePath(true);
                List<PerfectFreehand.InputPoint> points = _activePoints;
                List<float> scales = _activeScales;
                ShapePath path = _activePath;
                DrawingAttributes activeAttributes = _activeAttributes;

                // 荧光笔：松手就把整笔换成“起笔点 → 收笔点”的水平/垂直直线。
                // 之前只在笔尖按住不动 1.5 秒时才吸附，用户画完一抬笔就走不到那段逻辑，
                // 所以永远“不会自动变直”。这里在提交前再吸附一次，松手即生效。
                if (activeAttributes != null && activeAttributes.IsHighlighter && points != null)
                {
                    Point snapStart, snapEnd;
                    if (TrySnapHighlighterToAxis(points, out snapStart, out snapEnd))
                    {
                        PerfectFreehand.InputPoint snapFirst = points[0];
                        PerfectFreehand.InputPoint snapLast = points[points.Count - 1];
                        float snapWidth = scales != null && scales.Count > 0
                            ? scales[scales.Count - 1]
                            : 0.5f;
                        points = new List<PerfectFreehand.InputPoint>
                        {
                            new PerfectFreehand.InputPoint(snapStart.X, snapStart.Y, snapFirst.Pressure),
                            new PerfectFreehand.InputPoint(snapEnd.X, snapEnd.Y, snapLast.Pressure)
                        };
                        scales = new List<float> { snapWidth, snapWidth };

                        // 排查用：确认这一笔确实走了吸附（而不是画完还是原轨迹）。
                        Log.Info("荧光笔吸附为" + (Math.Abs(snapEnd.Y - snapStart.Y) < 0.5 ? "水平" : "垂直")
                                 + "直线，跨度 " + (int)Math.Max(Math.Abs(snapEnd.X - snapStart.X),
                                     Math.Abs(snapEnd.Y - snapStart.Y)) + "px");
                    }
                }
                bool hasPreview = path != null || _mpPainter != null;
                _activePoints = null;
                _activeScales = null;
                _activePath = null;
                _activeAttributes = null;
                _straightened = false;
                _drawing = false;
                StopMypaintPreview();

                // 单击/极短的一笔也要留下墨点（打点），不再整笔丢弃。
                if (points != null && points.Count > 0 && hasPreview)
                {
                    if (points.Count == 1)
                        points.Add(new PerfectFreehand.InputPoint(points[0].X, points[0].Y, 0.5));

                    // 优先用落笔时锁定的参数：画到一半切工具/翻页也不会把荧光笔提交成画笔。
                    DrawingAttributes attributes = activeAttributes != null
                        ? activeAttributes.Clone()
                        : Ink.DefaultDrawingAttributes.Clone();
                    var stylusPoints = new StylusPointCollection();
                    for (int i = 0; i < points.Count; i++)
                    {
                        // “中/英”把笔宽系数存在压感字段里（0.5=满宽），回放和导出直接读，
                        // 松手后的笔迹与实时预览逐点一致；“中”仍存 0.5。
                        float width = 0.5f;
                        if (scales != null && scales.Count > 0)
                            width = scales[Math.Min(i, scales.Count - 1)];
                        stylusPoints.Add(new StylusPoint(points[i].X, points[i].Y, width));
                    }

                    var stroke = new Stroke(stylusPoints, attributes);
                    _restoring = true;
                    try { Ink.Strokes.Add(stroke); }
                    finally { _restoring = false; }

                    // 用落笔后的正式轮廓重画：打点会变成圆形，普通笔画与实时预览一致。
                    if (path != null) InkLayer.Children.Remove(path);
                    AddInkPath(stroke);

                    PushHistory();
                    _last = Ink.Strokes.Clone();
                    SaveCurrentPage();
                }
                else if (path != null)
                {
                    InkLayer.Children.Remove(path);
                }
            }
            else if (_erasing)
            {
                _last = Ink.Strokes.Clone();
                SaveCurrentPage();
            }

            _erasing = false;
            if (SlideRoot.IsMouseCaptured) SlideRoot.ReleaseMouseCapture();
        }

        /// <summary>
        /// 异常兜底：一次性复位所有笔迹相关状态，避免“一次异常后整页再也画不了”。
        /// 只在 catch 里调用，正常路径仍走 FinishStroke。
        /// </summary>
        private void ResetStrokeState()
        {
            _drawing = false;
            _erasing = false;
            StopFrameSampling();
            StopStraightenWatch();
            StopMypaintPreview();
            _activePoints = null;
            _activeScales = null;
            _activePath = null;
            _activeAttributes = null;
            _straightened = false;
            try
            {
                if (SlideRoot.IsMouseCaptured) SlideRoot.ReleaseMouseCapture();
            }
            catch { }
        }

        private void RefreshInkLayer()
        {
            StopMypaintPreview();
            InkLayer.Children.Clear();
            _inkPaths.Clear();
            _activePath = null;
            _activePoints = null;

            foreach (Stroke stroke in Ink.Strokes)
                AddInkPath(stroke);
        }

        private void AddInkPath(Stroke stroke)
        {
            if (stroke == null || _inkPaths.ContainsKey(stroke)) return;
            UIElement visual = CreateInkVisual(stroke);
            _inkPaths[stroke] = visual;
            InkLayer.Children.Add(visual);
        }

        private void RemoveInkPath(Stroke stroke)
        {
            UIElement visual;
            if (stroke == null || !_inkPaths.TryGetValue(stroke, out visual)) return;
            InkLayer.Children.Remove(visual);
            _inkPaths.Remove(stroke);
        }

        /// <summary>一笔对应一个可视元素：libmypaint 位图，或 perfect-freehand 填充轮廓。</summary>
        private UIElement CreateInkVisual(Stroke stroke)
        {
            DrawingAttributes attributes = stroke.DrawingAttributes;
            if (!attributes.IsHighlighter && MypaintInkImage.Applies(_style, false))
            {
                try
                {
                    Rect bounds;
                    BitmapSource bitmap = MypaintInkImage.RenderStroke(stroke, _style, out bounds);
                    if (bitmap != null)
                    {
                        var image = new Image
                        {
                            Source = bitmap,
                            Width = bounds.Width,
                            Height = bounds.Height,
                            Stretch = Stretch.Fill,
                            IsHitTestVisible = false
                        };
                        // 2× 超采样位图缩回显示尺寸，用高质量缩放磨掉边缘台阶。
                        RenderOptions.SetBitmapScalingMode(image, BitmapScalingMode.HighQuality);
                        Canvas.SetLeft(image, bounds.X);
                        Canvas.SetTop(image, bounds.Y);
                        return image;
                    }
                }
                catch (Exception ex)
                {
                    Log.Error("libmypaint 重绘笔迹失败，退回矢量轮廓", ex);
                }
            }

            return CreateInkPath(stroke);
        }

        private ShapePath CreateInkPath(Stroke stroke)
        {
            DrawingAttributes attributes = stroke.DrawingAttributes;
            Color c = attributes.Color;
            Color color = attributes.IsHighlighter
                ? Color.FromArgb(InkStrokeStyle.HighlighterAlpha, c.R, c.G, c.B)
                : Color.FromRgb(c.R, c.G, c.B);

            var path = new ShapePath
            {
                Fill = new SolidColorBrush(color),
                IsHitTestVisible = false
            };

            var points = new List<PerfectFreehand.InputPoint>();
            foreach (StylusPoint p in stroke.StylusPoints)
                // 压感字段是“中/英”的逐点笔宽系数，换算回轮廓半径。
                points.Add(new PerfectFreehand.InputPoint(p.X, p.Y,
                    InkStrokeStyle.VectorPressure(p.PressureFactor, attributes.Width, _style)));

            double length = InkStrokeStyle.PathLength(points);

            // 打点/短笔画：画成圆头粗线，避免笔锋在极短距离内收成菱形。
            if (length < InkStrokeStyle.ShortLength(attributes.Width))
            {
                StylusPoint first = stroke.StylusPoints[0];
                StylusPoint lastPoint = stroke.StylusPoints[stroke.StylusPoints.Count - 1];
                path.Data = InkStrokeStyle.BuildShortStroke(
                    new Point(first.X, first.Y), new Point(lastPoint.X, lastPoint.Y),
                    InkStrokeStyle.ShortStrokeWidth(attributes.Width, _style, attributes.IsHighlighter));
                return path;
            }

            PerfectFreehand.Options options =
                InkStrokeStyle.Create(attributes.Width, attributes.IsHighlighter, true, length, _style);
            path.Data = BuildOutlineGeometry(PerfectFreehand.GetStroke(points, options));
            return path;
        }

        private void UpdateActivePath(bool last)
        {
            // libmypaint 预览自己画位图，这里不能再叠一层矢量轮廓。
            if (_activePath == null || _activePoints == null || _mpPainter != null) return;

            bool highlighter = _mode == ToolMode.Highlighter;
            double width = highlighter ? _settings.HighlighterWidth : _settings.InkWidth;
            double length = InkStrokeStyle.PathLength(_activePoints);

            // 实时预览也走同样的短笔画规则：起笔阶段是个圆点，随距离自然变成笔画。
            if (length < InkStrokeStyle.ShortLength(width))
            {
                PerfectFreehand.InputPoint first = _activePoints[0];
                PerfectFreehand.InputPoint lastPoint = _activePoints[_activePoints.Count - 1];
                _activePath.Data = InkStrokeStyle.BuildShortStroke(
                    new Point(first.X, first.Y), new Point(lastPoint.X, lastPoint.Y),
                    InkStrokeStyle.ShortStrokeWidth(width, _style, highlighter));
                return;
            }

            PerfectFreehand.Options options = InkStrokeStyle.Create(width, highlighter, last, length, _style);
            _activePath.Data = BuildOutlineGeometry(PerfectFreehand.GetStroke(_activePoints, options));
        }

        private static Geometry BuildOutlineGeometry(List<Point> outline)
        {
            if (outline == null || outline.Count < 2) return null;

            // 轮廓点之间用三次贝塞尔穿过去（Catmull-Rom 转贝塞尔），而不是直接连直线：
            // 粗笔时轮廓点本来就稀（4~5px 一个），直连会看出明显的折线/多边形感。
            // 只在方向变化平缓的段上做平滑，笔头那种接近 180° 的急转保持直线，
            // 免得控制点把圆头“吹”出去变形。
            int n = outline.Count;
            var geometry = new StreamGeometry { FillRule = FillRule.Nonzero };
            using (StreamGeometryContext context = geometry.Open())
            {
                context.BeginFigure(outline[0], true, true);
                for (int i = 0; i < n; i++)
                {
                    Point p0 = outline[(i - 1 + n) % n];
                    Point p1 = outline[i];
                    Point p2 = outline[(i + 1) % n];
                    Point p3 = outline[(i + 2) % n];

                    double span = (p2 - p1).Length;
                    if (IsGentleTurn(p0, p1, p2) && IsGentleTurn(p1, p2, p3))
                    {
                        // 控制点长度不超过本段的一半，避免急弯处出现鼓包。
                        Point c1 = OffsetClamped(p1, (p2.X - p0.X) / 6.0, (p2.Y - p0.Y) / 6.0, span * 0.5);
                        Point c2 = OffsetClamped(p2, (p3.X - p1.X) / -6.0, (p3.Y - p1.Y) / -6.0, span * 0.5);
                        context.BezierTo(c1, c2, p2, true, false);
                    }
                    else
                    {
                        context.LineTo(p2, true, false);
                    }
                }
            }
            geometry.Freeze();
            return geometry;
        }

        /// <summary>相邻两段夹角小于约 75° 才算平缓，可以安全地用贝塞尔圆掉。</summary>
        private static bool IsGentleTurn(Point a, Point b, Point c)
        {
            double ax = b.X - a.X, ay = b.Y - a.Y;
            double bx = c.X - b.X, by = c.Y - b.Y;
            double la = Math.Sqrt(ax * ax + ay * ay);
            double lb = Math.Sqrt(bx * bx + by * by);
            if (la < 1e-6 || lb < 1e-6) return false;
            return (ax * bx + ay * by) / (la * lb) > 0.26;
        }

        private static Point OffsetClamped(Point origin, double dx, double dy, double maxLength)
        {
            double len = Math.Sqrt(dx * dx + dy * dy);
            if (len > maxLength && len > 1e-6)
            {
                double k = maxLength / len;
                dx *= k;
                dy *= k;
            }
            return new Point(origin.X + dx, origin.Y + dy);
        }

        private void EraseAt(Point p)
        {
            EraseAt(p, Math.Max(8, Math.Min(80, _settings.EraserSize)));
        }

        private void EraseAt(Point p, double size)
        {
            size = Math.Max(8, Math.Min(160, size));
            Rect area = new Rect(p.X - size / 2, p.Y - size / 2, size, size);

            // 圆形套索：只擦掉橡皮正下方的一段，笔画其余部分保留，而不是整笔删除。
            double radius = size / 2.0;
            var lasso = new List<Point>(32);
            for (int i = 0; i < 32; i++)
            {
                double a = Math.PI * 2 * i / 32;
                lasso.Add(new Point(p.X + Math.Cos(a) * radius, p.Y + Math.Sin(a) * radius));
            }

            StrokeCollection remove = null;
            StrokeCollection add = null;

            foreach (Stroke stroke in Ink.Strokes)
            {
                if (!stroke.GetBounds().IntersectsWith(area)) continue;
                if (!stroke.HitTest(p, size)) continue;

                if (remove == null) remove = new StrokeCollection();
                remove.Add(stroke);

                foreach (Stroke fragment in stroke.GetEraseResult(lasso))
                {
                    if (fragment.StylusPoints.Count >= 2)
                    {
                        if (add == null) add = new StrokeCollection();
                        add.Add(fragment);
                    }
                }
            }

            if (remove == null) return;

            // 一整段擦除只记一次历史，避免每个笔画移除都触发全量克隆 + 存盘。
            if (!_historyPushed)
            {
                PushHistory();
                _historyPushed = true;
            }

            foreach (Stroke stroke in remove) RemoveInkPath(stroke);
            Ink.Strokes.Remove(remove);
            if (add != null)
            {
                Ink.Strokes.Add(add);
                foreach (Stroke stroke in add) AddInkPath(stroke);
            }
        }

        private void EraserSize_Click(object sender, RoutedEventArgs e)
        {
            int index = Array.IndexOf(EraserSizes, _settings.EraserSize);
            if (index < 0) index = 1;
            _settings.EraserSize = EraserSizes[(index + 1) % EraserSizes.Length];
            SettingsStore.Save();
            UpdateEraserButton();
            if (_mode == ToolMode.Eraser) ShowEraserRing(_lastPoint);
        }

        private void UpdateEraserButton()
        {
            double size = Math.Max(8, Math.Min(80, _settings.EraserSize));
            double dot = 6 + (size - EraserSizes[0]) * (10.0 / (EraserSizes[EraserSizes.Length - 1] - EraserSizes[0]));
            dot = Math.Max(6, Math.Min(16, dot));
            EraserDot.Width = dot;
            EraserDot.Height = dot;
            BtnEraserSize.ToolTip = "橡皮大小：" + ((int)size) + "（点击切换）";
        }

        private void ShowEraserRing(Point p)
        {
            ShowEraserRing(p, Math.Max(8, Math.Min(80, _settings.EraserSize)));
        }

        private void ShowEraserRing(Point p, double size)
        {
            size = Math.Max(8, Math.Min(160, size));
            EraserRing.Width = size;
            EraserRing.Height = size;
            EraserRingShadow.Width = size;
            EraserRingShadow.Height = size;

            double left = p.X - size / 2;
            double top = p.Y - size / 2;
            Canvas.SetLeft(EraserRing, left);
            Canvas.SetTop(EraserRing, top);
            Canvas.SetLeft(EraserRingShadow, left);
            Canvas.SetTop(EraserRingShadow, top);

            EraserRing.Visibility = Visibility.Visible;
            EraserRingShadow.Visibility = Visibility.Visible;
        }

        private void HideEraserRing()
        {
            EraserRing.Visibility = Visibility.Collapsed;
            EraserRingShadow.Visibility = Visibility.Collapsed;
        }

        private void Surface_MouseLeave(object sender, MouseEventArgs e)
        {
            HideEraserRing();
        }

        // 触控橡皮：三指（或压掌）自动进入橡皮擦，避免双指误触；
        // 只要还有手指按着就一直保持橡皮，全部松手后才回到笔画。
        private void EnterTouchEraser()
        {
            // 提交第一根手指正在画的笔画（不触发点击翻页）。
            FinishStroke();

            _touchEraser = true;
            _erasing = true;
            _historyPushed = false;
        }

        // 接触面积 → 橡皮直径：手指/proximity 小面积得到小橡皮，压掌得到大橡皮。
        private double TouchEraserSize(TouchEventArgs e)
        {
            Rect contact = e.GetTouchPoint(this).Bounds;
            double scale = VisualTreeHelper.GetDpi(this).DpiScaleX;
            if (scale <= 0) scale = 1;
            double extent = Math.Max(contact.Width, contact.Height) / scale;
            return Math.Max(18, Math.Min(140, extent * 1.9));
        }

        private void Surface_TouchDown(object sender, TouchEventArgs e)
        {
            _activeTouches.Add(e.TouchDevice.Id);

            double size = TouchEraserSize(e);

            // 已在橡皮手势中：新落下的手指也加入擦除。
            if (_touchEraser)
            {
                _eraserTouches.Add(e.TouchDevice.Id);
                e.Handled = true;
                try { SlideRoot.CaptureTouch(e.TouchDevice); } catch { }

                Point p = e.GetTouchPoint(Ink).Position;
                _lastPoint = p;
                _lastErasePoint = p;
                _touchEraserSize = size;
                EraseAt(p, size);
                ShowEraserRing(p, size);
                return;
            }

            // 触发条件：同时按下三个手指；或者单指接触面积很大（压掌）。
            Rect contact = e.GetTouchPoint(this).Bounds;
            double scale = VisualTreeHelper.GetDpi(this).DpiScaleX;
            if (scale <= 0) scale = 1;
            double extent = Math.Max(contact.Width, contact.Height) / scale;

            bool threeFingers = _activeTouches.Count >= 3;
            bool palm = extent >= 55;
            if (!threeFingers && !palm)
            {
                // 单指/双指：交回 WPF，不进入橡皮，避免双指误触。
                return;
            }

            Log.Info("进入触控橡皮（" + (threeFingers ? "三指" : "压掌 " + ((int)extent) + " DIP")
                     + "，橡皮 " + ((int)size) + "）");
            EnterTouchEraser();

            _eraserTouches.Add(e.TouchDevice.Id);
            e.Handled = true;
            try { SlideRoot.CaptureTouch(e.TouchDevice); } catch { }

            Point p2 = e.GetTouchPoint(Ink).Position;
            _lastPoint = p2;
            _lastErasePoint = p2;
            _touchEraserSize = size;
            EraseAt(p2, size);
            ShowEraserRing(p2, size);
        }

        private void Surface_TouchMove(object sender, TouchEventArgs e)
        {
            if (!_touchEraser) return;

            try
            {
                // 手势开始时已经在屏幕上的手指（先落下的那一指）也纳入擦除。
                if (!_eraserTouches.Contains(e.TouchDevice.Id))
                {
                    _eraserTouches.Add(e.TouchDevice.Id);
                    try { SlideRoot.CaptureTouch(e.TouchDevice); } catch { }
                }

                e.Handled = true;
                double size = TouchEraserSize(e);
                Point p = e.GetTouchPoint(Ink).Position;
                _lastPoint = p;
                _touchEraserSize = size;
                ShowEraserRing(p, size);

                // 沿移动轨迹补点擦除，快速滑动也不会漏掉笔画。
                double step = Math.Max(4, size / 5);
                double dist = (p - _lastErasePoint).Length;
                if (dist >= step)
                {
                    int count = (int)(dist / step);
                    for (int i = 1; i <= count; i++)
                    {
                        double t = (double)i * step / dist;
                        var q = new Point(
                            _lastErasePoint.X + (p.X - _lastErasePoint.X) * t,
                            _lastErasePoint.Y + (p.Y - _lastErasePoint.Y) * t);
                        EraseAt(q, size);
                    }
                    _lastErasePoint = p;
                }
            }
            catch (Exception ex)
            {
                // 触摸点或擦除出错时就地复位，避免后续每次触摸都抛异常。
                Log.Error("触控擦除移动处理失败", ex);
                ResetStrokeState();
            }
        }

        private void Surface_TouchUp(object sender, TouchEventArgs e)
        {
            _activeTouches.Remove(e.TouchDevice.Id);
            if (!_touchEraser) return;

            _eraserTouches.Remove(e.TouchDevice.Id);
            e.Handled = true;
            try
            {
                if (e.TouchDevice.Captured == SlideRoot)
                    SlideRoot.ReleaseTouchCapture(e.TouchDevice);
            }
            catch { }

            try
            {
                // 全部手指松开才算结束：结束前一直是橡皮，不会中途回到笔画。
                if (_activeTouches.Count == 0)
                {
                    _touchEraser = false;
                    _erasing = false;
                    _eraserTouches.Clear();
                    _last = Ink.Strokes.Clone();
                    SaveCurrentPage();
                    HideEraserRing();
                    Log.Info("触控橡皮结束，回到笔画");
                }
            }
            catch (Exception ex)
            {
                // 收尾（克隆/保存）失败时也要回到可书写的干净状态。
                Log.Error("触控擦除结束处理失败", ex);
                ResetStrokeState();
            }
        }

        private void Width_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button == null) return;
            double width;
            if (!double.TryParse(button.Tag as string, out width)) return;

            SetCurrentToolWidth(width);
            SyncWidthControls();
            SettingsStore.Save();
            ApplyMode(_mode == ToolMode.Highlighter ? ToolMode.Highlighter : ToolMode.Pen);

            // 和圆点合并：点预设除了套用这一档，也把同一个面板打开，接着拖滑杆/按 +/- 微调。
            OpenWidthPopup();
        }

        private void WidthSlider_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (_settings == null || _updatingWidth) return;

            double width = Math.Round(e.NewValue);
            if (Math.Abs(width - CurrentToolWidth) < 0.5) return;

            SetCurrentToolWidth(width);
            UpdateWidthText();
            SettingsStore.Save();

            // 当前是画笔/荧光笔时立刻把新宽度应用到落笔参数；橡皮擦不改工具。
            if (_mode == ToolMode.Pen || _mode == ToolMode.Highlighter)
                ApplyMode(_mode);
        }

        /// <summary>工具栏上的圆点按钮：单击打开/收起自定义大小面板。</summary>
        private void WidthCustom_Click(object sender, RoutedEventArgs e)
        {
            if (WidthOpen) CloseWidthPopup();
            else OpenWidthPopup();
        }

        /// <summary>面板里的 -/+ 按钮，保证鼠标一定能改大小。</summary>
        private void WidthStep_Click(object sender, RoutedEventArgs e)
        {
            var button = sender as Button;
            if (button == null) return;

            double delta;
            if (!double.TryParse(button.Tag as string, out delta)) return;
            StepCurrentWidth(delta);
        }

        private void StepCurrentWidth(double delta)
        {
            double min = HighlighterMode ? 6 : 1;
            double max = HighlighterMode ? 60 : 40;
            double width = Math.Max(min, Math.Min(max, Math.Round(CurrentToolWidth + delta)));
            if (Math.Abs(width - CurrentToolWidth) < 0.5) return;

            SetCurrentToolWidth(width);
            SyncWidthControls();
            SettingsStore.Save();

            if (_mode == ToolMode.Pen || _mode == ToolMode.Highlighter)
                ApplyMode(_mode);
        }

        /// <summary>
        /// 滑杆的鼠标拖动由外层 Border 接管：按下时立即按位置取值，
        /// 之后在内容根节点上跟踪移动，不依赖 Thumb 的鼠标捕获。
        /// </summary>
        private void WidthTrack_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left) return;
            _widthDragging = true;
            try { WidthTrack.CaptureMouse(); } catch { }
            SetWidthFromPoint(e.GetPosition(WidthSlider));
            e.Handled = true;
        }

        private void WidthTrack_LostMouseCapture(object sender, MouseEventArgs e)
        {
            // 正常抬起会在 EndWidthDrag 里主动释放，这里只兜底异常丢失。
            if (_widthDragging) EndWidthDrag();
        }

        private void RootLayer_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            if (!_widthDragging) return;

            if (e.LeftButton != MouseButtonState.Pressed)
            {
                EndWidthDrag();
                return;
            }

            SetWidthFromPoint(e.GetPosition(WidthSlider));
            e.Handled = true;
        }

        private void RootLayer_PreviewMouseUp(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left || !_widthDragging) return;
            EndWidthDrag();
            e.Handled = true;
        }

        /// <summary>按滑杆内的横向位置换算笔宽，位置超出两端时夹到当前工具的范围。</summary>
        private void SetWidthFromPoint(Point p)
        {
            if (_settings == null || WidthSlider.ActualWidth <= 0) return;

            double ratio = Math.Max(0, Math.Min(1, p.X / WidthSlider.ActualWidth));
            double width = Math.Round(WidthSlider.Minimum
                + ratio * (WidthSlider.Maximum - WidthSlider.Minimum));
            if (Math.Abs(width - CurrentToolWidth) < 0.5) return;

            SetCurrentToolWidth(width);
            _updatingWidth = true;
            WidthSlider.Value = Math.Max(WidthSlider.Minimum, Math.Min(WidthSlider.Maximum, width));
            _updatingWidth = false;
            UpdateWidthText();
        }

        private void EndWidthDrag()
        {
            if (!_widthDragging) return;
            _widthDragging = false;
            try { if (WidthTrack.IsMouseCaptured) WidthTrack.ReleaseMouseCapture(); } catch { }

            SettingsStore.Save();
            if (_mode == ToolMode.Pen || _mode == ToolMode.Highlighter)
                ApplyMode(_mode);
        }

        /// <summary>工具栏“更多”：笔迹风格（中文 / 中英 / 英文）。</summary>
        private void More_Click(object sender, RoutedEventArgs e)
        {
            if (MorePanel.Visibility == Visibility.Visible)
            {
                MorePanel.Visibility = Visibility.Collapsed;
                return;
            }

            CloseWidthPopup();
            RefreshStyleButtons();
            MorePanel.Visibility = Visibility.Visible;
        }

        private void Style_Click(object sender, RoutedEventArgs e)
        {
            var element = sender as FrameworkElement;
            if (element == null) return;
            string key = element.Tag as string;
            if (string.IsNullOrEmpty(key)) return;

            _settings.InkStyle = key;
            _style = InkStrokeStyle.ParseStyle(key);
            SettingsStore.Save();
            RefreshStyleButtons();

            // 已经落笔的笔迹也按新风格重绘，切回去能立刻看出差别。
            RefreshInkLayer();
        }

        private void RefreshStyleButtons()
        {
            if (BtnStyleChinese == null) return;
            BtnStyleChinese.IsChecked = _style == InkStyle.Chinese;
            BtnStyleMixed.IsChecked = _style == InkStyle.Mixed;
            if (BtnMore != null)
                BtnMore.Content = _style == InkStyle.Mixed ? "中/英" : "中";
            UpdateEngineText();
        }

        /// <summary>
        /// 面板底部那行显示“当前风格正在用的引擎”：两种风格都走 perfect-freehand 矢量轮廓，
        /// “中/英”在此基础上加三档速度宽度和直角补角。
        /// </summary>
        private void UpdateEngineText()
        {
            if (EngineText == null) return;
            EngineText.Text = _style == InkStyle.Mixed
                ? "引擎：perfect-freehand 矢量轮廓（三档速度宽度）"
                : "引擎：perfect-freehand 矢量轮廓";
        }

        private bool _widthDragging;
        private WidthPanelWindow _widthWindow;
        private bool _skipSurfaceDown;
        private DispatcherTimer _skipSurfaceTimer;

        /// <summary>
        /// 点击批注区域收起粗细弹层时，不要把这一下同时当成落笔（否则会多一个墨点）。
        /// </summary>
        private void SuppressSurfaceDown()
        {
            _skipSurfaceDown = true;
            if (_skipSurfaceTimer != null) _skipSurfaceTimer.Stop();
            _skipSurfaceTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(300) };
            _skipSurfaceTimer.Tick += (s, e) =>
            {
                _skipSurfaceTimer.Stop();
                _skipSurfaceDown = false;
            };
            _skipSurfaceTimer.Start();
        }

        private void OpenWidthPopup()
        {
            if (MorePanel != null) MorePanel.Visibility = Visibility.Collapsed;
            _widthDragging = false;
            // 面板跟随当前工具：画笔显示画笔大小，荧光笔显示荧光笔大小。
            SyncWidthControls();

            if (_widthWindow == null) _widthWindow = new WidthPanelWindow();

            // 关键：把面板窗口挂到宿主窗口（StageWindow）下面做 owned window。
            // 覆盖层本身是置顶窗口，只靠 SetTopmost 不能保证面板在它上面；
            // owned window 永远压在宿主之上，点击才不会穿透回覆盖层把面板关掉。
            try
            {
                Window host = Window.GetWindow(RootLayer);
                if (host != null && !ReferenceEquals(host, _widthWindow))
                    _widthWindow.Owner = host;
            }
            catch { }

            // 面板从根节点临时搬到独立置顶窗口：点击不再经过覆盖层。
            var parent = WidthPanel.Parent as Panel;
            if (parent != null) parent.Children.Remove(WidthPanel);
            _widthWindow.Content = WidthPanel;
            WidthPanel.Visibility = Visibility.Visible;

            // 面板自带 20px 模糊 + 4px 偏移的投影，窗口如果只按内容尺寸开，
            // 投影和最后一行数值都会被窗口边界裁掉，表现就是“面板显示不全”。
            // 先给四周留出投影余量再测量（DesiredSize 已含 Margin），
            // 窗口再按内容自动定尺寸，标题 / ± / 滑杆 / 数值四行永远完整。
            const double shadowMargin = 16;
            WidthPanel.Margin = new Thickness(shadowMargin);
            WidthPanel.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            Size size = WidthPanel.DesiredSize;
            double w = Math.Max(120, size.Width);
            double h = Math.Max(60, size.Height);

            double x = 0;
            double y = 0;
            try
            {
                // 锚点在工具条 Viewbox 里会被缩放，PointToScreen 拿到的是物理像素，
                // 换算回 DIP 后再放到面板正上方。
                Point screen = WidthPresetAnchor.PointToScreen(
                    new Point(WidthPresetAnchor.ActualWidth / 2, 0));
                DpiScale dpi = VisualTreeHelper.GetDpi(this);
                double sx = dpi.DpiScaleX <= 0 ? 1 : dpi.DpiScaleX;
                double sy = dpi.DpiScaleY <= 0 ? 1 : dpi.DpiScaleY;

                x = screen.X / sx - w / 2;
                y = screen.Y / sy - h - 8;

                Rect work = SystemParameters.WorkArea;
                x = Math.Max(work.Left, Math.Min(work.Right - w, x));
                y = Math.Max(work.Top, Math.Min(work.Bottom - h, y));
            }
            catch { }

            // 尺寸交给内容自己决定，避免任何 DPI/边框误差把内容裁掉。
            _widthWindow.SizeToContent = SizeToContent.WidthAndHeight;
            _widthWindow.Width = double.NaN;
            _widthWindow.Height = double.NaN;
            _widthWindow.Left = x;
            _widthWindow.Top = y;
            if (!_widthWindow.IsVisible) _widthWindow.Show();
            ForceWidthWindowTopmost();
        }

        /// <summary>覆盖层是置顶窗口，面板窗口也必须置顶，否则会被压在下面吃不到鼠标。</summary>
        private void ForceWidthWindowTopmost()
        {
            if (_widthWindow == null) return;
            try
            {
                IntPtr hwnd = new WindowInteropHelper(_widthWindow).Handle;
                if (hwnd == IntPtr.Zero) return;
                int ex = Win32.GetWindowLong(hwnd, Win32.GWL_EXSTYLE);
                Win32.SetWindowLong(hwnd, Win32.GWL_EXSTYLE, ex | Win32.WS_EX_TOPMOST);
                Win32.SetTopmost(hwnd);
            }
            catch { }
        }

        private void CloseWidthPopup()
        {
            if (!WidthOpen) return;
            if (_widthDragging) EndWidthDrag();

            _widthWindow.Hide();
            _widthWindow.Content = null;
            WidthPanel.Margin = new Thickness(0);
            WidthPanel.Visibility = Visibility.Collapsed;
            RootLayer.Children.Add(WidthPanel);
        }

        private bool WidthOpen
        {
            get { return _widthWindow != null && _widthWindow.IsVisible; }
        }

        /// <summary>点击坐标（DIP）是否落在独立的粗细面板窗口上。</summary>
        private bool IsOverWidthWindow(Point clientPoint)
        {
            if (_widthWindow == null || !_widthWindow.IsVisible) return false;
            try
            {
                Point screen = PointToScreen(clientPoint);
                DpiScale dpi = VisualTreeHelper.GetDpi(this);
                double sx = dpi.DpiScaleX <= 0 ? 1 : dpi.DpiScaleX;
                double sy = dpi.DpiScaleY <= 0 ? 1 : dpi.DpiScaleY;

                var rect = new Rect(_widthWindow.Left, _widthWindow.Top,
                    _widthWindow.ActualWidth, _widthWindow.ActualHeight);
                return rect.Contains(new Point(screen.X / sx, screen.Y / sy));
            }
            catch { return false; }
        }

        private void Window_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            bool widthOpen = WidthOpen;
            bool moreOpen = MorePanel.Visibility == Visibility.Visible;
            if (!widthOpen && !moreOpen) return;

            var node = e.OriginalSource as DependencyObject;

            if (widthOpen && IsInsideWidthPanel(e.OriginalSource)) return;
            // 兜底：面板窗口万一被压在覆盖层下面，点击会穿透到这里；
            // 只要坐标落在面板窗口上，就不要把它关掉。
            if (widthOpen && IsOverWidthWindow(e.GetPosition(this))) return;
            if (moreOpen && IsWithin(node, MorePanel)) return;

            // 工具栏上的圆点/粗细预设/更多按钮自己负责开关，别在这里先关再被它打开。
            if (IsWithin(node, WidthPresetAnchor) || IsWithin(node, BtnMore)) return;

            // 点批注区域只是收面板，不要再顺手落一个墨点；
            // 点工具条/翻页按钮时不吞事件，这次点击照常交给按钮，避免点两下。
            if (SlideRoot.IsMouseOver) SuppressSurfaceDown();
            ClosePanels();
        }

        private void Window_PreviewTouchDown(object sender, TouchEventArgs e)
        {
            bool widthOpen = WidthOpen;
            bool moreOpen = MorePanel.Visibility == Visibility.Visible;
            if (!widthOpen && !moreOpen) return;

            var node = e.OriginalSource as DependencyObject;
            if (widthOpen && IsInsideWidthPanel(e.OriginalSource)) return;
            if (widthOpen && IsOverWidthWindow(e.GetTouchPoint(this).Position)) return;
            if (moreOpen && IsWithin(node, MorePanel)) return;
            if (IsWithin(node, WidthPresetAnchor) || IsWithin(node, BtnMore)) return;

            if (SlideRoot.IsMouseOver) SuppressSurfaceDown();
            ClosePanels();
        }

        private void ClosePanels()
        {
            CloseWidthPopup();
            if (MorePanel != null) MorePanel.Visibility = Visibility.Collapsed;
        }

        /// <summary>覆盖层关闭或切到总览时收起弹层，避免弹层窗口单独留在屏幕上。</summary>
        public void ClosePopups()
        {
            ClosePanels();
        }

        /// <summary>判断事件是否来自粗细面板内部。</summary>
        private bool IsInsideWidthPanel(object source)
        {
            var node = source as DependencyObject;
            if (node != null && IsWithin(node, WidthPanel)) return true;
            // 视觉树取父节点在模板元素上偶尔会失败，鼠标位置是最稳的兜底。
            return WidthPanel.IsMouseOver;
        }

        /// <summary>沿视觉树/逻辑树向上找，判断 source 是否位于 ancestor 之内。</summary>
        private static bool IsWithin(DependencyObject source, DependencyObject ancestor)
        {
            var node = source;
            while (node != null)
            {
                if (ReferenceEquals(node, ancestor)) return true;

                DependencyObject parent = null;
                try { parent = VisualTreeHelper.GetParent(node); } catch { }
                if (parent == null) parent = LogicalTreeHelper.GetParent(node);
                node = parent;
            }
            return false;
        }

        // 长按防误触 ---------------------------------------------------------
        /// <summary>
        /// 长按被系统解释成右键时，拦下 RightTap / HoldEnter，
        /// 避免正在写的笔画被判定为右键而中断。
        /// </summary>
        private void RootLayer_StylusSystemGesture(object sender, StylusSystemGestureEventArgs e)
        {
            // 鼠标模式保留系统手势；画笔/荧光笔/橡皮下不需要右键。
            if (_handMode) return;
            if (e.SystemGesture == SystemGesture.RightTap
                || e.SystemGesture == SystemGesture.HoldEnter
                || e.SystemGesture == SystemGesture.HoldLeave)
            {
                e.Handled = true;
            }
        }

        private void RootLayer_PreviewRightButton(object sender, MouseButtonEventArgs e)
        {
            // 右键在批注界面没有功能，吞掉可以防止弹出菜单、也避免打断笔画。
            if (!_handMode) e.Handled = true;
        }

        private void RootLayer_ContextMenuOpening(object sender, ContextMenuEventArgs e)
        {
            if (!_handMode) e.Handled = true;
        }

        // 画笔 / 荧光笔各自的细、中、粗预设：荧光笔整体更宽，细笔也要能盖住一行字。
        private static readonly int[] PenPresetWidths = { 4, 9, 16 };
        private static readonly int[] HighlighterPresetWidths = { 10, 18, 30 };

        private bool HighlighterMode
        {
            get { return _mode == ToolMode.Highlighter; }
        }

        private double CurrentToolWidth
        {
            get { return HighlighterMode ? _settings.HighlighterWidth : _settings.InkWidth; }
        }

        private void SetCurrentToolWidth(double width)
        {
            if (HighlighterMode)
                _settings.HighlighterWidth = Math.Max(6, Math.Min(60, width));
            else
                _settings.InkWidth = Math.Max(1, Math.Min(40, width));
        }

        /// <summary>
        /// 粗细面板跟着当前工具走：滑杆范围、标题、预设值、圆点大小都切到画笔或荧光笔。
        /// </summary>
        private void SyncWidthControls()
        {
            if (WidthSlider == null || _settings == null) return;

            double min = HighlighterMode ? 6 : 1;
            double max = HighlighterMode ? 60 : 40;
            _updatingWidth = true;
            WidthSlider.Minimum = min;
            WidthSlider.Maximum = max;
            WidthSlider.Value = Math.Max(min, Math.Min(max, Math.Round(CurrentToolWidth)));
            _updatingWidth = false;

            if (WidthTitle != null) WidthTitle.Text = HighlighterMode ? "荧光笔大小" : "画笔大小";
            UpdatePresetButtons();
            UpdateWidthText();
        }

        private void UpdatePresetButtons()
        {
            int[] presets = HighlighterMode ? HighlighterPresetWidths : PenPresetWidths;
            Button[] buttons = { BtnWidthThin, BtnWidthMid, BtnWidthThick };
            string tool = HighlighterMode ? "荧光笔" : "画笔";
            for (int i = 0; i < buttons.Length; i++)
            {
                if (buttons[i] == null) continue;
                buttons[i].Tag = presets[i].ToString();
                buttons[i].ToolTip = presets[i] + "px（双击自定义" + tool + "大小）";
            }
        }

        private void UpdateWidthText()
        {
            if (WidthText == null || _settings == null) return;
            int width = (int)Math.Round(CurrentToolWidth);
            WidthText.Text = width + " px";

            // 工具栏圆点也跟着变粗，一眼能看出当前笔宽。
            double min = HighlighterMode ? 6 : 1;
            double max = HighlighterMode ? 60 : 40;
            if (WidthDot != null)
            {
                double dot = 5 + (width - min) * (11.0 / Math.Max(1, max - min));
                WidthDot.Width = Math.Max(5, Math.Min(16, dot));
                WidthDot.Height = WidthDot.Width;
            }
            if (BtnWidthCustom != null)
                BtnWidthCustom.ToolTip = "自定义" + (HighlighterMode ? "荧光笔" : "画笔")
                    + "大小：" + width + "px（点击调整）";
        }

        private void Undo_Click(object sender, RoutedEventArgs e)
        {
            if (_undo.Count == 0) return;
            _restoring = true;
            try
            {
                _redo.Push(Ink.Strokes.Clone());
                Ink.Strokes = _undo.Pop();
                AttachStrokeEvents(Ink.Strokes);
                RefreshInkLayer();
                _last = Ink.Strokes.Clone();
            }
            finally { _restoring = false; }
            SaveCurrentPage();
        }

        private void Redo_Click(object sender, RoutedEventArgs e)
        {
            if (_redo.Count == 0) return;
            _restoring = true;
            try
            {
                _undo.Push(Ink.Strokes.Clone());
                Ink.Strokes = _redo.Pop();
                AttachStrokeEvents(Ink.Strokes);
                RefreshInkLayer();
                _last = Ink.Strokes.Clone();
            }
            finally { _restoring = false; }
            SaveCurrentPage();
        }

        private void Clear_Click(object sender, RoutedEventArgs e)
        {
            if (Ink.Strokes.Count == 0) return;
            _undo.Push(Ink.Strokes.Clone());
            _redo.Clear();
            _restoring = true;
            try { Ink.Strokes.Clear(); }
            finally { _restoring = false; }
            RefreshInkLayer();
            _last = Ink.Strokes.Clone();
            SaveCurrentPage();
        }

        private void Prev_Click(object sender, RoutedEventArgs e)
        {
            _session.Previous();
            ScheduleReload();
        }

        private void Next_Click(object sender, RoutedEventArgs e)
        {
            _session.Next();
            ScheduleReload();
        }

        private void ScheduleReload()
        {
            // PowerPoint 的 CurrentShowPosition 有时比 Next()/Previous() 晚一点更新，
            // 只查一次会漏掉第一下点击。这里用 UI 线程上的 DispatcherTimer 重试；
            // PowerPoint COM 是 STA，不能丢到后台线程去调。
            if (_reloadTimer == null)
            {
                _reloadTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(90) };
                _reloadTimer.Tick += (s, e) =>
                {
                    int current = _session.CurrentIndex;
                    if (current > 0 && current != _index)
                    {
                        _reloadTimer.Stop();
                        if (_loading) _pendingSlideIndex = current;
                        else LoadPage(current);
                        return;
                    }

                    if (++_reloadAttempts >= 12) _reloadTimer.Stop();
                };
            }

            _reloadAttempts = 0;
            _reloadTimer.Stop();
            _reloadTimer.Start();
        }

        private void UpdatePageText()
        {
            PageText.Text = _index + " / " + _session.SlideCount;
            if (PageTextRight != null) PageTextRight.Text = PageText.Text;
        }

        public void HandleSlideChanged(int oneBasedIndex)
        {
            if (oneBasedIndex <= 0) return;
            if (_loading)
            {
                // 不要丢掉加载期间到达的翻页事件，加载结束后再补加载最后一次目标。
                _pendingSlideIndex = oneBasedIndex;
                return;
            }
            if (oneBasedIndex != _index) LoadPage(oneBasedIndex);
        }

        private void Save_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new SaveFileDialog
            {
                Filter = "PNG 图片|*.png",
                FileName = "批注-" + SafeName(_session.DeckTitle) + "-" + _index + ".png"
            };
            if (dialog.ShowDialog() != true) return;

            BitmapSource background = null;
            if (!_whiteboard)
            {
                try
                {
                    string path = Path.Combine(AppPaths.Temp, "export-" + Guid.NewGuid().ToString("N") + ".png");
                    _session.ExportSlide(_index, path, 1600, 900);
                    background = InkStore.LoadBitmap(path);
                    try { File.Delete(path); } catch { }
                }
                catch (Exception ex)
                {
                    Log.Error("导出批注底图失败", ex);
                }
            }

            var image = InkStore.Render(background, Ink.Strokes, 1600, 900, Colors.White);
            InkStore.SavePng(image, dialog.FileName);
        }

        private void Close_Click(object sender, RoutedEventArgs e)
        {
            var handler = CloseRequested;
            if (handler != null) handler(this, EventArgs.Empty);
        }


        public void SaveState()
        {
            SaveCurrentPage();
        }

        public void SyncToCurrentSlide()
        {
            try
            {
                int current = _session.CurrentIndex;
                if (current > 0 && current != _index) LoadPage(current);
            }
            catch (Exception ex)
            {
                Log.Error("同步批注页失败", ex);
            }
        }

        private void OnClosed(object sender, EventArgs e)
        {
            StopFrameSampling();
            StopStraightenWatch();
            if (_reloadTimer != null) _reloadTimer.Stop();
            _pendingSlideIndex = 0;
            if (_widthWindow != null && _widthWindow.IsVisible) CloseWidthPopup();
            if (MorePanel != null) MorePanel.Visibility = Visibility.Collapsed;
            SaveCurrentPage();
            try { _session.SetPointer(PointerMode.None); } catch { }
        }

        public void HandleKey(KeyEventArgs e)
        {
            if (e.Key == Key.Escape && (WidthOpen
                || MorePanel.Visibility == Visibility.Visible))
            {
                ClosePanels();
                e.Handled = true;
                return;
            }

            if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                if (e.Key == Key.Z) { Undo_Click(this, e); e.Handled = true; }
                else if (e.Key == Key.Y) { Redo_Click(this, e); e.Handled = true; }
                return;
            }

            if (e.Key == Key.PageDown || e.Key == Key.Right || e.Key == Key.Space || e.Key == Key.Enter) { Next_Click(this, e); e.Handled = true; }
            else if (e.Key == Key.PageUp || e.Key == Key.Left || e.Key == Key.Back) { Prev_Click(this, e); e.Handled = true; }
        }

        /// <summary>
        /// 键盘钩子转发入口：覆盖层不再持有焦点，快捷键由 StageWindow 的低层钩子送来。
        /// </summary>
        public void HandleVkKey(int vk, bool ctrl)
        {
            if (vk == 0x1B && (WidthOpen
                || MorePanel.Visibility == Visibility.Visible))
            {
                ClosePanels();
                return;
            }

            if (ctrl)
            {
                if (vk == 0x5A) Undo_Click(this, null);
                else if (vk == 0x59) Redo_Click(this, null);
                return;
            }

            if (vk == 0x22 || vk == 0x27 || vk == 0x20 || vk == 0x0D) Next_Click(this, null);
            else if (vk == 0x21 || vk == 0x25 || vk == 0x08) Prev_Click(this, null);
        }

        private static string SafeName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "演示";
            foreach (char c in Path.GetInvalidFileNameChars())
                name = name.Replace(c, '-');
            return name;
        }
    }

    /// <summary>
    /// 粗细面板用的置顶小窗口：独立 HWND + WS_EX_NOACTIVATE，
    /// 既不会被覆盖层压住，也不会把 PowerPoint 的焦点抢走。
    /// </summary>
    internal sealed class WidthPanelWindow : Window
    {
        public WidthPanelWindow()
        {
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            ShowInTaskbar = false;
            ShowActivated = false;
            Topmost = true;
            WindowStartupLocation = WindowStartupLocation.Manual;
        }

        protected override void OnSourceInitialized(EventArgs e)
        {
            base.OnSourceInitialized(e);
            try
            {
                IntPtr handle = new WindowInteropHelper(this).Handle;
                int ex = Win32.GetWindowLong(handle, Win32.GWL_EXSTYLE);
                Win32.SetWindowLong(handle, Win32.GWL_EXSTYLE,
                    ex | Win32.WS_EX_TOOLWINDOW | Win32.WS_EX_NOACTIVATE | Win32.WS_EX_TOPMOST);
                Win32.SetTopmost(handle);
            }
            catch { }
        }
    }
}
