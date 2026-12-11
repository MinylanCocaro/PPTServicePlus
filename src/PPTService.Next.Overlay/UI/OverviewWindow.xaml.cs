using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay.UI
{
    public partial class OverviewWindow : OverlayWindowBase
    {
        private readonly PowerPointSession _session;
        private readonly ThumbnailService _thumbnails;
        private CancellationTokenSource _cancel;
        private readonly ObservableCollection<ThumbItem> _items = new ObservableCollection<ThumbItem>();
        private bool _loadStarted;

        public event EventHandler CloseRequested;

        public OverviewWindow(PowerPointSession session)
        {
            InitializeComponent();
            _session = session;
            _thumbnails = new ThumbnailService(session);

            // 永远不激活：窗口只作为 Stage 的内容宿主，绝不抢放映窗口的焦点。

            Items.ItemsSource = _items;
            CountText.Text = session.SlideCount + " 页";
            for (int i = 1; i <= session.SlideCount; i++)
                _items.Add(new ThumbItem { Index = i, IndexLabel = i.ToString("00"), Title = "第 " + i + " 页" });

            KeyDown += (s, e) =>
            {
                if (e.Key == Key.Escape) Close();
            };
            Closed += (s, e) => Reset();

            Loaded += (s, e) => StartLoading();
        }

        public void StartLoading()
        {
            if (_loadStarted) return;
            _loadStarted = true;
            if (_cancel == null) _cancel = new CancellationTokenSource();
            var ignored = LoadThumbnailsAsync(_cancel.Token);
        }

        /// <summary>
        /// 关闭覆盖层/结束放映时取消尚未完成的缩略图导出，避免继续占用
        /// PowerPoint 的 COM/UI 线程；下次打开时从缓存继续加载。
        /// </summary>
        public void Reset()
        {
            CancellationTokenSource cancel = _cancel;
            _cancel = null;
            _loadStarted = false;
            if (cancel != null)
            {
                try { cancel.Cancel(); } catch { }
            }
        }

        private async Task LoadThumbnailsAsync(CancellationToken token)
        {
            foreach (var item in _items)
            {
                if (token.IsCancellationRequested) return;
                try
                {
                    var image = await _thumbnails.GetAsync(item.Index, token);
                    if (token.IsCancellationRequested) return;
                    if (image != null) item.Image = image;
                }
                catch (OperationCanceledException) { return; }
                catch (Exception ex) { Log.Error("加载总览缩略图失败", ex); }
            }
        }

        private bool _panCandidate;
        private bool _panning;
        private Point _panStart;
        private double _panOffset;

        private void Item_Click(object sender, MouseButtonEventArgs e)
        {
            if (_panning) return;
            var element = sender as FrameworkElement;
            var item = element == null ? null : element.DataContext as ThumbItem;
            if (item == null) return;
            _session.Goto(item.Index);
            var handler = CloseRequested;
            if (handler != null) handler(this, EventArgs.Empty);
        }

        // 左键按住拖动：滚动缩略图列表；原地单击仍然跳转对应页。
        private void Scroller_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _panCandidate = true;
            _panning = false;
            _panStart = e.GetPosition(Scroller);
            _panOffset = Scroller.VerticalOffset;
        }

        private void Scroller_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            if (!_panCandidate || e.LeftButton != MouseButtonState.Pressed) return;

            Point p = e.GetPosition(Scroller);
            double delta = p.Y - _panStart.Y;
            if (!_panning)
            {
                if (Math.Abs(delta) < 8) return;
                _panning = true;
                Scroller.CaptureMouse();
                Scroller.Cursor = Cursors.ScrollAll;
            }

            Scroller.ScrollToVerticalOffset(_panOffset - delta);
            e.Handled = true;
        }

        private void Scroller_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            bool wasPanning = _panning;
            EndPan();
            if (wasPanning) e.Handled = true;
        }

        private void Scroller_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            Scroller.ScrollToVerticalOffset(Scroller.VerticalOffset - e.Delta);
            e.Handled = true;
        }

        private void Scroller_LostMouseCapture(object sender, MouseEventArgs e)
        {
            EndPan();
        }

        private void EndPan()
        {
            _panCandidate = false;
            _panning = false;
            Scroller.Cursor = Cursors.Arrow;
            if (Scroller.IsMouseCaptured) Scroller.ReleaseMouseCapture();
        }

        private void Prev_Click(object sender, RoutedEventArgs e)
        {
            Navigate(false);
        }

        private void Next_Click(object sender, RoutedEventArgs e)
        {
            Navigate(true);
        }

        private void Navigate(bool next)
        {
            try
            {
                if (next) _session.Next();
                else _session.Previous();
            }
            catch { }

            var handler = CloseRequested;
            if (handler != null) handler(this, EventArgs.Empty);
        }

        private void Close_Click(object sender, RoutedEventArgs e)
        {
            var handler = CloseRequested;
            if (handler != null) handler(this, EventArgs.Empty);
        }
    }

    public sealed class ThumbItem : INotifyPropertyChanged
    {
        private BitmapSource _image;

        public int Index { get; set; }
        public string IndexLabel { get; set; }
        public string Title { get; set; }

        public BitmapSource Image
        {
            get { return _image; }
            set
            {
                _image = value;
                var handler = PropertyChanged;
                if (handler != null) handler(this, new PropertyChangedEventArgs("Image"));
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;
    }
}
