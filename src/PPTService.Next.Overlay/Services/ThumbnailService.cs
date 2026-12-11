using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Media.Imaging;

namespace PPTService.Next.Overlay.Services
{
    internal sealed class ThumbnailService
    {
        private readonly PowerPointSession _session;
        private readonly SemaphoreSlim _gate = new SemaphoreSlim(1, 1);
        private readonly string _dir;

        public ThumbnailService(PowerPointSession session)
        {
            _session = session;
            // 缩略图用独立的缓存戳：页数/修改时间变化时失效，不影响稳定的批注键。
            _dir = AppPaths.ThumbnailDir(session.DeckKey, session.DeckStamp);
        }

        /// <summary>
        /// 读取/导出缩略图。必须从 UI（STA）线程调用：PowerPoint 的 COM 接口只能在
        /// 创建它的 STA 线程上使用，放到线程池会随机报“没有放映中的演示文稿”。
        /// 文件读取与图片解码仍在线程池完成，避免阻塞界面。
        /// </summary>
        public async Task<BitmapSource> GetAsync(int oneBasedIndex, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            string file = Path.Combine(_dir, "thumb-" + oneBasedIndex + ".png");

            BitmapSource cached = await Task.Run(() => TryLoad(file), token);
            if (cached != null) return cached;

            await _gate.WaitAsync(token);
            try
            {
                token.ThrowIfCancellationRequested();
                cached = await Task.Run(() => TryLoad(file), token);
                if (cached != null) return cached;

                try
                {
                    _session.ExportSlide(oneBasedIndex, file, 480, 270);
                }
                catch (Exception ex)
                {
                    Log.Error("导出缩略图失败: " + oneBasedIndex, ex);
                    return null;
                }

                return await Task.Run(() => TryLoad(file), token);
            }
            finally
            {
                _gate.Release();
            }
        }

        private static BitmapSource TryLoad(string file)
        {
            try
            {
                if (!File.Exists(file)) return null;
                var info = new FileInfo(file);
                if (info.Length < 64) return null;

                var bitmap = new BitmapImage();
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.UriSource = new Uri(file, UriKind.Absolute);
                bitmap.EndInit();
                bitmap.Freeze();
                return bitmap;
            }
            catch
            {
                return null;
            }
        }
    }
}
