using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Media;
using PPTService.Next.Overlay.Native;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PPTService.Next.Overlay.Services
{
    public enum PointerMode
    {
        None,
        Pen,
        Eraser
    }

    public sealed class PowerPointSession : IDisposable
    {
        public PowerPoint.Application App { get; private set; }
        public PowerPoint.SlideShowWindow ShowWindow { get; private set; }
        public PowerPoint.Presentation Presentation { get; private set; }
        public IntPtr ShowHwnd { get; private set; }
        public RECT Bounds { get; private set; }
        public string DeckKey { get; private set; }
        public string DeckStamp { get; private set; }
        public bool IsShowActive { get; private set; }

        public bool IsAlive
        {
            get
            {
                if (App == null) return false;
                try
                {
                    int count = App.Presentations.Count;
                    return count >= 0;
                }
                catch (COMException ex)
                {
                    // PowerPoint 忙时可能短暂拒绝调用，不要把这种情况当成已退出。
                    uint code = unchecked((uint)ex.HResult);
                    if (code == 0x80010001 || code == 0x8001010A) return true;
                    return false;
                }
                catch
                {
                    return false;
                }
            }
        }

        public int SlideCount
        {
            get
            {
                try { return Presentation == null ? 0 : Presentation.Slides.Count; }
                catch { return 0; }
            }
        }

        public int CurrentIndex
        {
            get
            {
                try
                {
                    if (ShowWindow == null) return 0;
                    return ShowWindow.View.CurrentShowPosition;
                }
                catch { return 0; }
            }
        }

        public string DeckTitle
        {
            get
            {
                try { return Presentation == null ? "" : Presentation.Name; }
                catch { return ""; }
            }
        }

        public string DeckFullName
        {
            get
            {
                try { return Presentation == null ? "" : Presentation.FullName; }
                catch { return ""; }
            }
        }

        public bool HasShowWindow()
        {
            try { return App != null && App.SlideShowWindows.Count > 0; }
            catch { return false; }
        }

        /// <summary>
        /// 放映视图是否已经结束。部分环境（例如在最后一页触发退出）不会给
        /// 自动化客户端发 SlideShowEnd，必须主动查视图状态兜底，否则会残留
        /// 工具条/总览盖在编辑界面上。查询失败时返回 false，避免误判。
        /// </summary>
        public bool IsShowDone()
        {
            try
            {
                if (ShowWindow == null) return false;
                return ShowWindow.View.State == PowerPoint.PpSlideShowState.ppSlideShowDone;
            }
            catch (COMException)
            {
                try { return App == null || App.SlideShowWindows.Count == 0; }
                catch { return false; }
            }
            catch { return false; }
        }

        public static PowerPointSession TryAttach(out string error)
        {
            error = null;
            string[] progIds = { "PowerPoint.Application", "KWPP.Application", "wpp.Application" };

            // 优先选择正在放映的应用：用户可能在 PowerPoint / WPS 之间切换，
            // 已连接的应用没在放映时，必须能附着到另一个正在放映的应用上。
            object fallback = null;

            foreach (var progId in progIds)
            {
                object active = null;
                try { active = Marshal.GetActiveObject(progId); }
                catch (COMException) { }
                catch (Exception) { }

                if (active == null) continue;

                try
                {
                    var app = (PowerPoint.Application)active;
                    // 触发一次调用，确认 COM 接口可用。
                    int count = app.Presentations.Count;
                    if (count < 0) throw new InvalidOperationException("PowerPoint COM 未就绪");

                    bool showing;
                    try { showing = app.SlideShowWindows.Count > 0; }
                    catch { showing = false; }

                    if (showing)
                    {
                        if (fallback != null)
                        {
                            try { Marshal.ReleaseComObject(fallback); } catch { }
                        }
                        return new PowerPointSession { App = app };
                    }

                    if (fallback == null) fallback = active;
                    else { try { Marshal.ReleaseComObject(active); } catch { } }
                }
                catch
                {
                    try { Marshal.ReleaseComObject(active); } catch { }
                }
            }

            if (fallback != null)
                return new PowerPointSession { App = (PowerPoint.Application)fallback };

            error = "没有找到正在运行的 PowerPoint / WPS";
            return null;
        }

        public bool BeginShow(PowerPoint.SlideShowWindow window)
        {
            try
            {
                if (window == null) return false;
                var presentation = window.Presentation;
                if (presentation == null) return false;

                ShowWindow = window;
                Presentation = presentation;
                ShowHwnd = (IntPtr)window.HWND;
                IsShowActive = true;
                DeckKey = BuildDeckKey(presentation);
                DeckStamp = BuildDeckStamp(presentation);
                MigrateLegacyDeck(presentation);
                RefreshBounds();
                return true;
            }
            catch (Exception ex)
            {
                Log.Error("绑定放映窗口失败", ex);
                EndShow();
                return false;
            }
        }

        public void EndShow()
        {
            IsShowActive = false;
            ShowWindow = null;
            Presentation = null;
            ShowHwnd = IntPtr.Zero;
        }

        public void RefreshBounds()
        {
            RECT rect;
            if (Win32.TryGetWindowRect(ShowHwnd, out rect) && rect.Width > 0 && rect.Height > 0)
                Bounds = rect;
        }

        public PowerPoint.PpSlideShowType GetShowType()
        {
            try { return Presentation.SlideShowSettings.ShowType; }
            catch { return PowerPoint.PpSlideShowType.ppShowTypeSpeaker; }
        }

        public bool IsRunning
        {
            get
            {
                try
                {
                    return ShowWindow != null &&
                           ShowWindow.View.State == PowerPoint.PpSlideShowState.ppSlideShowRunning;
                }
                catch { return false; }
            }
        }

        public void SetPointer(PointerMode mode, Color? color = null)
        {
            if (ShowWindow == null) return;
            try
            {
                var view = ShowWindow.View;
                switch (mode)
                {
                    case PointerMode.Pen:
                        view.PointerType = PowerPoint.PpSlideShowPointerType.ppSlideShowPointerPen;
                        break;
                    case PointerMode.Eraser:
                        view.PointerType = PowerPoint.PpSlideShowPointerType.ppSlideShowPointerEraser;
                        break;
                    default:
                        view.PointerType = PowerPoint.PpSlideShowPointerType.ppSlideShowPointerNone;
                        break;
                }

                if (color.HasValue)
                {
                    var c = color.Value;
                    view.PointerColor.RGB = c.R | (c.G << 8) | (c.B << 16);
                }
            }
            catch (Exception ex)
            {
                Log.Error("设置指针模式失败", ex);
            }
        }

        public void Next()
        {
            try
            {
                if (ShowWindow == null) return;
                var view = ShowWindow.View;

                int current = 0;
                try { current = view.CurrentShowPosition; } catch { }
                int slideCount = SlideCount;

                // 最后一页：还有没播完的点击动画时，Next 只推进动画；
                // 没有剩余动画时再调用 Next 会让 PowerPoint 退出放映、回到编辑界面，
                // 这里直接拦掉（标注/总览里的滚轮、滑动很容易误触到这一步）。
                if (slideCount > 0 && current >= slideCount)
                {
                    int clickCount = 0;
                    int clickIndex = 0;
                    try { clickCount = view.GetClickCount(); } catch { }
                    try { clickIndex = view.GetClickIndex(); } catch { }
                    if (clickCount <= 0 || clickIndex >= clickCount) return;
                }

                view.Next();
            }
            catch (Exception ex) { Log.Error("下一页失败", ex); }
        }

        public void Previous()
        {
            try
            {
                if (ShowWindow == null) return;
                var view = ShowWindow.View;

                int current = 0;
                try { current = view.CurrentShowPosition; } catch { }

                // 第一页且没有可回退的动画步骤时不再调用 Previous，
                // 避免个别版本在这里做出意外行为。
                if (current <= 1)
                {
                    int clickIndex = 0;
                    try { clickIndex = view.GetClickIndex(); } catch { }
                    if (clickIndex <= 0) return;
                }

                view.Previous();
            }
            catch (Exception ex) { Log.Error("上一页失败", ex); }
        }

        public void Goto(int oneBasedIndex)
        {
            try
            {
                if (ShowWindow == null) return;
                if (oneBasedIndex < 1) oneBasedIndex = 1;
                if (oneBasedIndex > SlideCount) oneBasedIndex = SlideCount;
                ShowWindow.View.GotoSlide(oneBasedIndex);
            }
            catch (Exception ex) { Log.Error("跳转页面失败", ex); }
        }

        public void ExitShow()
        {
            try { if (ShowWindow != null) ShowWindow.View.Exit(); }
            catch (Exception ex) { Log.Error("退出放映失败", ex); }
        }

        public void ExportSlide(int oneBasedIndex, string path, int width, int height)
        {
            if (Presentation == null) throw new InvalidOperationException("当前没有放映中的演示文稿");
            Presentation.Slides[oneBasedIndex].Export(path, "PNG", width, height);
        }

        /// <summary>
        /// 演示文稿的稳定标识：只由文件路径（未保存时用演示文稿名）决定。
        /// 保存/编辑幻灯片不会改变这个键，批注、白板、缩略图不会因为重新保存而丢失。
        /// </summary>
        private static string BuildDeckKey(PowerPoint.Presentation presentation)
        {
            string path = "";
            string name = "";
            try
            {
                path = presentation.FullName ?? "";
                name = presentation.Name ?? "";
            }
            catch { }

            bool rooted = false;
            try { rooted = !string.IsNullOrWhiteSpace(path) && Path.IsPathRooted(path); }
            catch { }

            string raw;
            if (rooted)
            {
                try { raw = "file:" + Path.GetFullPath(path).ToLowerInvariant(); }
                catch { raw = "file:" + path.ToLowerInvariant(); }
            }
            else
            {
                // 未保存的演示文稿 FullName 可能只是文稿名，不能按当前目录解析。
                raw = "untitled:" + (string.IsNullOrWhiteSpace(name) ? path : name).ToLowerInvariant();
            }

            return Hash(raw);
        }

        /// <summary>
        /// 缩略图缓存戳：页数或文件修改时间变化时失效。与稳定的 DeckKey 分开存放，
        /// 这样幻灯片变化只会重新导出缩略图，不会影响批注键。
        /// </summary>
        private static string BuildDeckStamp(PowerPoint.Presentation presentation)
        {
            int count = 0;
            long ticks = 0;
            try
            {
                count = presentation.Slides.Count;
                string path = presentation.FullName ?? "";
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                    ticks = File.GetLastWriteTimeUtc(path).Ticks;
            }
            catch { }

            return count + "-" + ticks.ToString("x");
        }

        /// <summary>旧版键（路径 + 页数 + 修改时间），仅用于把旧批注/白板迁移到新键。</summary>
        private static string BuildLegacyDeckKey(PowerPoint.Presentation presentation)
        {
            string path = "";
            int count = 0;
            long ticks = 0;
            try
            {
                path = presentation.FullName ?? "";
                count = presentation.Slides.Count;
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                    ticks = File.GetLastWriteTimeUtc(path).Ticks;
            }
            catch { }

            return Hash(path + "|" + count + "|" + ticks);
        }

        private static string Hash(string raw)
        {
            using (var sha = SHA1.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(raw));
                var sb = new StringBuilder();
                foreach (byte b in hash) sb.Append(b.ToString("x2"));
                return sb.ToString().Substring(0, 16);
            }
        }

        private void MigrateLegacyDeck(PowerPoint.Presentation presentation)
        {
            try
            {
                string legacy = BuildLegacyDeckKey(presentation);
                if (!string.IsNullOrEmpty(legacy) && legacy != DeckKey)
                    AppPaths.MigrateDeck(legacy, DeckKey);
            }
            catch { }
        }

        public void Dispose()
        {
            EndShow();
            try { if (App != null) Marshal.ReleaseComObject(App); } catch { }
            App = null;
        }
    }
}
