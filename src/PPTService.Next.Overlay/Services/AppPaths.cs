using System;
using System.IO;

namespace PPTService.Next.Overlay.Services
{
    internal static class AppPaths
    {
        public static readonly string Root = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "PPTService.Next");

        public static readonly string Logs = Path.Combine(Root, "logs");
        public static readonly string Temp = Path.Combine(Root, "temp");
        public static readonly string Cache = Path.Combine(Root, "cache");
        public static readonly string Annotations = Path.Combine(Root, "annotations");
        public static readonly string Whiteboards = Path.Combine(Root, "whiteboards");
        public static readonly string SettingsFile = Path.Combine(Root, "settings.json");

        // 存储结构升级：旧版本的 slide-N.isf / page-N.isf 不再读取，避免旧墨迹串到新版本。
        public const string SchemaVersion = "v2";

        static AppPaths()
        {
            Ensure(Root);
            Ensure(Logs);
            Ensure(Temp);
            Ensure(Cache);
            Ensure(Annotations);
            Ensure(Whiteboards);
        }

        public static void Ensure(string dir)
        {
            try { Directory.CreateDirectory(dir); } catch { }
        }

        /// <summary>
        /// 清理上次异常退出（写临时文件后没来得及替换）残留的 .tmp。
        /// 正常保存时临时文件会被 File.Replace 消费掉，这里的残留数量很少。
        /// </summary>
        public static void CleanupTemp()
        {
            try
            {
                foreach (string file in Directory.EnumerateFiles(Root, "*.tmp", SearchOption.AllDirectories))
                {
                    try { File.Delete(file); } catch { }
                }
            }
            catch { }
        }

        public static string ThumbnailDir(string deckKey, string stamp)
        {
            string dir = Path.Combine(Cache, deckKey ?? "unknown",
                string.IsNullOrEmpty(stamp) ? "default" : stamp);
            Ensure(dir);
            return dir;
        }

        public static string AnnotationDir(string deckKey)
        {
            string dir = Path.Combine(Annotations, SchemaVersion, deckKey ?? "unknown");
            Ensure(dir);
            return dir;
        }

        /// <summary>
        /// 旧版本用“路径 + 页数 + 修改时间”做键，文件一保存批注就找不到了。
        /// 这里把旧键目录里的内容搬到新的稳定键目录；只补缺失文件，绝不覆盖新数据。
        /// </summary>
        public static void MigrateDeck(string oldKey, string newKey)
        {
            if (string.IsNullOrEmpty(oldKey) || string.IsNullOrEmpty(newKey) || oldKey == newKey) return;

            MoveDirectory(Path.Combine(Annotations, SchemaVersion, oldKey),
                          Path.Combine(Annotations, SchemaVersion, newKey));
            MoveDirectory(Path.Combine(Whiteboards, SchemaVersion, oldKey),
                          Path.Combine(Whiteboards, SchemaVersion, newKey));

            // 缩略图可按需重新导出，旧键目录直接清理，避免缓存无限增长。
            try
            {
                string oldCache = Path.Combine(Cache, oldKey);
                if (Directory.Exists(oldCache)) Directory.Delete(oldCache, true);
            }
            catch { }
        }

        private static void MoveDirectory(string oldDir, string newDir)
        {
            try
            {
                if (!Directory.Exists(oldDir)) return;
                if (!Directory.Exists(newDir))
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(newDir));
                    Directory.Move(oldDir, newDir);
                    return;
                }

                foreach (string file in Directory.GetFiles(oldDir))
                {
                    string target = Path.Combine(newDir, Path.GetFileName(file));
                    if (!File.Exists(target)) File.Move(file, target);
                }

                // 全部文件都搬走后才删除空目录；有冲突文件时保留旧目录，绝不丢数据。
                if (Directory.GetFiles(oldDir).Length == 0
                    && Directory.GetDirectories(oldDir).Length == 0)
                {
                    Directory.Delete(oldDir);
                }
            }
            catch { }
        }
    }
}
