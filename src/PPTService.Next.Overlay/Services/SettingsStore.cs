using System;
using System.IO;
using System.Windows.Media;
using Newtonsoft.Json;

namespace PPTService.Next.Overlay.Services
{
    public class AppSettings
    {
        public string PenColorHex { get; set; } = "#FF4D6D";
        public string InkColorHex { get; set; } = "#FF4D6D";
        public double InkWidth { get; set; } = 4;
        public double HighlighterWidth { get; set; } = 18;
        public double EraserSize { get; set; } = 22;
        /// <summary>笔迹风格：chinese / mixed。</summary>
        public string InkStyle { get; set; } = "chinese";
        public bool GuardEnabled { get; set; } = false;

        [JsonIgnore]
        public Color PenColor
        {
            get { return ParseColor(PenColorHex, Color.FromRgb(0xFF, 0x4D, 0x6D)); }
        }

        [JsonIgnore]
        public Color InkColor
        {
            get { return ParseColor(InkColorHex, Color.FromRgb(0xFF, 0x4D, 0x6D)); }
        }

        public static Color ParseColor(string value, Color fallback)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(value)) return fallback;
                object obj = ColorConverter.ConvertFromString(value);
                return obj is Color ? (Color)obj : fallback;
            }
            catch
            {
                return fallback;
            }
        }
    }

    internal static class SettingsStore
    {
        private static AppSettings _current;

        public static AppSettings Current
        {
            get
            {
                if (_current == null) _current = Load();
                return _current;
            }
        }

        public static AppSettings Load()
        {
            try
            {
                if (File.Exists(AppPaths.SettingsFile))
                {
                    var json = File.ReadAllText(AppPaths.SettingsFile);
                    var settings = JsonConvert.DeserializeObject<AppSettings>(json);
                    if (settings != null) return settings;
                }
            }
            catch (Exception ex)
            {
                Log.Error("读取设置失败", ex);
            }
            return new AppSettings();
        }

        public static void Save()
        {
            string tempPath = AppPaths.SettingsFile + ".tmp";
            try
            {
                var json = JsonConvert.SerializeObject(Current, Formatting.Indented);
                // 先写临时文件，成功后再原子替换；直接覆盖写会把原设置文件先截断，
                // 写到一半失败时下次启动只能回退默认设置。
                File.WriteAllText(tempPath, json);
                if (File.Exists(AppPaths.SettingsFile))
                    File.Replace(tempPath, AppPaths.SettingsFile, null);
                else
                    File.Move(tempPath, AppPaths.SettingsFile);
            }
            catch (Exception ex)
            {
                Log.Error("保存设置失败", ex);
                try
                {
                    if (File.Exists(tempPath)) File.Delete(tempPath);
                }
                catch { }
            }
        }
    }
}
