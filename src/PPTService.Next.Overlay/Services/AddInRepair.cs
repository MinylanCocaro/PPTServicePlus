using System;
using System.Diagnostics;
using System.Text;
using Microsoft.Win32;

namespace PPTService.Next.Overlay.Services
{
    /// <summary>
    /// Office 在加载项偶尔超时/异常后会把 LoadBehavior 改成 2 并写入禁用列表，
    /// 之后 PowerPoint 就一直不加载。这里在每次启动时恢复当前用户的加载项状态。
    /// </summary>
    internal static class AddInRepair
    {
        private const string ProgId = "PPTService.Next.AddIn";

        public static void Repair()
        {
            RepairLoadBehavior();
            MarkDoNotDisable();
            ClearDisabledItems();
            KillHeadlessHosts();
        }

        /// <summary>
        /// Office 的“预启动”会在后台拉起一个没有窗口的 POWERPNT.EXE。
        /// 这个进程如果是在安装/注册加载项之前起来的，用户随后双击文稿时
        /// 会复用它，导致加载项没被读取；必须退出重开才正常。
        /// 这里只清理“运行超过 20 秒且没有主窗口”的后台实例，
        /// 用户正在使用的窗口绝不动。
        /// </summary>
        public static void KillHeadlessHosts()
        {
            KillHeadless("POWERPNT");
            KillHeadless("wpp");
        }

        private static void KillHeadless(string processName)
        {
            try
            {
                foreach (Process process in Process.GetProcessesByName(processName))
                {
                    try
                    {
                        if (process.MainWindowHandle != IntPtr.Zero) continue;
                        if ((DateTime.Now - process.StartTime).TotalSeconds < 20) continue;

                        Log.Info("清理后台无窗口的 " + processName + " 进程（加载项未注册前遗留）: " + process.Id);
                        process.Kill();
                    }
                    catch { }
                    finally { process.Dispose(); }
                }
            }
            catch { }
        }

        /// <summary>
        /// Office 在加载项首次加载超时（首次运行 + 杀毒扫描很常见）后会把
        /// LoadBehavior 改成 2 并禁用；被禁用后必须重启 PowerPoint 才能恢复。
        /// 在“不要禁用加载项”名单里登记后，Office 就不会自动禁用它。
        /// </summary>
        private static void MarkDoNotDisable()
        {
            try
            {
                using (RegistryKey office = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office"))
                {
                    if (office == null) return;
                    foreach (string version in office.GetSubKeyNames())
                    {
                        if (version.IndexOf('.') < 0) continue;

                        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(
                            @"Software\Microsoft\Office\" + version +
                            @"\PowerPoint\Resiliency\DoNotDisableAddinList"))
                        {
                            if (key != null) key.SetValue(ProgId, 1, RegistryValueKind.DWord);
                        }
                    }
                }
            }
            catch { }
        }

        private static void RepairLoadBehavior()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(
                    @"Software\Microsoft\Office\PowerPoint\AddIns\" + ProgId))
                {
                    if (key == null) return;
                    key.SetValue("Description", "PPTService+", RegistryValueKind.String);
                    key.SetValue("FriendlyName", "演示工具", RegistryValueKind.String);
                    key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                }
            }
            catch { }
        }

        private static void ClearDisabledItems()
        {
            try
            {
                using (RegistryKey office = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office"))
                {
                    if (office == null) return;
                    foreach (string version in office.GetSubKeyNames())
                    {
                        if (version.IndexOf('.') < 0) continue;
                        ClearVersion(version);
                    }
                }
            }
            catch { }
        }

        private static void ClearVersion(string version)
        {
            try
            {
                using (RegistryKey resiliency = Registry.CurrentUser.OpenSubKey(
                    @"Software\Microsoft\Office\" + version + @"\PowerPoint\Resiliency", true))
                {
                    if (resiliency == null) return;
                    using (RegistryKey items = resiliency.OpenSubKey("DisabledItems", true))
                    {
                        if (items == null) return;

                        string[] names = items.GetValueNames();
                        foreach (string name in names)
                        {
                            if (!IsOurEntry(items.GetValue(name))) continue;
                            try { items.DeleteValue(name, false); } catch { }
                        }
                    }
                }
            }
            catch { }
        }

        private static bool IsOurEntry(object value)
        {
            try
            {
                string text = value as string;
                byte[] data = value as byte[];
                if (text == null && data != null && data.Length > 0)
                {
                    // Office 的禁用记录可能是 ASCII 或 UTF-16 序列化的路径/ProgID。
                    text = Encoding.ASCII.GetString(data) + "\n" + Encoding.Unicode.GetString(data);
                }
                return text != null &&
                       text.IndexOf("PPTService", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                return false;
            }
        }
    }
}
