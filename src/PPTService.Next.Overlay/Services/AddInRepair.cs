using System;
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
            ClearDisabledItems();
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
