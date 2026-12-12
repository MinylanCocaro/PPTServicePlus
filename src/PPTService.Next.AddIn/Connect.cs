using System;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using PPTService.Next.AddIn.Interop;

namespace PPTService.Next.AddIn
{
    [ComVisible(true)]
    [Guid("4E0B6E2A-3C4D-4F8A-9B51-7A2D3C6E8F10")]
    [ProgId("PPTService.Next.AddIn")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        static Connect()
        {
            AddInLog.Write("Connect 类型已加载");
        }

        public Connect()
        {
            AddInLog.Write("Connect 实例已创建");
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            AddInLog.Write("OnConnection 进入: " + connectMode);
            try
            {
                // 关键：OnConnection 必须尽快返回。拉起托盘进程放到后台线程，
                // 否则杀毒软件首次扫描 exe 时可能让 Office 判定加载超时并禁用加载项。
                System.Threading.ThreadPool.QueueUserWorkItem(delegate
                {
                    try { OverlayLauncher.EnsureRunning(); }
                    catch (Exception ex) { AddInLog.Write("EnsureRunning failed: " + ex); }
                });

                AddInLog.Write("OnConnection: 完成");
            }
            catch (Exception ex)
            {
                AddInLog.Write("OnConnection failed: " + ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            try
            {
                OverlayLauncher.TrySend("hide");
                AddInLog.Write("OnDisconnection: " + removeMode);
            }
            catch (Exception ex)
            {
                AddInLog.Write("OnDisconnection failed: " + ex);
            }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            try
            {
                AddInLog.Write("GetCustomUI: " + ribbonId);
                return RibbonXml;
            }
            catch (Exception ex)
            {
                AddInLog.Write("GetCustomUI failed: " + ex);
                return null;
            }
        }

        // Ribbon callbacks -------------------------------------------------
        // 这些回调跑在 Office 的 UI 线程上：只做“派发”，不做“启动进程 + 等管道”，
        // 否则拉起托盘进程时 PowerPoint 界面会卡住几秒，看起来像卡死/崩溃。
        public void OnShowToolbar(object control)
        {
            Launch("show");
        }

        public void OnOpenWhiteboard(object control)
        {
            Launch("whiteboard");
        }

        public void OnOpenOverview(object control)
        {
            Launch("overview");
        }

        private static void Launch(string command)
        {
            try
            {
                System.Threading.ThreadPool.QueueUserWorkItem(delegate
                {
                    try { OverlayLauncher.Show(command); }
                    catch (Exception ex) { AddInLog.Write("Show(" + command + ") failed: " + ex); }
                });
            }
            catch (Exception ex)
            {
                // 派发失败也只记日志：绝不让异常冒回 Office 的 UI 线程。
                AddInLog.Write("派发命令失败: " + ex);
            }
        }

        private const string RibbonXml =
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab id=""PPTServiceNextTab"" label=""演示"">
        <group id=""PPTServiceNextGroup"" label=""PPTService+"">
          <button id=""btnShowToolbar"" label=""显示工具条"" size=""large""
                  onAction=""OnShowToolbar""
                  screentip=""放映时显示画笔、橡皮、白板与翻页工具""/>
          <button id=""btnWhiteboard"" label=""打开白板"" size=""large""
                  onAction=""OnOpenWhiteboard""
                  screentip=""打开可保存的多页白板""/>
          <button id=""btnOverview"" label=""幻灯片总览"" size=""large""
                  onAction=""OnOpenOverview""
                  screentip=""缩略图总览并跳转""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
    }

    internal static class OverlayLauncher
    {
        private static readonly string PipeName =
            "PPTService.Next.Overlay." + Process.GetCurrentProcess().SessionId;

        public static void EnsureRunning()
        {
            if (TrySend("ping")) return;
            StartOverlay("--watch");
        }

        public static void Show(string command)
        {
            if (TrySend(command)) return;
            StartOverlay("--watch");
            for (int i = 0; i < 16; i++)
            {
                System.Threading.Thread.Sleep(150);
                if (TrySend(command)) return;
            }
        }

        public static bool TrySend(string command)
        {
            try
            {
                using (var client = new NamedPipeClientStream(".", PipeName, PipeDirection.Out))
                {
                    client.Connect(220);
                    using (var writer = new StreamWriter(client, new UTF8Encoding(false)))
                    {
                        writer.WriteLine(command);
                        writer.Flush();
                    }
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }

        private static DateTime _lastLaunch = DateTime.MinValue;
        private static readonly object LaunchGate = new object();

        private static void StartOverlay(string args)
        {
            try
            {
                string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                string exe = Path.Combine(dir, "PPTService+.exe");
                if (!File.Exists(exe)) return;

                // 托盘进程反复崩溃时，每次点击都会拉起一次；限流成 10 秒一次，
                // 避免“点一下卡一下”的连锁反应，也不影响用户主动重开。
                lock (LaunchGate)
                {
                    if ((DateTime.UtcNow - _lastLaunch).TotalSeconds < 10) return;
                    _lastLaunch = DateTime.UtcNow;
                }

                Process.Start(new ProcessStartInfo
                {
                    FileName = exe,
                    Arguments = args,
                    WorkingDirectory = dir,
                    UseShellExecute = false,
                    CreateNoWindow = true
                });
            }
            catch (Exception ex)
            {
                AddInLog.Write("StartOverlay failed: " + ex);
            }
        }
    }

    internal static class AddInLog
    {
        private static readonly object Gate = new object();
        private static readonly string PathFile = BuildPath();

        private static string BuildPath()
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "PPTService.Next", "logs");
                Directory.CreateDirectory(dir);
                return Path.Combine(dir, "addin.log");
            }
            catch { return null; }
        }

        public static void Write(string message)
        {
            if (PathFile == null) return;
            try
            {
                lock (Gate)
                {
                    var info = new FileInfo(PathFile);
                    if (info.Exists && info.Length > 1024 * 512)
                    {
                        try { File.Delete(PathFile + ".old"); } catch { }
                        try { File.Move(PathFile, PathFile + ".old"); } catch { }
                    }
                    File.AppendAllText(PathFile,
                        DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message + Environment.NewLine,
                        Encoding.UTF8);
                }
            }
            catch { }
        }
    }
}
