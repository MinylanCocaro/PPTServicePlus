using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using PPTService.Next.Overlay.Services;

namespace PPTService.Next.Overlay
{
    public partial class App : Application
    {
        private Mutex _mutex;
        private AppController _controller;

        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            // 排查“改了没生效”用：日志第一行就写明这次跑的到底是哪个 exe、哪个版本。
            try
            {
                Log.Info("启动 v" + typeof(App).Assembly.GetName().Version
                         + " pid=" + Process.GetCurrentProcess().Id
                         + " exe=" + System.Reflection.Assembly.GetExecutingAssembly().Location);
            }
            catch { }

            string mutexName = "PPTService.Next.Overlay.Mutex." + Process.GetCurrentProcess().SessionId;
            bool createdNew;
            _mutex = new Mutex(true, mutexName, out createdNew);

            if (!createdNew)
            {
                // 已有实例在运行：让它把工具条显示出来，然后退出。
                Log.Info("已有实例在运行：本次启动只发了一次“显示工具条”请求，随后退出（不会执行新代码）");
                try { _mutex.Dispose(); } catch { }
                _mutex = null;

                string pipeName = "PPTService.Next.Overlay." + Process.GetCurrentProcess().SessionId;
                PipeServer.Send(pipeName, "show", 500);
                Shutdown();
                return;
            }

            ShutdownMode = ShutdownMode.OnExplicitShutdown;

            // 修复被 Office 自动禁用的加载项，避免“装完有时能加载、有时不加载”。
            AddInRepair.Repair();

            // 上次异常退出可能留下写了一半的 .tmp，启动时清掉。
            AppPaths.CleanupTemp();

            // 全局异常兜底：批注工具崩掉比报错更糟，UI 线程异常记日志后继续运行。
            DispatcherUnhandledException += (s, args) =>
            {
                Log.Error("UI 线程未处理异常", args.Exception);
                args.Handled = true;
            };

            // 非 UI 线程异常无法拦截，只记日志，不吞掉。
            AppDomain.CurrentDomain.UnhandledException += (s, args) =>
            {
                Log.Error("未处理异常", args.ExceptionObject as Exception);
            };

            // 未观察的 Task 异常记日志后标记已观察，避免进程被终结。
            TaskScheduler.UnobservedTaskException += (s, args) =>
            {
                Log.Error("未观察的任务异常", args.Exception);
                args.SetObserved();
            };

            _controller = new AppController();
            try
            {
                _controller.Start();
            }
            catch (Exception ex)
            {
                // 启动失败不能留下没有界面的僵尸进程，记日志后直接退出。
                Log.Error("启动失败", ex);
                Shutdown();
            }
        }

        protected override void OnExit(ExitEventArgs e)
        {
            if (_controller != null)
            {
                _controller.Stop();
                _controller = null;
            }

            try { if (_mutex != null) _mutex.ReleaseMutex(); } catch { }
            try { if (_mutex != null) _mutex.Dispose(); } catch { }
            _mutex = null;

            base.OnExit(e);
        }
    }
}
