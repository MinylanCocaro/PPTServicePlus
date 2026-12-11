using System;
using System.Diagnostics;
using System.Threading;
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

            string mutexName = "PPTService.Next.Overlay.Mutex." + Process.GetCurrentProcess().SessionId;
            bool createdNew;
            _mutex = new Mutex(true, mutexName, out createdNew);

            if (!createdNew)
            {
                // 已有实例在运行：让它把工具条显示出来，然后退出。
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

            _controller = new AppController();
            _controller.Start();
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
