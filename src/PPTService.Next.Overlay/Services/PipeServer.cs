using System;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Threading;

namespace PPTService.Next.Overlay.Services
{
    internal sealed class PipeServer : IDisposable
    {
        private readonly string _pipeName;
        private readonly Action<string> _onCommand;
        private readonly Thread _thread;
        private volatile bool _stopping;
        private NamedPipeServerStream _current;

        public PipeServer(string pipeName, Action<string> onCommand)
        {
            _pipeName = pipeName;
            _onCommand = onCommand;
            _thread = new Thread(Loop) { IsBackground = true, Name = "PPTService.Next.Pipe" };
        }

        public void Start()
        {
            _thread.Start();
        }

        private void Loop()
        {
            while (!_stopping)
            {
                try
                {
                    using (var server = new NamedPipeServerStream(
                        _pipeName, PipeDirection.In, 1, PipeTransmissionMode.Byte, PipeOptions.None))
                    {
                        _current = server;
                        server.WaitForConnection();
                        using (var reader = new StreamReader(server, new UTF8Encoding(false)))
                        {
                            string line;
                            while (!_stopping && (line = reader.ReadLine()) != null)
                            {
                                line = line.Trim();
                                if (line.Length == 0) continue;
                                try { _onCommand(line); }
                                catch (Exception ex) { Log.Error("处理命令失败: " + line, ex); }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    if (!_stopping) Log.Error("命令管道异常", ex);
                    Thread.Sleep(300);
                }
                finally
                {
                    _current = null;
                }
            }
        }

        public void Dispose()
        {
            _stopping = true;
            try { if (_current != null) _current.Dispose(); } catch { }
            try { if (_thread.IsAlive) _thread.Join(500); } catch { }
        }

        public static bool Send(string pipeName, string command, int timeoutMs = 250)
        {
            try
            {
                using (var client = new NamedPipeClientStream(".", pipeName, PipeDirection.Out))
                {
                    client.Connect(timeoutMs);
                    using (var writer = new StreamWriter(client, new UTF8Encoding(false)))
                    {
                        writer.WriteLine(command);
                        writer.Flush();
                    }
                    return true;
                }
            }
            catch { return false; }
        }
    }
}
