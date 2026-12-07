using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Threading;
using Microsoft.Win32;
using SolidWorks.Interop.sldworks;

namespace SemanticDrawings
{
    public sealed class NativeHost : IDisposable
    {
        private const int StartupTimeoutMilliseconds = 150000;
        private const int StartupPollMilliseconds = 250;
        private const int ShutdownGraceMilliseconds = 5000;
        private Process owned;
        private bool oldInputDimension;
        private int[] oldFrame;
        public SldWorks Application { get; private set; }

        public bool Alive
        {
            get
            {
                return owned != null && !owned.HasExited;
            }
        }

        public int ProcessId
        {
            get
            {
                return owned.Id;
            }
        }

        [DllImport("ole32.dll")]
        private static extern int CreateBindCtx(int reserved, out IBindCtx context);
        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int index);
        private static SldWorks Find(int pid)
        {
            IBindCtx context = null;
            IRunningObjectTable table = null;
            IEnumMoniker iterator = null;
            try
            {
                Marshal.ThrowExceptionForHR(CreateBindCtx(0, out context));
                context.GetRunningObjectTable(out table);
                table.EnumRunning(out iterator);
                var entry = new IMoniker[1];
                while (iterator.Next(1, entry, IntPtr.Zero) == 0)
                {
                    try
                    {
                        string name;
                        entry[0].GetDisplayName(context, null, out name);
                        if (name.EndsWith("SolidWorks_PID_" + pid, StringComparison.OrdinalIgnoreCase))
                        {
                            object value;
                            table.GetObject(entry[0], out value);
                            var application = value as SldWorks;
                            if (application != null && application.GetProcessID() == pid)
                            {
                                return application;
                            }
                        }
                    }
                    catch (COMException)
                    {
                    }
                    finally
                    {
                        Marshal.ReleaseComObject(entry[0]);
                    }
                }

                try
                {
                    var application = Marshal.GetActiveObject("SldWorks.Application") as SldWorks;
                    if (application != null && application.GetProcessID() == pid)
                    {
                        return application;
                    }
                }
                catch (COMException)
                {
                }

                return null;
            }
            finally
            {
                if (iterator != null)
                {
                    Marshal.ReleaseComObject(iterator);
                }

                if (table != null)
                {
                    Marshal.ReleaseComObject(table);
                }

                if (context != null)
                {
                    Marshal.ReleaseComObject(context);
                }
            }
        }

        public NativeHost()
        {
            var type = Type.GetTypeFromProgID("SldWorks.Application");
            if (type == null)
            {
                throw new InvalidOperationException("SolidWorks is not installed.");
            }

            string server = Convert.ToString(Registry.GetValue("HKEY_CLASSES_ROOT\\CLSID\\{" + type.GUID + "}\\LocalServer32", null, null)).Trim();
            if (server.Length == 0)
            {
                throw new InvalidOperationException("SolidWorks registration is missing.");
            }

            string executable = server.StartsWith("\"") ? server.Substring(1, server.IndexOf('"', 1) - 1) : server.Substring(0, server.IndexOf(".exe", StringComparison.OrdinalIgnoreCase) + 4);
            owned = Process.Start(new ProcessStartInfo(executable, "/b") { UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden });
            Console.WriteLine("Started dedicated SolidWorks PID=" + owned.Id);
            var clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < StartupTimeoutMilliseconds && !owned.HasExited)
            {
                Application = Find(owned.Id);
                if (Application != null)
                {
                    Application.UserControlBackground = true;
                    oldInputDimension = Application.GetUserPreferenceToggle(SwApi.InputDimensionPreference);
                    Application.SetUserPreferenceToggle(SwApi.InputDimensionPreference, false);
                    oldFrame = new[]
                    {
                        Application.FrameLeft,
                        Application.FrameTop,
                        Application.FrameWidth,
                        Application.FrameHeight
                    };
                    var frame = (Frame)Application.Frame();
                    Application.FrameLeft = GetSystemMetrics(76) + GetSystemMetrics(78) + 1024;
                    Application.FrameTop = GetSystemMetrics(77);
                    frame.KeepInvisible = false;
                    Application.Visible = true;
                    return;
                }

                Thread.Sleep(StartupPollMilliseconds);
            }

            Dispose();
            throw new TimeoutException("Dedicated SolidWorks did not register in time.");
        }

        public void Abort()
        {
            try
            {
                if (owned != null && !owned.HasExited)
                {
                    owned.Kill();
                }
            }
            catch (InvalidOperationException)
            {
            }
            catch (System.ComponentModel.Win32Exception)
            {
            }
        }

        public void Dispose()
        {
            if (owned == null)
            {
                return;
            }

            var process = owned;
            var application = Application;
            owned = null;
            Application = null;
            var cleanup = new Thread(delegate ()
            {
                try
                {
                    if (application != null)
                    {
                        application.SetUserPreferenceToggle(SwApi.InputDimensionPreference, oldInputDimension);
                        if (oldFrame != null)
                        {
                            application.FrameLeft = oldFrame[0];
                            application.FrameTop = oldFrame[1];
                            application.FrameWidth = oldFrame[2];
                            application.FrameHeight = oldFrame[3];
                        }

                        application.ExitApp();
                    }
                }
                catch
                {
                }
            });
            cleanup.IsBackground = true;
            cleanup.Start();
            cleanup.Join(ShutdownGraceMilliseconds);
            if (!process.HasExited && !process.WaitForExit(ShutdownGraceMilliseconds))
            {
                process.Kill();
            }

            process.Dispose();
        }
    }
}
