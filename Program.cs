using System;
using System.Net;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using SalaryMail.Forms;
using SalaryMail.Utils;

namespace SalaryMail
{
    internal static class Program
    {
        private const string MutexName = @"Local\SalaryMail.SingleInstance.v2";

        [STAThread]
        private static void Main()
        {
            // 单实例保护：避免两个窗口同时写 cache.json 互相覆盖
            bool createdNew;
            using (var mutex = new Mutex(true, MutexName, out createdNew))
            {
                if (!createdNew)
                {
                    ActivateExistingWindow();
                    return;
                }

                RunApplication();
                GC.KeepAlive(mutex);
            }
        }

        private static void RunApplication()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // 统一由我们自己的处理器接管，避免静默崩溃
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);

            AppDomain.CurrentDomain.UnhandledException += (s, e) =>
            {
                var ex = e.ExceptionObject as Exception;
                LogHelper.Error("未处理异常(AppDomain)", ex);
                MessageBox.Show(
                    "程序发生未处理异常，已记录到日志：\n" + LogHelper.LogDir + "\n\n" + (ex != null ? ex.Message : e.ExceptionObject),
                    "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            Application.ThreadException += (s, e) =>
            {
                LogHelper.Error("未处理异常(UI线程)", e.Exception);
                MessageBox.Show(
                    "程序发生异常，已记录到日志：\n" + LogHelper.LogDir + "\n\n" + e.Exception.Message,
                    "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            try
            {
                StartApp();
            }
            catch (Exception ex)
            {
                LogHelper.Error("启动失败", ex);
                MessageBox.Show("程序启动失败：\n" + ex.Message + "\n\n日志目录：" + LogHelper.LogDir,
                    "启动错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void StartApp()
        {
            LogHelper.Info("程序启动，版本 " + Application.ProductVersion);
            LogHelper.Cleanup();

            EnableModernTls();

            Application.Run(new MainForm());
        }

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        /// <summary>把已经运行的那个窗口拉到前台。</summary>
        private static void ActivateExistingWindow()
        {
            try
            {
                var current = System.Diagnostics.Process.GetCurrentProcess();
                foreach (var p in System.Diagnostics.Process.GetProcessesByName(current.ProcessName))
                {
                    if (p.Id == current.Id) continue;
                    if (p.MainWindowHandle == IntPtr.Zero) continue;

                    ShowWindow(p.MainWindowHandle, 9); // SW_RESTORE
                    SetForegroundWindow(p.MainWindowHandle);
                    return;
                }
            }
            catch { }

            MessageBox.Show("程序已经在运行中，请切换到已打开的窗口。", "提示",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        /// <summary>
        /// 在 .NET Framework 4.7.2 上启用 TLS 1.2/1.3。
        /// 使用数值强转而不是枚举名，保证在缺少对应枚举的老运行时上也不会编译/运行失败。
        /// </summary>
        private static void EnableModernTls()
        {
            try
            {
                const SecurityProtocolType tls12 = (SecurityProtocolType)3072;
                const SecurityProtocolType tls13 = (SecurityProtocolType)12288;

                var protocol = tls12;
                try
                {
                    // 仅当运行时支持时才启用 TLS 1.3
                    if (Enum.IsDefined(typeof(SecurityProtocolType), 12288)) protocol |= tls13;
                }
                catch { }

                ServicePointManager.SecurityProtocol |= protocol;
            }
            catch (Exception ex)
            {
                LogHelper.Warn("启用 TLS 1.2 失败", ex);
            }
        }
    }
}
