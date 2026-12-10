using System;
using System.Net;
using System.Runtime.CompilerServices;
using System.Windows.Forms;
using SalaryMail.Forms;

namespace SalaryMail
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            AppDomain.CurrentDomain.UnhandledException += (s, e) =>
            {
                var ex = e.ExceptionObject as Exception;
                MessageBox.Show("程序发生未处理异常：\n" + (ex != null ? ex.ToString() : e.ExceptionObject),
                    "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            Application.ThreadException += (s, e) =>
            {
                MessageBox.Show("程序发生异常：\n" + e.Exception.Message,
                    "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            try
            {
                StartApp();
            }
            catch (Exception ex)
            {
                MessageBox.Show("程序启动失败：\n" + ex.ToString(),
                    "启动错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void StartApp()
        {
            // 确保 Win7 下也启用 TLS 1.2
            ServicePointManager.SecurityProtocol =
                SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;

            Application.Run(new MainForm());
        }
    }
}
