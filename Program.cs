using System;
using System.Net;
using System.Windows.Forms;
using SalaryMail.Forms;

namespace SalaryMail
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            // 确保 Win7 下也启用 TLS 1.2
            ServicePointManager.SecurityProtocol =
                SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) =>
            {
                MessageBox.Show("程序发生异常：" + e.Exception.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            Application.Run(new MainForm());
        }
    }
}
