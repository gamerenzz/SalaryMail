using System;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using SalaryMail.Utils;

namespace SalaryMail.Forms
{
    public class AboutForm : Form
    {
        public AboutForm()
        {
            this.Text = "关于";
            this.Size = new Size(440, 340);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);

            var pic = new PictureBox
            {
                Size = new Size(64, 64),
                Location = new Point(188, 18),
                SizeMode = PictureBoxSizeMode.StretchImage
            };
            try
            {
                var appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (appIcon != null) pic.Image = appIcon.ToBitmap();
            }
            catch { }

            var lblTitle = new Label
            {
                Text = "工资表邮件群发工具（单机离线版）",
                Font = new Font("Microsoft YaHei UI", 11f, FontStyle.Bold),
                Location = new Point(20, 92),
                Size = new Size(390, 26),
                TextAlign = ContentAlignment.MiddleCenter
            };

            var lblVer = new Label
            {
                Text = "版本 " + Application.ProductVersion,
                Location = new Point(20, 120),
                Size = new Size(390, 22),
                TextAlign = ContentAlignment.MiddleCenter
            };

            var lblDesc = new Label
            {
                Text = "纯本地解析 Excel，密码使用 Windows DPAPI 加密存储\n仅在测试连接或发信时直连您的 SMTP 服务器\n本工具不收集、不上传任何数据",
                ForeColor = Color.DimGray,
                Location = new Point(20, 148),
                Size = new Size(390, 60),
                TextAlign = ContentAlignment.MiddleCenter
            };

            var lnkLog = new LinkLabel
            {
                Text = "打开日志目录",
                Location = new Point(20, 214),
                Size = new Size(390, 22),
                TextAlign = ContentAlignment.MiddleCenter
            };
            lnkLog.LinkClicked += (s, e) => LogHelper.OpenLogFolder();

            var btnClose = new Button
            {
                Text = "关闭",
                Location = new Point(160, 248),
                Size = new Size(110, 34)
            };
            btnClose.Click += (s, e) => this.Close();

            this.Controls.AddRange(new Control[] { pic, lblTitle, lblVer, lblDesc, lnkLog, btnClose });
            this.AcceptButton = btnClose;
            this.CancelButton = btnClose;
        }
    }
}
