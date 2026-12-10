using System;
using System.Drawing;
using System.Windows.Forms;

namespace SalaryMail.Forms
{
    public class AboutForm : Form
    {
        public AboutForm()
        {
            this.Text = "关于";
            this.Size = new Size(380, 260);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);

            var pic = new PictureBox
            {
                Size = new Size(64, 64),
                Location = new Point(155, 20),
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
                Location = new Point(20, 96),
                Size = new Size(325, 26),
                TextAlign = ContentAlignment.MiddleCenter
            };

            var lblVer = new Label
            {
                Text = "版本 " + Application.ProductVersion,
                Location = new Point(20, 128),
                Size = new Size(325, 22),
                TextAlign = ContentAlignment.MiddleCenter
            };

            var lblDesc = new Label
            {
                Text = "纯本地解析 Excel 表格与 DPAPI 密码加密\n仅在测试连接或发信时直连您的 SMTP 服务器",
                ForeColor = Color.DimGray,
                Location = new Point(20, 158),
                Size = new Size(325, 42),
                TextAlign = ContentAlignment.MiddleCenter
            };

            this.Controls.AddRange(new Control[] { pic, lblTitle, lblVer, lblDesc });
        }
    }
}
