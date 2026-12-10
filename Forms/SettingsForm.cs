using System;
using System.Drawing;
using System.Windows.Forms;
using SalaryMail.Models;
using SalaryMail.Services;

namespace SalaryMail.Forms
{
    public class SettingsForm : Form
    {
        private TextBox txtEmail;
        private TextBox txtPassword;
        private TextBox txtHost;
        private TextBox txtPort;
        private TextBox txtFromName;
        private NumericUpDown numInterval;
        private CheckBox chkIgnoreSsl;
        private Button btnVerify;
        private CheckedListBox clbColumns;
        private Button btnSelectAll;
        private Button btnUnselectAll;
        private LinkLabel lnkTemplate;
        private Button btnSave;
        private Button btnCancel;

        private readonly SmtpConfig _config;

        public SettingsForm(SmtpConfig currentConfig)
        {
            _config = currentConfig ?? new SmtpConfig();
            InitializeUI();
            LoadValues();
        }

        private void InitializeUI()
        {
            this.Text = "邮件与内容设置";
            this.Size = new Size(560, 580);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);

            int y = 18;
            AddLabel("邮件服务器设置", 20, y, true);
            y += 30;

            AddLabel("发信邮箱：", 30, y);
            txtEmail = AddTextBox(160, y - 3, 340);
            y += 34;

            AddLabel("邮箱密码/授权码：", 30, y);
            txtPassword = AddTextBox(160, y - 3, 340, true);
            y += 34;

            AddLabel("发件服务器：", 30, y);
            txtHost = AddTextBox(160, y - 3, 240);
            AddLabel("端口：", 408, y);
            txtPort = AddTextBox(452, y - 3, 48);
            y += 34;

            AddLabel("发送间隔(秒)：", 30, y);
            numInterval = new NumericUpDown
            {
                Location = new Point(160, y - 3),
                Width = 80,
                DecimalPlaces = 1,
                Increment = 0.5m,
                Minimum = 0m,
                Maximum = 60m
            };
            this.Controls.Add(numInterval);

            chkIgnoreSsl = new CheckBox
            {
                Text = "允许自签名证书(内网邮箱)",
                Location = new Point(255, y - 1),
                AutoSize = true
            };
            this.Controls.Add(chkIgnoreSsl);
            y += 36;

            btnVerify = new Button
            {
                Text = "测试连接",
                Location = new Point(160, y),
                Size = new Size(100, 30)
            };
            btnVerify.Click += BtnVerify_Click;
            this.Controls.Add(btnVerify);
            y += 45;

            AddLabel("邮件内容与列显示设置", 20, y, true);
            y += 30;

            AddLabel("发件人显示名：", 30, y);
            txtFromName = AddTextBox(160, y - 3, 340);
            y += 36;

            AddLabel("邮件显示的列：", 30, y);
            lnkTemplate = new LinkLabel
            {
                Text = "下载标准薪资模板(.xlsx)",
                Location = new Point(350, y),
                AutoSize = true
            };
            lnkTemplate.LinkClicked += LnkTemplate_LinkClicked;
            this.Controls.Add(lnkTemplate);
            y += 24;

            clbColumns = new CheckedListBox
            {
                Location = new Point(160, y),
                Size = new Size(340, 150),
                CheckOnClick = true
            };
            this.Controls.Add(clbColumns);

            btnSelectAll = new Button
            {
                Text = "全选",
                Location = new Point(75, y),
                Size = new Size(72, 28)
            };
            btnSelectAll.Click += (s, e) => SetAllChecked(true);
            this.Controls.Add(btnSelectAll);

            btnUnselectAll = new Button
            {
                Text = "全不选",
                Location = new Point(75, y + 36),
                Size = new Size(72, 28)
            };
            btnUnselectAll.Click += (s, e) => SetAllChecked(false);
            this.Controls.Add(btnUnselectAll);

            y += 168;

            btnSave = new Button
            {
                Text = "保存",
                Location = new Point(160, y),
                Size = new Size(100, 34),
                BackColor = Color.FromArgb(37, 117, 230),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnSave.Click += BtnSave_Click;
            this.Controls.Add(btnSave);

            btnCancel = new Button
            {
                Text = "取消",
                Location = new Point(275, y),
                Size = new Size(100, 34)
            };
            btnCancel.Click += (s, e) => { this.DialogResult = DialogResult.Cancel; this.Close(); };
            this.Controls.Add(btnCancel);
        }

        private void AddLabel(string text, int x, int y, bool bold = false)
        {
            var lbl = new Label
            {
                Text = text,
                Location = new Point(x, y),
                AutoSize = true,
                Font = bold ? new Font("Microsoft YaHei UI", 10f, FontStyle.Bold) : this.Font
            };
            this.Controls.Add(lbl);
        }

        private TextBox AddTextBox(int x, int y, int width, bool isPassword = false)
        {
            var tb = new TextBox
            {
                Location = new Point(x, y),
                Width = width,
                UseSystemPasswordChar = isPassword
            };
            this.Controls.Add(tb);
            return tb;
        }

        private void LoadValues()
        {
            txtEmail.Text = _config.User ?? string.Empty;
            txtPassword.Text = _config.Password ?? string.Empty;
            txtHost.Text = _config.Host ?? string.Empty;
            txtPort.Text = (_config.Port > 0 ? _config.Port : 465).ToString();
            txtFromName.Text = _config.FromName ?? "人事部";
            numInterval.Value = (decimal)Math.Max(0, Math.Min(60, _config.IntervalSeconds));
            chkIgnoreSsl.Checked = _config.IgnoreSslErrors;

            clbColumns.Items.Clear();
            foreach (var c in _config.Cells)
            {
                clbColumns.Items.Add(c.Name, c.Used);
            }
        }

        private void SetAllChecked(bool check)
        {
            for (int i = 0; i < clbColumns.Items.Count; i++)
            {
                clbColumns.SetItemChecked(i, check);
            }
        }

        private SmtpConfig CollectConfig()
        {
            int port = 465;
            int.TryParse(txtPort.Text.Trim(), out port);
            if (port <= 0) port = 465;

            var cfg = new SmtpConfig
            {
                Host = txtHost.Text.Trim(),
                Port = port,
                User = txtEmail.Text.Trim(),
                Password = txtPassword.Text,
                FromName = txtFromName.Text.Trim(),
                IntervalSeconds = (double)numInterval.Value,
                IgnoreSslErrors = chkIgnoreSsl.Checked
            };

            for (int i = 0; i < clbColumns.Items.Count; i++)
            {
                cfg.Cells.Add(new ColumnSetting
                {
                    Name = clbColumns.Items[i].ToString(),
                    Used = clbColumns.GetItemChecked(i)
                });
            }

            return cfg;
        }

        private async void BtnVerify_Click(object sender, EventArgs e)
        {
            var cfg = CollectConfig();
            if (string.IsNullOrWhiteSpace(cfg.Host) || string.IsNullOrWhiteSpace(cfg.User) || string.IsNullOrWhiteSpace(cfg.Password))
            {
                MessageBox.Show("请先填写发信邮箱、密码/授权码和发件服务器。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            btnVerify.Enabled = false;
            btnVerify.Text = "测试中...";
            try
            {
                await MailService.VerifyAsync(cfg);
                MessageBox.Show("验证[成功]！服务器连接与身份认证正常。", "测试结果", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("验证[失败]：\n" + ex.Message, "测试结果", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnVerify.Enabled = true;
                btnVerify.Text = "测试连接";
            }
        }

        private void LnkTemplate_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "保存薪资模板";
                sfd.Filter = "Excel 文件 (*.xlsx)|*.xlsx";
                sfd.FileName = "工资表模板.xlsx";
                if (sfd.ShowDialog(this) == DialogResult.OK)
                {
                    try
                    {
                        ExcelService.CreateTemplateXlsx(sfd.FileName);
                        MessageBox.Show("模板已保存到：\n" + sfd.FileName, "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("生成模板失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            var cfg = CollectConfig();
            LocalStorage.SaveConfig(cfg);
            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
