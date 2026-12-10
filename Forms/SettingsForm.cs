using System;
using System.Drawing;
using System.Windows.Forms;
using SalaryMail.Models;
using SalaryMail.Services;
using SalaryMail.Utils;

namespace SalaryMail.Forms
{
    public class SettingsForm : Form
    {
        private TextBox txtEmail;
        private TextBox txtPassword;
        private TextBox txtHost;
        private TextBox txtPort;
        private TextBox txtFromName;
        private TextBox txtEmailCol;
        private TextBox txtNameCol;
        private TextBox txtCcCol;
        private NumericUpDown numInterval;
        private NumericUpDown numRetry;
        private NumericUpDown numRetryDelay;
        private NumericUpDown numDailyQuota;
        private NumericUpDown numBatchSize;
        private NumericUpDown numBatchPause;
        private NumericUpDown numTimeout;
        private CheckBox chkIgnoreSsl;
        private CheckBox chkUseBcc;
        private CheckBox chkSaveLog;
        private CheckBox chkPreviewFirst;
        private TextBox txtSubjectTpl;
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
            this.Text = "设置";
            this.Size = new Size(700, 700);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);

            var tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(14, 6) };

            // ---------------- 页签 1：邮箱服务器 ----------------
            var page1 = new TabPage("邮箱服务器") { Padding = new Padding(16) };
            int y = 16;

            AddLabel(page1, "发信邮箱：", 20, y + 4);
            txtEmail = AddTextBox(page1, 130, y, 300);
            y += 38;

            AddLabel(page1, "密码/授权码：", 20, y + 4);
            txtPassword = AddTextBox(page1, 130, y, 300, true);
            y += 38;

            AddLabel(page1, "发件服务器：", 20, y + 4);
            txtHost = AddTextBox(page1, 130, y, 200);
            AddLabel(page1, "端口：", 344, y + 4);
            txtPort = AddTextBox(page1, 390, y, 60);
            y += 38;

            AddLabel(page1, "发件人显示名：", 20, y + 4);
            txtFromName = AddTextBox(page1, 130, y, 200);
            y += 38;

            AddLabel(page1, "超时(秒)：", 20, y + 4);
            numTimeout = AddNumeric(page1, 130, y, 70, 5, 300, 0);
            AddLabel(page1, "发送间隔(秒)：", 220, y + 4);
            numInterval = AddNumeric(page1, 330, y, 70, 0, 60, 1);
            y += 38;

            chkIgnoreSsl = new CheckBox
            {
                Text = "允许自签名证书（内网邮箱）",
                Location = new Point(130, y),
                AutoSize = true
            };
            page1.Controls.Add(chkIgnoreSsl);
            y += 36;

            btnVerify = new Button
            {
                Text = "测试连接",
                Location = new Point(130, y),
                Size = new Size(110, 32)
            };
            btnVerify.Click += BtnVerify_Click;
            page1.Controls.Add(btnVerify);

            // ---------------- 页签 2：发送策略 ----------------
            var page2 = new TabPage("发送策略") { Padding = new Padding(16) };
            y = 16;

            AddLabel(page2, "失败重试次数：", 20, y + 4);
            numRetry = AddNumeric(page2, 150, y, 70, 0, 10, 0);
            y += 38;

            AddLabel(page2, "重试间隔(秒)：", 20, y + 4);
            numRetryDelay = AddNumeric(page2, 150, y, 70, 1, 120, 0);
            y += 38;

            AddLabel(page2, "每日发送上限：", 20, y + 4);
            numDailyQuota = AddNumeric(page2, 150, y, 90, 0, 100000, 0);
            AddLabel(page2, "（0 = 不限制；QQ/163 建议 200~400）", 250, y + 4);
            y += 38;

            AddLabel(page2, "分批发送：每", 20, y + 4);
            numBatchSize = AddNumeric(page2, 130, y, 70, 0, 10000, 0);
            AddLabel(page2, "封暂停", 210, y + 4);
            numBatchPause = AddNumeric(page2, 270, y, 70, 1, 3600, 0);
            AddLabel(page2, "秒（0 = 不分批）", 350, y + 4);
            y += 38;

            chkSaveLog = new CheckBox
            {
                Text = "记录本地发送日志（便于事后核对）",
                Location = new Point(150, y),
                AutoSize = true
            };
            page2.Controls.Add(chkSaveLog);
            y += 34;

            chkPreviewFirst = new CheckBox
            {
                Text = "群发前必须先试发预览（防误发）",
                Location = new Point(150, y),
                AutoSize = true
            };
            page2.Controls.Add(chkPreviewFirst);
            y += 40;

            AddLabel(page2, "说明：发送间隔过小（<1 秒）容易触发服务商限流，" + Environment.NewLine +
                "建议个人邮箱 1.5~3 秒，企业邮箱 0.5~1 秒。", 20, y);

            // ---------------- 页签 3：数据与内容 ----------------
            var page3 = new TabPage("数据与内容") { Padding = new Padding(16) };
            y = 16;

            AddLabel(page3, "收件人列名：", 20, y + 4);
            txtEmailCol = AddTextBox(page3, 130, y, 160);
            AddLabel(page3, "姓名列名：", 310, y + 4);
            txtNameCol = AddTextBox(page3, 390, y, 120);
            y += 38;

            AddLabel(page3, "抄送列名：", 20, y + 4);
            txtCcCol = AddTextBox(page3, 130, y, 160);
            AddLabel(page3, "（留空则不抄送）", 300, y + 4);
            y += 38;

            AddLabel(page3, "主题模板：", 20, y + 4);
            txtSubjectTpl = AddTextBox(page3, 130, y, 320);
            y += 26;
            AddLabel(page3, "可用占位符：{yyyy} 年  {M} 月  {d} 日（默认取上一个月）", 130, y);
            y += 34;

            chkUseBcc = new CheckBox
            {
                Text = "抄送使用密送(BCC)",
                Location = new Point(130, y),
                AutoSize = true
            };
            page3.Controls.Add(chkUseBcc);
            y += 34;

            AddLabel(page3, "邮件显示的列：", 20, y + 4);
            lnkTemplate = new LinkLabel
            {
                Text = "下载标准薪资模板(.xlsx)",
                Location = new Point(390, y + 4),
                AutoSize = true
            };
            lnkTemplate.LinkClicked += LnkTemplate_LinkClicked;
            page3.Controls.Add(lnkTemplate);
            y += 26;

            clbColumns = new CheckedListBox
            {
                Location = new Point(130, y),
                Size = new Size(340, 150),
                CheckOnClick = true
            };
            page3.Controls.Add(clbColumns);

            btnSelectAll = new Button { Text = "全选", Location = new Point(30, y), Size = new Size(80, 30) };
            btnSelectAll.Click += (s, e) => SetAllChecked(true);
            page3.Controls.Add(btnSelectAll);

            btnUnselectAll = new Button { Text = "全不选", Location = new Point(30, y + 40), Size = new Size(80, 30) };
            btnUnselectAll.Click += (s, e) => SetAllChecked(false);
            page3.Controls.Add(btnUnselectAll);

            tabs.TabPages.Add(page1);
            tabs.TabPages.Add(page2);
            tabs.TabPages.Add(page3);

            // ---------------- 底部按钮 ----------------
            var btnPanel = new Panel { Dock = DockStyle.Bottom, Height = 56, BackColor = Color.FromArgb(245, 246, 248) };

            btnSave = new Button
            {
                Text = "保存",
                Location = new Point(430, 12),
                Size = new Size(110, 34),
                BackColor = Color.FromArgb(37, 117, 230),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnSave.Click += BtnSave_Click;

            btnCancel = new Button
            {
                Text = "取消",
                Location = new Point(552, 12),
                Size = new Size(110, 34)
            };
            btnCancel.Click += (s, e) => { this.DialogResult = DialogResult.Cancel; this.Close(); };

            btnPanel.Controls.Add(btnSave);
            btnPanel.Controls.Add(btnCancel);

            this.Controls.Add(tabs);
            this.Controls.Add(btnPanel);
            this.AcceptButton = null;
            this.CancelButton = btnCancel;
        }

        private void AddLabel(Control parent, string text, int x, int y, bool bold = false)
        {
            var lbl = new Label
            {
                Text = text,
                Location = new Point(x, y),
                AutoSize = true,
                Font = bold ? new Font("Microsoft YaHei UI", 10f, FontStyle.Bold) : this.Font
            };
            parent.Controls.Add(lbl);
        }

        private TextBox AddTextBox(Control parent, int x, int y, int width, bool isPassword = false)
        {
            var tb = new TextBox
            {
                Location = new Point(x, y),
                Width = width,
                UseSystemPasswordChar = isPassword
            };
            parent.Controls.Add(tb);
            return tb;
        }

        private NumericUpDown AddNumeric(Control parent, int x, int y, int width,
            decimal min, decimal max, int decimals)
        {
            var num = new NumericUpDown
            {
                Location = new Point(x, y),
                Width = width,
                Minimum = min,
                Maximum = max,
                DecimalPlaces = decimals,
                Increment = decimals > 0 ? 0.5m : 1m
            };
            parent.Controls.Add(num);
            return num;
        }

        private void LoadValues()
        {
            txtEmail.Text = _config.User ?? string.Empty;
            txtPassword.Text = _config.Password ?? string.Empty;
            txtHost.Text = _config.Host ?? string.Empty;
            txtPort.Text = (_config.Port > 0 ? _config.Port : 465).ToString();
            txtFromName.Text = _config.FromName ?? "人事部";
            txtEmailCol.Text = _config.EmailColumn ?? "邮箱";
            txtNameCol.Text = _config.NameColumn ?? "姓名";
            txtCcCol.Text = _config.CcColumn ?? string.Empty;
            txtSubjectTpl.Text = _config.SubjectTemplate ?? "{yyyy}年{M}月工资条";

            numInterval.Value = Clamp(numInterval, (decimal)_config.IntervalSeconds);
            numTimeout.Value = Clamp(numTimeout, _config.SendTimeoutSeconds);
            numRetry.Value = Clamp(numRetry, _config.RetryTimes);
            numRetryDelay.Value = Clamp(numRetryDelay, (decimal)_config.RetryDelaySeconds);
            numDailyQuota.Value = Clamp(numDailyQuota, _config.DailyQuota);
            numBatchSize.Value = Clamp(numBatchSize, _config.BatchSize);
            numBatchPause.Value = Clamp(numBatchPause, _config.BatchPauseSeconds);

            chkIgnoreSsl.Checked = _config.IgnoreSslErrors;
            chkUseBcc.Checked = _config.UseBcc;
            chkSaveLog.Checked = _config.SaveLog;
            chkPreviewFirst.Checked = _config.PreviewBeforeSend;

            clbColumns.Items.Clear();
            foreach (var c in _config.Cells)
            {
                clbColumns.Items.Add(c.Name, c.Used);
            }
        }

        private static decimal Clamp(NumericUpDown num, decimal value)
        {
            if (value < num.Minimum) return num.Minimum;
            if (value > num.Maximum) return num.Maximum;
            return value;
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
            int port;
            if (!int.TryParse(txtPort.Text.Trim(), out port) || port <= 0) port = 465;

            var cfg = new SmtpConfig
            {
                Host = txtHost.Text.Trim(),
                Port = port,
                User = txtEmail.Text.Trim(),
                FromName = txtFromName.Text.Trim(),
                IntervalSeconds = (double)numInterval.Value,
                SendTimeoutSeconds = (int)numTimeout.Value,
                RetryTimes = (int)numRetry.Value,
                RetryDelaySeconds = (double)numRetryDelay.Value,
                DailyQuota = (int)numDailyQuota.Value,
                BatchSize = (int)numBatchSize.Value,
                BatchPauseSeconds = (int)numBatchPause.Value,
                IgnoreSslErrors = chkIgnoreSsl.Checked,
                UseBcc = chkUseBcc.Checked,
                SaveLog = chkSaveLog.Checked,
                PreviewBeforeSend = chkPreviewFirst.Checked,
                EmailColumn = string.IsNullOrWhiteSpace(txtEmailCol.Text) ? "邮箱" : txtEmailCol.Text.Trim(),
                NameColumn = txtNameCol.Text.Trim(),
                CcColumn = txtCcCol.Text.Trim(),
                SubjectTemplate = string.IsNullOrWhiteSpace(txtSubjectTpl.Text) ? "{yyyy}年{M}月工资条" : txtSubjectTpl.Text.Trim(),
                LastSheetIndex = _config.LastSheetIndex
            };

            // 密码留空 = 保持原值
            if (!string.IsNullOrEmpty(txtPassword.Text)) cfg.Password = txtPassword.Text;
            else cfg.EncryptedPassword = _config.EncryptedPassword;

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
                MessageBox.Show("请先填写发信邮箱、密码/授权码和发件服务器。", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            btnVerify.Enabled = false;
            btnVerify.Text = "测试中...";
            Cursor = Cursors.WaitCursor;
            try
            {
                using (var cts = new System.Threading.CancellationTokenSource(TimeSpan.FromSeconds(30)))
                {
                    await MailService.VerifyAsync(cfg, cts.Token);
                }
                MessageBox.Show("验证成功！服务器连接与身份认证正常。", "测试结果",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                LogHelper.Warn("SMTP 测试连接失败", ex);
                MessageBox.Show("验证失败：" + Environment.NewLine + MailService.Describe(ex) +
                    Environment.NewLine + Environment.NewLine +
                    "常见原因：\n" +
                    "· 邮箱未开启 SMTP 服务\n" +
                    "· 使用登录密码而非授权码\n" +
                    "· 端口与加密方式不匹配（465=SSL / 587=STARTTLS / 25=不加密）",
                    "测试结果", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnVerify.Enabled = true;
                btnVerify.Text = "测试连接";
                Cursor = Cursors.Default;
            }
        }

        private void LnkTemplate_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "保存薪资模板";
                sfd.Filter = "Excel 文件 (*.xlsx)|*.xlsx";
                sfd.FileName = "工资表模板.xlsx";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    TemplateService.CreateTemplateXlsx(sfd.FileName);
                    MessageBox.Show("模板已保存到：" + Environment.NewLine + sfd.FileName, "成功",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("生成模板失败：" + ex.Message, "错误",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            var cfg = CollectConfig();
            // 允许先把列设置保存下来；发信邮箱留空/填错会在发送前被拦下
            if (!string.IsNullOrWhiteSpace(cfg.User) && !Validator.IsValidEmail(cfg.User))
            {
                MessageBox.Show("发信邮箱格式不正确，请检查后重试。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!LocalStorage.SaveConfig(cfg))
            {
                MessageBox.Show("保存失败，请检查磁盘空间或权限。", "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
