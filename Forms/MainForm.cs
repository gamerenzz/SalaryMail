using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using SalaryMail.Models;
using SalaryMail.Services;

namespace SalaryMail.Forms
{
    public class MainForm : Form
    {
        private Button btnLoad;
        private Button btnPreview;
        private Button btnSend;
        private Button btnStop;
        private Button btnClearCache;
        private Button btnSettings;
        private Button btnAbout;

        private TextBox txtSubject;
        private TextBox txtMailHead;
        private DataGridView dgvSalary;
        private Label lblStatus;
        private ProgressBar progressBar;

        private SmtpConfig _smtpConfig;
        private CacheData _cacheData;
        private CancellationTokenSource _cts;
        private bool _isSending = false;

        public MainForm()
        {
            InitializeUI();
            LoadInitialData();
        }

        private void InitializeUI()
        {
            this.Text = "工资表邮件群发工具（单机离线版）";
            this.Size = new Size(1180, 740);
            this.MinimumSize = new Size(920, 600);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);
            try { this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            // 1. 顶部工具栏
            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 52,
                BackColor = Color.FromArgb(245, 246, 248),
                Padding = new Padding(10, 8, 10, 8)
            };

            btnLoad = CreateToolButton("加载数据表", 10, Color.FromArgb(255, 255, 255));
            btnPreview = CreateToolButton("试发预览(给自己)", 125, Color.FromArgb(255, 255, 255));
            btnSend = CreateToolButton("发送邮件", 265, Color.FromArgb(37, 117, 230), Color.White);
            btnStop = CreateToolButton("停止发送", 380, Color.FromArgb(220, 53, 69), Color.White);
            btnStop.Visible = false;
            btnClearCache = CreateToolButton("清空缓存", 380, Color.FromArgb(255, 255, 255));
            btnSettings = CreateToolButton("设置", 495, Color.FromArgb(255, 255, 255));
            btnAbout = CreateToolButton("关于", 610, Color.FromArgb(255, 255, 255));

            btnLoad.Click += BtnLoad_Click;
            btnPreview.Click += BtnPreview_Click;
            btnSend.Click += BtnSend_Click;
            btnStop.Click += BtnStop_Click;
            btnClearCache.Click += BtnClearCache_Click;
            btnSettings.Click += BtnSettings_Click;
            btnAbout.Click += (s, e) => { using (var f = new AboutForm()) f.ShowDialog(this); };

            topPanel.Controls.AddRange(new Control[]
            {
                btnLoad, btnPreview, btnSend, btnStop, btnClearCache, btnSettings, btnAbout
            });

            // 2. 主题与邮件说明区
            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 132,
                BackColor = Color.FromArgb(241, 246, 245),
                Padding = new Padding(12, 10, 12, 8)
            };

            var lblSubj = new Label
            {
                Text = "主题：",
                Location = new Point(12, 12),
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold)
            };

            txtSubject = new TextBox
            {
                Location = new Point(65, 9),
                Width = 1070,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };

            var lblHead = new Label
            {
                Text = "正文前缀说明：",
                Location = new Point(12, 42),
                AutoSize = true
            };

            txtMailHead = new TextBox
            {
                Location = new Point(12, 64),
                Size = new Size(1123, 58),
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                ForeColor = Color.Red,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };

            // 默认上月工资条主题
            var now = DateTime.Now;
            var prev = now.AddMonths(-1);
            string defaultSubj = $"{prev.Year}年{prev.Month}月工资条";
            txtSubject.TextChanged += (s, e) =>
            {
                txtMailHead.Text =
                    $"感谢您对公司做出的贡献和努力，现向您发送{txtSubject.Text}明细：\r\n" +
                    "注：1、个人收入所得不得向他人泄露，亦不得询问本公司其他员工收入所得，违反此规定，依据《员工手册》相关规定处理。\r\n" +
                    "2、对工资清单有疑问的，自收到邮件起三个工作日内向人力资源部提出书面异议，我们会及时处理。如无异议，视为已认可公司及时足额支付劳动报酬等相关费用。";
            };
            txtSubject.Text = defaultSubj;

            headerPanel.Controls.AddRange(new Control[] { lblSubj, txtSubject, lblHead, txtMailHead });

            // 3. 底部状态栏
            var bottomPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 32,
                BackColor = Color.FromArgb(245, 246, 248),
                Padding = new Padding(10, 5, 10, 5)
            };

            lblStatus = new Label
            {
                Text = "就绪（纯本地离线运行，仅发送或测试时联网）",
                Dock = DockStyle.Left,
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleLeft
            };

            progressBar = new ProgressBar
            {
                Dock = DockStyle.Right,
                Width = 260,
                Minimum = 0,
                Maximum = 100
            };

            bottomPanel.Controls.Add(lblStatus);
            bottomPanel.Controls.Add(progressBar);

            // 4. 数据表格
            dgvSalary = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells
            };
            // 开启双缓冲避免刷新闪烁
            typeof(DataGridView).InvokeMember(
                "DoubleBuffered",
                BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.SetProperty,
                null, dgvSalary, new object[] { true });

            // 注意 Dock 添加顺序：先 Fill 再 Top/Bottom
            this.Controls.Add(dgvSalary);
            this.Controls.Add(headerPanel);
            this.Controls.Add(topPanel);
            this.Controls.Add(bottomPanel);
        }

        private Button CreateToolButton(string text, int left, Color backColor, Color? foreColor = null)
        {
            return new Button
            {
                Text = text,
                Location = new Point(left, 8),
                Size = new Size(text.Length > 6 ? 132 : 108, 34),
                BackColor = backColor,
                ForeColor = foreColor ?? Color.Black,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
        }

        private void LoadInitialData()
        {
            _smtpConfig = LocalStorage.LoadConfig();

            this.Shown += (s, e) =>
            {
                if (LocalStorage.CacheExists())
                {
                    var cached = LocalStorage.LoadCache();
                    if (cached != null && cached.Employees.Any(x => x.State != MailSendState.Success))
                    {
                        var res = MessageBox.Show(
                            "发现有上次未发送完毕的工资条缓存，是否继续处理？\n\n点击【是】恢复上次未发送数据；点击【否】清空并重新选择表格。",
                            "恢复提示",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question);

                        if (res == DialogResult.Yes)
                        {
                            // 仅保留未成功记录
                            cached.Employees = cached.Employees
                                .Where(x => x.State != MailSendState.Success)
                                .ToList();
                            _cacheData = cached;
                            SyncColumnsWithConfig();
                            RenderGrid();
                            return;
                        }
                        else
                        {
                            LocalStorage.ClearCache();
                        }
                    }
                    else
                    {
                        LocalStorage.ClearCache();
                    }
                }

                OpenExcelFile();
            };
        }

        private void BtnLoad_Click(object sender, EventArgs e)
        {
            OpenExcelFile();
        }

        private void OpenExcelFile()
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "请选择工资表格";
                ofd.Filter = "Excel 文件 (*.xlsx;*.xls)|*.xlsx;*.xls";
                if (ofd.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                try
                {
                    var data = ExcelService.ReadExcel(ofd.FileName);
                    if (data.Columns.Count == 0 || data.Employees.Count == 0)
                    {
                        MessageBox.Show("所选表格中没有读取到有效数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    _cacheData = data;
                    SyncColumnsWithConfig();
                    LocalStorage.SaveCache(_cacheData);
                    RenderGrid();
                    UpdateProgressLabel();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("读取 Excel 失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void SyncColumnsWithConfig()
        {
            if (_cacheData == null) return;
            var oldMap = _smtpConfig.Cells.ToDictionary(c => c.Name, c => c.Used);
            var newCells = new List<ColumnSetting>();
            foreach (var colName in _cacheData.Columns)
            {
                bool used = oldMap.ContainsKey(colName) ? oldMap[colName] : true;
                newCells.Add(new ColumnSetting { Name = colName, Used = used });
            }
            _smtpConfig.Cells = newCells;
            LocalStorage.SaveConfig(_smtpConfig);
        }

        private void RenderGrid()
        {
            dgvSalary.Columns.Clear();
            dgvSalary.Rows.Clear();

            if (_cacheData == null) return;

            dgvSalary.Columns.Add("colState", "状态");
            dgvSalary.Columns.Add("colMsg", "结果说明");

            var visibleCols = _smtpConfig.Cells.Where(c => c.Used).ToList();
            foreach (var col in visibleCols)
            {
                dgvSalary.Columns.Add("col_" + col.Name, col.Name);
            }

            foreach (var emp in _cacheData.Employees)
            {
                var rowValues = new List<object>
                {
                    FormatStateText(emp.State),
                    emp.StatusMessage
                };

                foreach (var col in visibleCols)
                {
                    rowValues.Add(emp.Fields.ContainsKey(col.Name) ? emp.Fields[col.Name] : string.Empty);
                }

                int rowIdx = dgvSalary.Rows.Add(rowValues.ToArray());
                dgvSalary.Rows[rowIdx].Tag = emp;
                ApplyRowStyle(dgvSalary.Rows[rowIdx], emp.State);
            }

            UpdateProgressLabel();
        }

        private string FormatStateText(MailSendState state)
        {
            switch (state)
            {
                case MailSendState.Waiting: return "等待中";
                case MailSendState.Running: return "发送中...";
                case MailSendState.Success: return "成功";
                case MailSendState.Warn: return "警告";
                case MailSendState.Error: return "失败";
                default: return "待发送";
            }
        }

        private void ApplyRowStyle(DataGridViewRow row, MailSendState state)
        {
            var cell = row.Cells[0];
            switch (state)
            {
                case MailSendState.Success:
                    cell.Style.ForeColor = Color.Green;
                    cell.Style.Font = new Font(dgvSalary.Font, FontStyle.Bold);
                    break;
                case MailSendState.Error:
                    cell.Style.ForeColor = Color.Crimson;
                    cell.Style.Font = new Font(dgvSalary.Font, FontStyle.Bold);
                    break;
                case MailSendState.Warn:
                    cell.Style.ForeColor = Color.DarkOrange;
                    cell.Style.Font = new Font(dgvSalary.Font, FontStyle.Bold);
                    break;
                case MailSendState.Running:
                    cell.Style.ForeColor = Color.DodgerBlue;
                    cell.Style.Font = new Font(dgvSalary.Font, FontStyle.Bold);
                    break;
                default:
                    cell.Style.ForeColor = Color.DimGray;
                    cell.Style.Font = dgvSalary.Font;
                    break;
            }
        }

        private bool ValidateConfigBeforeSend()
        {
            _smtpConfig = LocalStorage.LoadConfig();
            if (string.IsNullOrWhiteSpace(_smtpConfig.Host) ||
                string.IsNullOrWhiteSpace(_smtpConfig.User) ||
                string.IsNullOrWhiteSpace(_smtpConfig.Password))
            {
                MessageBox.Show("请先点击【设置】配置发件服务器、发信邮箱和邮箱密码/授权码。", "未配置邮箱", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            if (_cacheData == null || _cacheData.Employees.Count == 0)
            {
                MessageBox.Show("请先加载工资表数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            return true;
        }

        private async void BtnPreview_Click(object sender, EventArgs e)
        {
            if (!ValidateConfigBeforeSend()) return;

            var sample = _cacheData.Employees[0];
            SetSendingUiState(true);
            lblStatus.Text = "正在发送预览邮件到自己的邮箱 (" + _smtpConfig.User + ")...";

            try
            {
                await MailService.SendPreviewToSelfAsync(_smtpConfig, txtSubject.Text, txtMailHead.Text, sample);
                MessageBox.Show("预览邮件已发送至您的邮箱：\n" + _smtpConfig.User + "\n\n请登录邮箱确认表格格式无误后再群发。",
                    "试发成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("试发失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetSendingUiState(false);
                UpdateProgressLabel();
            }
        }

        private async void BtnSend_Click(object sender, EventArgs e)
        {
            if (!ValidateConfigBeforeSend()) return;

            var pending = _cacheData.Employees
                .Where(x => x.State != MailSendState.Success)
                .ToList();

            if (pending.Count == 0)
            {
                MessageBox.Show("当前表格所有记录都已发送成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                $"即将向 {pending.Count} 名员工发送工资条，每封间隔 {_smtpConfig.IntervalSeconds} 秒。\n\n确认开始发送吗？",
                "确认发送",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            foreach (var emp in pending)
            {
                emp.State = MailSendState.Waiting;
                emp.StatusMessage = "排队等待";
                UpdateGridRow(emp);
            }

            _cts = new CancellationTokenSource();
            SetSendingUiState(true);

            await MailService.SendBatchAsync(
                _smtpConfig,
                txtSubject.Text,
                txtMailHead.Text,
                pending,
                emp =>
                {
                    UpdateGridRow(emp);
                    LocalStorage.SaveCache(_cacheData);
                    UpdateProgressLabel();
                },
                _cts.Token);

            SetSendingUiState(false);

            int failCount = _cacheData.Employees.Count(x => x.State != MailSendState.Success);
            if (_cts.IsCancellationRequested)
            {
                MessageBox.Show($"发送已手动停止。剩余 {failCount} 条未发送，可随时点击【发送邮件】继续。", "已停止", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else if (failCount == 0)
            {
                LocalStorage.ClearCache();
                MessageBox.Show("全部发送成功！本地临时缓存已自动清空。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show($"本次发送结束，仍有 {failCount} 条未成功。\n可在表格【结果说明】中查看具体原因，处理后再次点击【发送邮件】即可只重发失败项。",
                    "部分失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void BtnStop_Click(object sender, EventArgs e)
        {
            if (_cts != null && !_cts.IsCancellationRequested)
            {
                _cts.Cancel();
                btnStop.Enabled = false;
                lblStatus.Text = "正在停止...";
            }
        }

        private void UpdateGridRow(EmployeeRecord emp)
        {
            foreach (DataGridViewRow row in dgvSalary.Rows)
            {
                if (ReferenceEquals(row.Tag, emp))
                {
                    row.Cells[0].Value = FormatStateText(emp.State);
                    row.Cells[1].Value = emp.StatusMessage;
                    ApplyRowStyle(row, emp.State);
                    if (emp.State == MailSendState.Running && row.Index >= 0)
                    {
                        dgvSalary.FirstDisplayedScrollingRowIndex = Math.Max(0, row.Index - 3);
                    }
                    break;
                }
            }
        }

        private void UpdateProgressLabel()
        {
            if (_cacheData == null || _cacheData.Employees.Count == 0)
            {
                lblStatus.Text = "就绪（纯本地离线运行，仅发送或测试时联网）";
                progressBar.Value = 0;
                return;
            }

            int total = _cacheData.Employees.Count;
            int success = _cacheData.Employees.Count(x => x.State == MailSendState.Success);
            int fail = _cacheData.Employees.Count(x => x.State == MailSendState.Error || x.State == MailSendState.Warn);
            int done = success + fail;

            lblStatus.Text = $"总计: {total} 条 | 成功: {success} | 失败/警告: {fail} | 待发: {total - done}";
            progressBar.Value = Math.Min(100, (int)Math.Round(done * 100.0 / total));
        }

        private void SetSendingUiState(bool sending)
        {
            _isSending = sending;
            btnLoad.Enabled = !sending;
            btnPreview.Enabled = !sending;
            btnSend.Visible = !sending;
            btnStop.Visible = sending;
            btnStop.Enabled = sending;
            btnClearCache.Visible = !sending;
            btnSettings.Enabled = !sending;
            txtSubject.ReadOnly = sending;
            txtMailHead.ReadOnly = sending;
        }

        private void BtnClearCache_Click(object sender, EventArgs e)
        {
            if (_isSending) return;
            LocalStorage.ClearCache();
            _cacheData = null;
            dgvSalary.Columns.Clear();
            dgvSalary.Rows.Clear();
            UpdateProgressLabel();
            MessageBox.Show("本地工资缓存已清空。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void BtnSettings_Click(object sender, EventArgs e)
        {
            using (var form = new SettingsForm(_smtpConfig))
            {
                if (form.ShowDialog(this) == DialogResult.OK)
                {
                    _smtpConfig = LocalStorage.LoadConfig();
                    RenderGrid();
                }
            }
        }
    }
}
