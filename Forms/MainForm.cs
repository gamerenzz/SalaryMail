using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using SalaryMail.Models;
using SalaryMail.Services;
using SalaryMail.Utils;

namespace SalaryMail.Forms
{
    public class MainForm : Form
    {
        // ---- 工具栏 ----
        private Button btnLoad;
        private Button btnPreview;
        private Button btnSend;
        private Button btnStop;
        private Button btnClearCache;
        private Button btnExport;
        private Button btnLog;
        private Button btnSettings;
        private Button btnAbout;

        // ---- 内容区 ----
        private TextBox txtSubject;
        private TextBox txtMailHead;
        private DataGridView dgvSalary;
        private Label lblEmpty;
        private Label lblStatus;
        private ProgressBar progressBar;
        private Label lblSource;

        // ---- 状态 ----
        private SmtpConfig _config;
        private CacheData _cache;
        private CancellationTokenSource _cts;
        private bool _isSending;
        private bool _updatingHead;
        private bool _previewPassed;
        private readonly System.Diagnostics.Stopwatch _cacheSaveWatch = System.Diagnostics.Stopwatch.StartNew();
        private readonly Dictionary<EmployeeRecord, DataGridViewRow> _rowMap =
            new Dictionary<EmployeeRecord, DataGridViewRow>();

        public MainForm()
        {
            InitializeUI();
            this.Shown += MainForm_Shown;
        }

        // =====================================================================
        // 界面
        // =====================================================================

        private void InitializeUI()
        {
            this.Text = "工资表邮件群发工具（单机离线版） v" + Application.ProductVersion;
            this.Size = new Size(1200, 760);
            this.MinimumSize = new Size(980, 620);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);
            try { this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            // ---------- 1. 顶部工具栏（FlowLayoutPanel：自动布局，DPI 缩放不会错位） ----------
            var topPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 56,
                BackColor = Color.FromArgb(245, 246, 248),
                Padding = new Padding(8, 10, 8, 8),
                WrapContents = false,
                AutoScroll = true
            };

            btnLoad = CreateToolButton("加载数据表", Color.White);
            btnPreview = CreateToolButton("试发预览(给自己)", Color.White);
            btnSend = CreateToolButton("发送邮件", Color.FromArgb(37, 117, 230), Color.White);
            btnStop = CreateToolButton("停止发送", Color.FromArgb(220, 53, 69), Color.White);
            btnStop.Visible = false;
            btnClearCache = CreateToolButton("清空缓存", Color.White);
            btnExport = CreateToolButton("导出结果", Color.White);
            btnLog = CreateToolButton("日志", Color.White);
            btnSettings = CreateToolButton("设置", Color.White);
            btnAbout = CreateToolButton("关于", Color.White);

            btnLoad.Click += BtnLoad_Click;
            btnPreview.Click += BtnPreview_Click;
            btnSend.Click += BtnSend_Click;
            btnStop.Click += BtnStop_Click;
            btnClearCache.Click += BtnClearCache_Click;
            btnExport.Click += BtnExport_Click;
            btnLog.Click += (s, e) => LogHelper.OpenLogFolder();
            btnSettings.Click += BtnSettings_Click;
            btnAbout.Click += (s, e) => { using (var f = new AboutForm()) f.ShowDialog(this); };

            topPanel.Controls.AddRange(new Control[]
            {
                btnLoad, btnPreview, btnSend, btnStop, btnClearCache, btnExport, btnLog, btnSettings, btnAbout
            });

            // ---------- 2. 主题 + 正文说明（TableLayoutPanel：随窗口缩放） ----------
            var headerLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 3,
                Padding = new Padding(12, 8, 12, 8),
                BackColor = Color.FromArgb(241, 246, 245)
            };
            headerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96));
            headerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            headerLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            headerLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            headerLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var lblSubj = new Label
            {
                Text = "主题：",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold)
            };

            txtSubject = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 4) };
            txtSubject.TextChanged += TxtSubject_TextChanged;

            var lblHead = new Label
            {
                Text = "正文说明：",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };

            txtMailHead = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                ForeColor = Color.Red,
                Margin = new Padding(0, 2, 0, 0)
            };

            headerLayout.Controls.Add(lblSubj, 0, 0);
            headerLayout.Controls.Add(txtSubject, 1, 0);
            headerLayout.Controls.Add(lblHead, 0, 1);
            headerLayout.Controls.Add(txtMailHead, 0, 2);
            headerLayout.SetColumnSpan(txtMailHead, 2);

            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 152,
                BackColor = Color.FromArgb(241, 246, 245)
            };
            headerPanel.Controls.Add(headerLayout);

            // ---------- 3. 底部状态栏 ----------
            var bottomPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 36,
                BackColor = Color.FromArgb(245, 246, 248),
                Padding = new Padding(10, 6, 10, 6)
            };

            lblStatus = new Label
            {
                Text = "就绪（纯本地离线运行，仅在测试连接或发信时联网）",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };

            progressBar = new ProgressBar
            {
                Dock = DockStyle.Right,
                Width = 260,
                Minimum = 0,
                Maximum = 100
            };

            lblSource = new Label
            {
                Dock = DockStyle.Right,
                Width = 320,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Color.DimGray,
                AutoEllipsis = true,
                Text = "未加载数据"
            };

            bottomPanel.Controls.Add(lblStatus);
            bottomPanel.Controls.Add(progressBar);
            bottomPanel.Controls.Add(lblSource);

            // ---------- 4. 数据表格 ----------
            dgvSalary = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = 32,
                EnableHeadersVisualStyles = false
            };
            dgvSalary.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(238, 242, 247);
            dgvSalary.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            dgvSalary.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(250, 250, 252);
            dgvSalary.CellDoubleClick += DgvSalary_CellDoubleClick;

            // 双缓冲，避免刷新闪烁
            try
            {
                typeof(DataGridView).GetProperty("DoubleBuffered",
                    System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                    .SetValue(dgvSalary, true, null);
            }
            catch { }

            lblEmpty = new Label
            {
                Dock = DockStyle.Fill,
                Text = "尚未加载数据\n\n点击左上角【加载数据表】选择 Excel 文件",
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.Gray,
                Font = new Font("Microsoft YaHei UI", 12f),
                BackColor = Color.White
            };

            var gridHost = new Panel { Dock = DockStyle.Fill };
            gridHost.Controls.Add(dgvSalary);
            gridHost.Controls.Add(lblEmpty);

            // Dock 添加顺序：先 Fill，再 Top/Bottom
            this.Controls.Add(gridHost);
            this.Controls.Add(headerPanel);
            this.Controls.Add(topPanel);
            this.Controls.Add(bottomPanel);

            ApplyDefaultSubject();
        }

        private Button CreateToolButton(string text, Color backColor, Color? foreColor = null)
        {
            var btn = new Button
            {
                Text = text,
                Size = new Size(text.Length > 6 ? 132 : 96, 34),
                BackColor = backColor,
                ForeColor = foreColor ?? Color.Black,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 8, 0),
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderColor = Color.FromArgb(200, 205, 212);
            return btn;
        }

        // =====================================================================
        // 启动流程  ——  核心改动：启动时绝不弹文件选择框
        // =====================================================================

        private void MainForm_Shown(object sender, EventArgs e)
        {
            LoadConfigSafe();
            ApplyDefaultSubject();

            // 只有"上次没发完"时才提示恢复；恢复不需要重新选文件
            if (LocalStorage.CacheExists())
            {
                var cached = LocalStorage.LoadCache();
                if (cached != null && cached.Employees.Count > 0 &&
                    cached.Employees.Any(x => x.State != MailSendState.Success))
                {
                    var res = MessageBox.Show(
                        "发现上次未发送完毕的任务：" + Environment.NewLine +
                        "  文件：" + Path.GetFileName(cached.SourceFile ?? string.Empty) + Environment.NewLine +
                        "  工作表：" + cached.SheetName + Environment.NewLine +
                        "  剩余：" + cached.Employees.Count(x => x.State != MailSendState.Success) + " 条" + Environment.NewLine + Environment.NewLine +
                        "是否继续处理这批数据？" + Environment.NewLine +
                        "【是】恢复上次数据继续发送；【否】丢弃缓存，稍后手动加载表格。",
                        "恢复上次任务", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                    if (res == DialogResult.Yes)
                    {
                        _cache = cached;
                        if (!string.IsNullOrEmpty(cached.Subject)) txtSubject.Text = cached.Subject;
                        if (!string.IsNullOrEmpty(cached.MailHead))
                        {
                            _updatingHead = true;
                            txtMailHead.Text = cached.MailHead;
                            _updatingHead = false;
                        }
                        SyncColumnsWithConfig();
                        RenderGrid();
                        UpdateStatus();
                        SetStatus("已恢复上次任务，可直接点击【发送邮件】继续。");
                        return;
                    }

                    LocalStorage.ClearCache();
                }
                else
                {
                    LocalStorage.ClearCache();
                }
            }

            // 关键：这里不再调用 OpenExcelFile()
            ShowEmptyState();
            SetStatus("就绪。点击【加载数据表】选择 Excel 文件后即可开始。");
        }

        private void LoadConfigSafe()
        {
            _config = LocalStorage.LoadConfig();
            if (_config.PasswordDecryptFailed)
            {
                MessageBox.Show(
                    "检测到保存的邮箱授权码无法解密（通常是换了 Windows 账号或换了电脑）。" + Environment.NewLine +
                    "请重新打开【设置】填写一次授权码。",
                    "需要重新填写授权码", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ApplyDefaultSubject()
        {
            string tpl = (_config == null || string.IsNullOrWhiteSpace(_config.SubjectTemplate))
                ? "{yyyy}年{M}月工资条"
                : _config.SubjectTemplate;

            var prev = DateTime.Now.AddMonths(-1);
            string subject = tpl
                .Replace("{yyyy}", prev.Year.ToString(CultureInfo.InvariantCulture))
                .Replace("{yy}", prev.Year.ToString("00", CultureInfo.InvariantCulture))
                .Replace("{M}", prev.Month.ToString(CultureInfo.InvariantCulture))
                .Replace("{MM}", prev.Month.ToString("00", CultureInfo.InvariantCulture))
                .Replace("{d}", prev.Day.ToString(CultureInfo.InvariantCulture))
                .Replace("{dd}", prev.Day.ToString("00", CultureInfo.InvariantCulture));

            if (string.IsNullOrWhiteSpace(txtSubject.Text)) txtSubject.Text = subject;
        }

        private void TxtSubject_TextChanged(object sender, EventArgs e)
        {
            _previewPassed = false;   // 主题改了，之前的预览作废

            // 只有正文仍是"上一次自动生成的内容"时才联动，避免覆盖用户手改的文字
            // 用户手动改过正文后就不再自动覆盖
            if (_updatingHead) return;
            if (!string.IsNullOrEmpty(txtMailHead.Text) && !txtMailHead.Text.StartsWith("感谢您对公司")) return;

            string head =
                "感谢您对公司做出的贡献和努力，现向您发送" + txtSubject.Text + "明细：" + Environment.NewLine +
                "注：1、个人收入所得不得向他人泄露，亦不得询问本公司其他员工收入所得，违反此规定，依据《员工手册》相关规定处理。" + Environment.NewLine +
                "2、对工资清单有疑问的，自收到邮件起三个工作日内向人力资源部提出书面异议，我们会及时处理。如无异议，视为已认可公司及时足额支付劳动报酬等相关费用。";

            _updatingHead = true;
            txtMailHead.Text = head;
            _updatingHead = false;
        }

        // =====================================================================
        // 加载数据表  ——  只有点了按钮才会走这里
        // =====================================================================

        private void BtnLoad_Click(object sender, EventArgs e)
        {
            if (_isSending) return;
            OpenExcelFile();
        }

        private void OpenExcelFile()
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "请选择工资表格";
                ofd.Filter = "Excel 文件 (*.xlsx;*.xls;*.xlsm;*.csv)|*.xlsx;*.xls;*.xlsm;*.csv|所有文件 (*.*)|*.*";
                if (ofd.ShowDialog(this) != DialogResult.OK) return;

                Cursor = Cursors.WaitCursor;
                try
                {
                    // 1) 多工作表时让用户选择
                    List<ExcelSheetInfo> sheets = null;
                    try { sheets = ExcelService.ListSheets(ofd.FileName); }
                    catch (Exception ex) { LogHelper.Warn("读取工作表列表失败", ex); }

                    int sheetIndex = -1;
                    if (sheets != null && sheets.Count > 1)
                    {
                        using (var sel = new SheetSelectForm(sheets, _config.LastSheetIndex))
                        {
                            if (sel.ShowDialog(this) != DialogResult.OK) return;
                            sheetIndex = sel.SelectedIndex;
                            _config.LastSheetIndex = sheetIndex;
                            LocalStorage.SaveConfig(_config);
                        }
                    }

                    // 2) 读取数据
                    var result = ExcelService.ReadExcel(ofd.FileName, sheetIndex);
                    var data = result.Data;

                    if (data == null || data.Columns.Count == 0 || data.Employees.Count == 0)
                    {
                        MessageBox.Show(
                            "所选工作表中没有读取到有效数据。" + Environment.NewLine +
                            "请确认：表头行至少包含两列（如 姓名 / 邮箱），且下方有数据行。",
                            "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // 3) 覆盖前确认
                    if (_cache != null && _cache.Employees.Count > 0)
                    {
                        int unsent = _cache.Employees.Count(x => x.State != MailSendState.Success);
                        if (unsent > 0)
                        {
                            var ok = MessageBox.Show(
                                "当前列表还有 " + unsent + " 条未发送记录，加载新表格会覆盖它们。" + Environment.NewLine + "确定继续吗？",
                                "确认覆盖", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                            if (ok != DialogResult.Yes) return;
                        }
                    }

                    _cache = data;
                    SyncColumnsWithConfig();
                    LocalStorage.SaveCache(_cache);
                    RenderGrid();
                    UpdateStatus();

                    // 4) 列校验提示
                    ValidateColumns(data);

                    if (result.Warnings.Count > 0)
                    {
                        SetStatus("已加载 " + data.Employees.Count + " 条。提示：" + string.Join(" ", result.Warnings.ToArray()));
                    }
                }
                catch (IOException ex)
                {
                    MessageBox.Show("读取失败（文件可能被其他程序独占）：" + ex.Message,
                        "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch (Exception ex)
                {
                    LogHelper.Error("读取 Excel 失败", ex);
                    MessageBox.Show("读取 Excel 失败：" + ex.Message + Environment.NewLine + Environment.NewLine +
                        "日志：" + LogHelper.LogDir, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    Cursor = Cursors.Default;
                }
            }
        }

        private void ValidateColumns(CacheData data)
        {
            var missing = new List<string>();
            if (!data.Columns.Contains(_config.EmailColumn)) missing.Add(_config.EmailColumn);
            if (!string.IsNullOrWhiteSpace(_config.NameColumn) && !data.Columns.Contains(_config.NameColumn))
                missing.Add(_config.NameColumn);

            if (missing.Count > 0)
            {
                MessageBox.Show(
                    "表格中缺少必需的列：" + string.Join("、", missing.ToArray()) + Environment.NewLine + Environment.NewLine +
                    "已识别的列：" + string.Join("、", data.Columns.ToArray()) + Environment.NewLine + Environment.NewLine +
                    "请到【设置】里指定正确的【收件人列】名称，或修改表格表头。",
                    "列不匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void SyncColumnsWithConfig()
        {
            if (_cache == null) return;

            var oldMap = new Dictionary<string, ColumnSetting>(StringComparer.OrdinalIgnoreCase);
            foreach (var c in _config.Cells)
            {
                if (!string.IsNullOrEmpty(c.Name) && !oldMap.ContainsKey(c.Name)) oldMap[c.Name] = c;
            }

            var newCells = new List<ColumnSetting>();
            foreach (string colName in _cache.Columns)
            {
                ColumnSetting old;
                newCells.Add(new ColumnSetting
                {
                    Name = colName,
                    Used = oldMap.TryGetValue(colName, out old) ? old.Used : true,
                    IsRecipient = oldMap.ContainsKey(colName) && oldMap[colName].IsRecipient
                });
            }
            _config.Cells = newCells;
            LocalStorage.SaveConfig(_config);
        }

        // =====================================================================
        // 表格渲染
        // =====================================================================

        private void ShowEmptyState()
        {
            _rowMap.Clear();
            dgvSalary.Columns.Clear();
            dgvSalary.Rows.Clear();
            dgvSalary.Visible = false;
            lblEmpty.Visible = true;
            progressBar.Value = 0;
            lblSource.Text = "未加载数据";
        }

        private void RenderGrid()
        {
            dgvSalary.SuspendLayout();
            try
            {
                _rowMap.Clear();
                dgvSalary.Columns.Clear();
                dgvSalary.Rows.Clear();

                if (_cache == null || _cache.Employees.Count == 0)
                {
                    ShowEmptyState();
                    return;
                }

                dgvSalary.Visible = true;
                lblEmpty.Visible = false;

                var colState = new DataGridViewTextBoxColumn
                {
                    Name = "colState",
                    HeaderText = "状态",
                    Width = 76,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
                var colMsg = new DataGridViewTextBoxColumn
                {
                    Name = "colMsg",
                    HeaderText = "结果说明",
                    Width = 220,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
                dgvSalary.Columns.Add(colState);
                dgvSalary.Columns.Add(colMsg);

                var visibleCols = _config.Cells.Where(c => c.Used).ToList();
                foreach (var col in visibleCols)
                {
                    dgvSalary.Columns.Add(new DataGridViewTextBoxColumn
                    {
                        Name = "col_" + col.Name,
                        HeaderText = col.Name,
                        Width = GuessColumnWidth(col.Name),
                        SortMode = DataGridViewColumnSortMode.NotSortable
                    });
                }

                dgvSalary.Rows.Add(_cache.Employees.Count);

                int idx = 0;
                foreach (var emp in _cache.Employees)
                {
                    var row = dgvSalary.Rows[idx++];
                    row.Tag = emp;
                    _rowMap[emp] = row;

                    row.Cells[0].Value = FormatStateText(emp.State);
                    row.Cells[1].Value = emp.StatusMessage;

                    for (int c = 0; c < visibleCols.Count; c++)
                    {
                        string v;
                        row.Cells[c + 2].Value = emp.Fields.TryGetValue(visibleCols[c].Name, out v) ? v : string.Empty;
                    }

                    ApplyRowStyle(row, emp.State);
                }

                lblSource.Text = Path.GetFileName(_cache.SourceFile ?? string.Empty) +
                                 (string.IsNullOrEmpty(_cache.SheetName) ? string.Empty : " / " + _cache.SheetName) +
                                 "（" + _cache.Employees.Count + " 条）";
            }
            finally
            {
                dgvSalary.ResumeLayout();
            }

            UpdateStatus();
        }

        private static int GuessColumnWidth(string name)
        {
            if (string.IsNullOrEmpty(name)) return 90;
            if (name.Contains("邮箱") || name.Contains("邮件")) return 200;
            if (name.Contains("部门") || name.Contains("姓名")) return 100;
            if (name.Contains("说明") || name.Contains("备注")) return 180;
            return Math.Max(80, Math.Min(160, name.Length * 22));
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

        /// <summary>O(1) 更新单行（原版每次都遍历全部行，数据一多就卡）。</summary>
        private void UpdateGridRow(EmployeeRecord emp, bool scrollTo = false)
        {
            DataGridViewRow row;
            if (!_rowMap.TryGetValue(emp, out row)) return;

            row.Cells[0].Value = FormatStateText(emp.State);
            row.Cells[1].Value = emp.StatusMessage;
            ApplyRowStyle(row, emp.State);

            if (scrollTo && row.Index >= 0)
            {
                try
                {
                    if (dgvSalary.FirstDisplayedScrollingRowIndex != row.Index)
                    {
                        dgvSalary.FirstDisplayedScrollingRowIndex = Math.Max(0, row.Index - 3);
                    }
                }
                catch (InvalidOperationException)
                {
                    // 行被过滤/隐藏时忽略滚动失败
                }
            }
        }

        private void DgvSalary_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= dgvSalary.Rows.Count) return;
            var emp = dgvSalary.Rows[e.RowIndex].Tag as EmployeeRecord;
            if (emp == null) return;

            var sb = new StringBuilder();
            sb.AppendLine("状态：" + FormatStateText(emp.State));
            sb.AppendLine("说明：" + emp.StatusMessage);
            if (emp.RetryCount > 0) sb.AppendLine("重试：" + emp.RetryCount + " 次");
            if (!string.IsNullOrEmpty(emp.SentAt)) sb.AppendLine("发送时间：" + emp.SentAt);
            sb.AppendLine(new string('-', 30));
            foreach (var kv in emp.Fields)
            {
                sb.AppendLine(kv.Key + "：" + kv.Value);
            }

            MessageBox.Show(sb.ToString(), "明细 - 第 " + (emp.Index + 1) + " 行",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // =====================================================================
        // 试发预览
        // =====================================================================

        private async void BtnPreview_Click(object sender, EventArgs e)
        {
            if (_isSending) return;
            if (!ValidateBeforeSend()) return;

            var sample = PickPreviewSample();
            if (sample == null)
            {
                MessageBox.Show("请先加载数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SetSendingUiState(true);
            SetStatus("正在发送预览邮件到 " + _config.User + " ...");

            try
            {
                using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(60)))
                {
                    await MailService.SendPreviewToSelfAsync(_config, txtSubject.Text, txtMailHead.Text, sample, cts.Token);
                }
                MessageBox.Show(
                    "预览邮件已发送至：" + _config.User + Environment.NewLine + Environment.NewLine +
                    "请到邮箱确认表格样式、列顺序无误后再群发。",
                    "试发成功", MessageBoxButtons.OK, MessageBoxIcon.Information);

                _previewPassed = true;   // 本次内容已预览通过
            }
            catch (Exception ex)
            {
                _previewPassed = false;
                LogHelper.Error("预览发送失败", ex);
                MessageBox.Show("试发失败：" + MailService.Describe(ex), "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetSendingUiState(false);
                UpdateStatus();
            }
        }

        /// <summary>预览用第一条"还没发成功"的记录，避免永远预览同一个已发送样本。</summary>
        private EmployeeRecord PickPreviewSample()
        {
            if (_cache == null || _cache.Employees.Count == 0) return null;
            var pending = _cache.Employees.FirstOrDefault(x => x.State != MailSendState.Success);
            return pending ?? _cache.Employees[0];
        }

        // =====================================================================
        // 批量发送
        // =====================================================================

        private async void BtnSend_Click(object sender, EventArgs e)
        {
            if (_isSending) return;
            if (!ValidateBeforeSend()) return;

            // 强制预览：设置里开了就必须先成功试发一次
            if (_config.PreviewBeforeSend && !_previewPassed)
            {
                MessageBox.Show(
                    "当前设置要求：群发前必须先成功试发一次预览。" + Environment.NewLine + Environment.NewLine +
                    "请先点击【试发预览(给自己)】，确认表格样式无误后再群发。",
                    "需要先预览", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var pending = _cache.Employees.Where(x => x.State != MailSendState.Success).ToList();
            if (pending.Count == 0)
            {
                MessageBox.Show("当前表格所有记录都已发送成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 预检：统计无效邮箱，让用户提前知道
            int noEmail = 0, badEmail = 0;
            foreach (var emp in pending)
            {
                string mail;
                emp.Fields.TryGetValue(_config.EmailColumn, out mail);
                mail = (mail ?? string.Empty).Trim();
                if (mail.Length == 0) noEmail++;
                else if (!Validator.IsValidEmail(mail)) badEmail++;
            }

            var sb = new StringBuilder();
            sb.AppendLine("即将向 " + (pending.Count - noEmail - badEmail) + " 名员工发送工资条。");
            sb.AppendLine("  每封间隔：" + _config.IntervalSeconds + " 秒");
            if (_config.RetryTimes > 0) sb.AppendLine("  失败重试：" + _config.RetryTimes + " 次");
            if (_config.BatchSize > 0) sb.AppendLine("  分批发送：每 " + _config.BatchSize + " 封暂停 " + _config.BatchPauseSeconds + " 秒");
            if (_config.DailyQuota > 0) sb.AppendLine("  今日已发：" + DailyQuota.TodayCount + " / " + _config.DailyQuota);
            if (noEmail > 0) sb.AppendLine("  ⚠ 缺少邮箱：" + noEmail + " 条（将跳过）");
            if (badEmail > 0) sb.AppendLine("  ⚠ 邮箱格式错误：" + badEmail + " 条（将跳过）");
            sb.AppendLine();
            sb.AppendLine("确认开始发送吗？");

            if (MessageBox.Show(sb.ToString(), "确认发送", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            foreach (var emp in pending)
            {
                if (emp.State == MailSendState.Error || emp.State == MailSendState.Warn)
                {
                    emp.State = MailSendState.None;
                    emp.StatusMessage = string.Empty;
                }
                else
                {
                    emp.State = MailSendState.Waiting;
                    emp.StatusMessage = "排队等待";
                }
                UpdateGridRow(emp);
            }

            _cts = new CancellationTokenSource();
            SetSendingUiState(true);
            SetStatus("开始发送...");

            // Progress<T> 在 UI 线程创建，回调自动回到 UI 线程
            var progress = new Progress<SendProgress>(OnSendProgress);

            try
            {
                await SendOrchestrator.RunAsync(
                    _config, txtSubject.Text, txtMailHead.Text,
                    pending, progress, _cts.Token);
            }
            catch (Exception ex)
            {
                LogHelper.Error("批量发送异常", ex);
                MessageBox.Show("发送过程中出现异常：" + MailService.Describe(ex),
                    "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                LocalStorage.SaveCache(_cache);
                SetSendingUiState(false);
                UpdateStatus();
            }

            bool canceled = _cts.IsCancellationRequested;
            _cts.Dispose();
            _cts = null;

            int remaining = _cache.Employees.Count(x => x.State != MailSendState.Success);
            if (canceled)
            {
                MessageBox.Show("发送已停止。剩余 " + remaining + " 条未发送，可随时点击【发送邮件】继续。",
                    "已停止", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else if (remaining == 0)
            {
                LocalStorage.ClearCache();
                MessageBox.Show("全部发送成功！本地临时缓存已自动清空。" + Environment.NewLine +
                    "可在【导出结果】中保存本次发送记录。",
                    "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("本次发送结束，仍有 " + remaining + " 条未成功。" + Environment.NewLine +
                    "双击表格行可查看原因，处理后再次点击【发送邮件】只会重发失败项。",
                    "部分失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnSendProgress(SendProgress p)
        {
            if (p.Employee != null)
            {
                UpdateGridRow(p.Employee, p.Employee.State == MailSendState.Running);
            }

            if (p.Total > 0)
            {
                progressBar.Value = Math.Min(100, (int)Math.Round(p.Done * 100.0 / p.Total));
            }

            if (!string.IsNullOrEmpty(p.Message))
            {
                SetStatus(p.Message + "   [成功 " + p.Success + " / 失败 " + p.Failed + " / 剩余 " + p.Pending + "]");
            }

            // 限流落盘：最多每 1.5 秒写一次，既能扛住崩溃，又不会让 UI 卡顿
            if (p.Employee != null && (_cacheSaveWatch.ElapsedMilliseconds > 1500 || p.Finished))
            {
                LocalStorage.SaveCache(_cache);
                _cacheSaveWatch.Restart();
            }
        }

        private void BtnStop_Click(object sender, EventArgs e)
        {
            if (_cts != null && !_cts.IsCancellationRequested)
            {
                _cts.Cancel();
                btnStop.Enabled = false;
                SetStatus("正在停止...（当前邮件发送完成后停止）");
            }
        }

        // =====================================================================
        // 导出 / 缓存 / 设置
        // =====================================================================

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (_cache == null || _cache.Employees.Count == 0)
            {
                MessageBox.Show("当前没有可导出的数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (var sfd = new SaveFileDialog())
            {
                sfd.Title = "导出发送结果";
                sfd.Filter = "CSV 文件 (*.csv)|*.csv";
                sfd.FileName = "发送结果_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv";
                if (sfd.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    var visibleCols = _config.Cells.Where(c => c.Used).ToList();
                    var sb = new StringBuilder();
                    sb.Append("状态,结果说明,重试次数,发送时间");
                    foreach (var c in visibleCols) sb.Append(',').Append(Csv(c.Name));
                    sb.AppendLine();

                    foreach (var emp in _cache.Employees)
                    {
                        sb.Append(Csv(FormatStateText(emp.State))).Append(',')
                          .Append(Csv(emp.StatusMessage)).Append(',')
                          .Append(emp.RetryCount).Append(',')
                          .Append(Csv(emp.SentAt));
                        foreach (var c in visibleCols)
                        {
                            string v;
                            emp.Fields.TryGetValue(c.Name, out v);
                            sb.Append(',').Append(Csv(v));
                        }
                        sb.AppendLine();
                    }

                    // 带 BOM，Excel 直接双击打开不乱码
                    File.WriteAllText(sfd.FileName, sb.ToString(), new UTF8Encoding(true));
                    MessageBox.Show("已导出：" + sfd.FileName, "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    LogHelper.Error("导出失败", ex);
                    MessageBox.Show("导出失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private static string Csv(string value)
        {
            if (value == null) return "\"\"";
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        private void BtnClearCache_Click(object sender, EventArgs e)
        {
            if (_isSending) return;
            if (_cache != null && _cache.Employees.Count > 0)
            {
                if (MessageBox.Show("确定清空当前列表和本地缓存吗？", "确认",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            }

            LocalStorage.ClearCache();
            _cache = null;
            ShowEmptyState();
            SetStatus("已清空。点击【加载数据表】重新选择文件。");
        }

        private void BtnSettings_Click(object sender, EventArgs e)
        {
            if (_isSending) return;
            using (var form = new SettingsForm(_config))
            {
                if (form.ShowDialog(this) == DialogResult.OK)
                {
                    _config = LocalStorage.LoadConfig();
                    if (_cache != null) RenderGrid();
                }
            }
        }

        // =====================================================================
        // 公共
        // =====================================================================

        private bool ValidateBeforeSend()
        {
            _config = LocalStorage.LoadConfig();

            if (string.IsNullOrWhiteSpace(_config.Host) ||
                string.IsNullOrWhiteSpace(_config.User) ||
                string.IsNullOrWhiteSpace(_config.Password))
            {
                MessageBox.Show("请先点击【设置】配置发件服务器、发信邮箱和邮箱密码/授权码。",
                    "未配置邮箱", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (_cache == null || _cache.Employees.Count == 0)
            {
                MessageBox.Show("请先点击【加载数据表】选择 Excel 文件。",
                    "未加载数据", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }

            if (!_cache.Columns.Contains(_config.EmailColumn))
            {
                MessageBox.Show("表格中找不到收件人列【" + _config.EmailColumn + "】。" + Environment.NewLine +
                    "请到【设置】里指定正确的列名。",
                    "列不匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            return true;
        }

        private void SetSendingUiState(bool sending)
        {
            _isSending = sending;
            btnLoad.Enabled = !sending;
            btnPreview.Enabled = !sending;
            btnSend.Visible = !sending;
            btnStop.Visible = sending;
            btnStop.Enabled = sending;
            btnClearCache.Enabled = !sending;
            btnSettings.Enabled = !sending;
            txtSubject.ReadOnly = sending;
            txtMailHead.ReadOnly = sending;
            dgvSalary.Enabled = !sending;
        }

        private void SetStatus(string text)
        {
            lblStatus.Text = text;
        }

        private void UpdateStatus()
        {
            if (_cache == null || _cache.Employees.Count == 0)
            {
                progressBar.Value = 0;
                return;
            }

            int total = _cache.Employees.Count;
            int success = _cache.Employees.Count(x => x.State == MailSendState.Success);
            int fail = _cache.Employees.Count(x => x.State == MailSendState.Error || x.State == MailSendState.Warn);
            int done = success + fail;

            SetStatus("总计: " + total + " 条 | 成功: " + success + " | 失败/警告: " + fail + " | 待发: " + (total - done));
            progressBar.Value = Math.Min(100, total == 0 ? 0 : (int)Math.Round(done * 100.0 / total));
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (_isSending)
            {
                var res = MessageBox.Show("正在发送中，确定要退出吗？" + Environment.NewLine +
                        "退出后本次发送会中断，已发送记录会保留，下次可继续。",
                    "确认退出", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (res != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }

                if (_cts != null) _cts.Cancel();
                LocalStorage.SaveCache(_cache);
            }

            base.OnFormClosing(e);
        }
    }
}
