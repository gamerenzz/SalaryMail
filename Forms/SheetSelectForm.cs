using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using SalaryMail.Services;

namespace SalaryMail.Forms
{
    /// <summary>
    /// 工作簿包含多个工作表时，让用户明确选择从哪一个取数。
    /// 原版固定读第一个 sheet，遇到"封面/说明"页在前的表格就会读不到数据。
    /// </summary>
    public class SheetSelectForm : Form
    {
        private readonly ListBox _list;

        public int SelectedIndex { get; private set; }

        public SheetSelectForm(List<ExcelSheetInfo> sheets, int preferredIndex)
        {
            SelectedIndex = -1;

            this.Text = "选择工作表";
            this.Size = new Size(400, 400);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);

            var lbl = new Label
            {
                Text = "该文件包含多个工作表，请选择要发送的工资表：",
                Location = new Point(16, 14),
                AutoSize = true
            };

            _list = new ListBox
            {
                Location = new Point(16, 44),
                Size = new Size(352, 250),
                Font = new Font("Microsoft YaHei UI", 10f)
            };

            foreach (var s in sheets)
            {
                _list.Items.Add(s.Name);
            }

            if (preferredIndex >= 0 && preferredIndex < _list.Items.Count)
            {
                _list.SelectedIndex = preferredIndex;
            }
            else if (_list.Items.Count > 0)
            {
                _list.SelectedIndex = 0;
            }

            var btnOk = new Button
            {
                Text = "确定",
                Location = new Point(166, 308),
                Size = new Size(100, 34),
                BackColor = Color.FromArgb(37, 117, 230),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnOk.Click += (s, e) =>
            {
                if (_list.SelectedIndex < 0)
                {
                    MessageBox.Show("请先选择一个工作表。", "提示",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                SelectedIndex = _list.SelectedIndex;
                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            var btnCancel = new Button
            {
                Text = "取消",
                Location = new Point(274, 308),
                Size = new Size(94, 34)
            };
            btnCancel.Click += (s, e) => { this.DialogResult = DialogResult.Cancel; this.Close(); };

            _list.DoubleClick += (s, e) => btnOk.PerformClick();

            this.Controls.AddRange(new Control[] { lbl, _list, btnOk, btnCancel });
            this.AcceptButton = btnOk;
            this.CancelButton = btnCancel;
        }
    }
}
