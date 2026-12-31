using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace BondTradeFiller
{
    public class RulesEditorForm : Form
    {
        private readonly float _dpiScale;
        private List<DispatchRule> _rules;
        private readonly Action<List<DispatchRule>> _onSaved;
        private ListView _listView;

        public RulesEditorForm(List<DispatchRule> rules, Action<List<DispatchRule>> onSaved, float dpiScale)
        {
            _dpiScale = dpiScale < 1.0f ? 1.0f : dpiScale;
            _rules = rules.Select(r => r.Clone()).ToList();
            _onSaved = onSaved;

            BuildUI();
            RefreshList(0);
        }

        private int S(int px) { return (int)Math.Round(px * _dpiScale); }

        private void BuildUI()
        {
            Text = "分表规则配置（按从上到下优先级匹配）";
            AutoScaleMode = AutoScaleMode.None;
            Size = new Size(S(880), S(540));
            MinimumSize = new Size(S(740), S(440));
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            BackColor = Color.FromArgb(245, 247, 250);

            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(S(14))
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Label lblTip = new Label
            {
                Text = "说明：程序按列表从上到下顺序匹配【产品名】，命中第一条即归入对应汇总表。修改后保存到程序同目录的 rules.json 中。",
                AutoSize = true,
                ForeColor = Color.FromArgb(71, 85, 105),
                Margin = new Padding(0, 0, 0, S(8))
            };

            _listView = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                MultiSelect = false,
                HideSelection = false,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            _listView.Columns.Add("优先级", S(66), HorizontalAlignment.Center);
            _listView.Columns.Add("规则说明", S(200));
            _listView.Columns.Add("匹配关键词（逗号分隔）", S(250));
            _listView.Columns.Add("目标汇总表名", S(220));
            _listView.Columns.Add("含收益率列", S(88), HorizontalAlignment.Center);
            _listView.DoubleClick += (s, e) => EditSelected();

            TableLayoutPanel bar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, S(10), 0, 0)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            FlowLayoutPanel left = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true };
            Button btnUp = MkBtn("上移", S(62)); btnUp.Click += (s, e) => MoveSelected(-1);
            Button btnDown = MkBtn("下移", S(62)); btnDown.Click += (s, e) => MoveSelected(1);
            Button btnAdd = MkBtn("新增规则", S(86)); btnAdd.Click += (s, e) => OpenItemDialog(null, -1);
            Button btnEdit = MkBtn("编辑选中", S(86)); btnEdit.Click += (s, e) => EditSelected();
            Button btnDel = MkBtn("删除选中", S(86)); btnDel.Click += (s, e) => DeleteSelected();
            Button btnReset = MkBtn("恢复默认", S(86)); btnReset.Click += (s, e) => ResetDefault();
            left.Controls.AddRange(new Control[] { btnUp, btnDown, btnAdd, btnEdit, btnDel, btnReset });

            FlowLayoutPanel right = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false };
            Button btnCancel = MkBtn("取消", S(74)); btnCancel.Click += (s, e) => Close();
            Button btnSave = MkBtn("保存生效", S(94), Color.FromArgb(37, 99, 235), Color.White); btnSave.Click += (s, e) => SaveAndClose();
            right.Controls.AddRange(new Control[] { btnCancel, btnSave });

            bar.Controls.Add(left, 0, 0);
            bar.Controls.Add(right, 1, 0);

            root.Controls.Add(lblTip, 0, 0);
            root.Controls.Add(_listView, 0, 1);
            root.Controls.Add(bar, 0, 2);
            Controls.Add(root);
        }

        private Button MkBtn(string text, int w, Color? bg = null, Color? fg = null)
        {
            Button b = new Button
            {
                Text = text,
                Width = w,
                Height = S(32),
                BackColor = bg ?? Color.White,
                ForeColor = fg ?? Color.FromArgb(30, 41, 59),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, S(6), 0)
            };
            b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            b.FlatAppearance.BorderSize = bg.HasValue ? 0 : 1;
            return b;
        }

        private void RefreshList(int selectIdx)
        {
            _listView.BeginUpdate();
            _listView.Items.Clear();
            for (int i = 0; i < _rules.Count; i++)
            {
                DispatchRule r = _rules[i];
                ListViewItem item = new ListViewItem((i + 1).ToString());
                item.SubItems.Add(r.name ?? "");
                item.SubItems.Add(string.Join(", ", r.keywords ?? new List<string>()));
                item.SubItems.Add(r.target_sheet ?? "");
                item.SubItems.Add(r.has_yield ? "是" : "否");
                _listView.Items.Add(item);
            }
            _listView.EndUpdate();

            if (selectIdx >= 0 && selectIdx < _listView.Items.Count)
            {
                _listView.Items[selectIdx].Selected = true;
                _listView.Items[selectIdx].EnsureVisible();
            }
        }

        private int SelectedIndex
        {
            get { return _listView.SelectedIndices.Count > 0 ? _listView.SelectedIndices[0] : -1; }
        }

        private void MoveSelected(int delta)
        {
            int idx = SelectedIndex;
            if (idx < 0) return;
            int nIdx = idx + delta;
            if (nIdx < 0 || nIdx >= _rules.Count) return;
            DispatchRule tmp = _rules[idx];
            _rules[idx] = _rules[nIdx];
            _rules[nIdx] = tmp;
            RefreshList(nIdx);
        }

        private void EditSelected()
        {
            int idx = SelectedIndex;
            if (idx < 0)
            {
                MessageBox.Show(this, "请先选中一条规则。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            OpenItemDialog(_rules[idx], idx);
        }

        private void DeleteSelected()
        {
            int idx = SelectedIndex;
            if (idx < 0) return;
            if (MessageBox.Show(this, string.Format("确定删除规则【{0}】吗？", _rules[idx].name), "确认删除",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                _rules.RemoveAt(idx);
                RefreshList(Math.Min(idx, _rules.Count - 1));
            }
        }

        private void ResetDefault()
        {
            if (MessageBox.Show(this, "确定恢复为内置默认分表规则吗？", "恢复默认",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                _rules = RiriyingRules.CreateDefaultRules();
                RefreshList(0);
            }
        }

        private void OpenItemDialog(DispatchRule rule, int editIdx)
        {
            using (Form dlg = new Form())
            {
                dlg.Text = rule != null ? "编辑规则" : "新增规则";
                dlg.AutoScaleMode = AutoScaleMode.None;
                dlg.Size = new Size(S(500), S(290));
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.Font = Font;

                TableLayoutPanel tbl = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 2,
                    RowCount = 5,
                    Padding = new Padding(S(16))
                };
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

                TextBox txtName = new TextBox { Dock = DockStyle.Fill, Text = rule != null ? rule.name : "" };
                TextBox txtKw = new TextBox { Dock = DockStyle.Fill, Text = rule != null ? string.Join(", ", rule.keywords) : "" };
                TextBox txtTarget = new TextBox { Dock = DockStyle.Fill, Text = rule != null ? rule.target_sheet : "" };
                CheckBox chkYield = new CheckBox { Text = "输出表格包含【收益率】列", Checked = rule == null || rule.has_yield, AutoSize = true };

                tbl.Controls.Add(new Label { Text = "规则说明：", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0);
                tbl.Controls.Add(txtName, 1, 0);
                tbl.Controls.Add(new Label { Text = "匹配关键词：", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 1);
                tbl.Controls.Add(txtKw, 1, 1);
                tbl.Controls.Add(new Label { Text = "目标汇总表名：", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 2);
                tbl.Controls.Add(txtTarget, 1, 2);
                tbl.Controls.Add(chkYield, 1, 3);

                FlowLayoutPanel btns = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
                Button btnOk = MkBtn("确定", S(80), Color.FromArgb(37, 99, 235), Color.White);
                Button btnCan = MkBtn("取消", S(80));
                btnCan.Click += (s, e) => dlg.DialogResult = DialogResult.Cancel;
                btnOk.Click += (s, e) =>
                {
                    string[] parts = txtKw.Text.Replace('，', ',').Replace('、', ',').Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                    List<string> kws = parts.Select(x => x.Trim()).Where(x => x.Length > 0).ToList();
                    string target = txtTarget.Text.Trim();
                    if (kws.Count == 0 || string.IsNullOrEmpty(target))
                    {
                        MessageBox.Show(dlg, "匹配关键词和目标汇总表名不能为空。", "输入不完整", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    DispatchRule nr = new DispatchRule
                    {
                        name = string.IsNullOrWhiteSpace(txtName.Text) ? target : txtName.Text.Trim(),
                        keywords = kws,
                        target_sheet = target,
                        has_yield = chkYield.Checked
                    };
                    if (editIdx < 0)
                    {
                        _rules.Add(nr);
                        RefreshList(_rules.Count - 1);
                    }
                    else
                    {
                        _rules[editIdx] = nr;
                        RefreshList(editIdx);
                    }
                    dlg.DialogResult = DialogResult.OK;
                };
                btns.Controls.Add(btnOk);
                btns.Controls.Add(btnCan);
                tbl.Controls.Add(btns, 0, 4);
                tbl.SetColumnSpan(btns, 2);

                dlg.Controls.Add(tbl);
                dlg.ShowDialog(this);
            }
        }

        private void SaveAndClose()
        {
            try
            {
                string savedPath = RiriyingRules.SaveRules(_rules);
                if (_onSaved != null) _onSaved(_rules);
                MessageBox.Show(this, "分表规则已保存至：\n" + savedPath, "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "保存失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
