using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace BondTradeFiller
{
    public class SummaryMatchForm : Form
    {
        private float _dpiScale = 1.0f;

        private readonly List<string> _systemFiles = new List<string>();
        private readonly List<string> _manualFiles = new List<string>();
        private string _systemSourceHint = "";
        private string _manualSourceHint = "";

        private Panel _sysDropPanel;
        private Label _lblSysBadge;
        private ListBox _lstSysFiles;

        private Panel _manDropPanel;
        private Label _lblManBadge;
        private ListBox _lstManFiles;

        private CheckBox _chkStrictSection;
        private CheckBox _chkStrictYield;
        private CheckBox _chkStrictAux;
        private CheckBox _chkAutoSaveReport;
        private Button _btnRunMatch;
        private Button _btnCopyReport;
        private Button _btnOpenReport;
        private Button _btnShowAllDetails;

        private Label _lblResultBanner;
        private DataGridView _dgvFiles;
        private RichTextBox _rtbDetail;

        private SummaryMatchReport _lastReport;
        private string _lastReportPath = "";

        public SummaryMatchForm(string defaultSystemDir = null)
        {
            using (Graphics g = CreateGraphics())
            {
                _dpiScale = g.DpiX / 96.0f;
            }
            if (_dpiScale < 1.0f) _dpiScale = 1.0f;

            InitializeUI();

            if (!string.IsNullOrWhiteSpace(defaultSystemDir) && Directory.Exists(defaultSystemDir))
            {
                LoadSystemPaths(new[] { defaultSystemDir }, false);
            }
        }

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        private void InitializeUI()
        {
            Text = "汇总表核对（Match）";
            AutoScaleMode = AutoScaleMode.None;
            Size = new Size(S(1120), S(800));
            MinimumSize = new Size(S(920), S(660));
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Microsoft YaHei UI", 9.5f);
            BackColor = Color.FromArgb(247, 247, 248);
            ForeColor = Color.FromArgb(17, 24, 39);

            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(S(18), S(16), S(18), S(16)),
                BackColor = Color.FromArgb(247, 247, 248)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(182))); // Row 0: Two drop boxes
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));         // Row 1: Options + Match button
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));         // Row 2: Result banner
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));    // Row 3: Grid + Detail

            // Row 0: Side-by-side panels
            TableLayoutPanel topSplit = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, S(12))
            };
            topSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
            topSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
            topSplit.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            _sysDropPanel = BuildFileDropCard(
                "系统生成的汇总表（拖入文件夹或 .xlsx）",
                Color.White,
                Color.FromArgb(229, 231, 235),
                Color.FromArgb(17, 24, 39),
                out _lblSysBadge,
                out _lstSysFiles,
                onChooseFolder: () => ChooseFolderFor(true),
                onChooseFiles: () => ChooseFilesFor(true),
                onClear: () => { _systemFiles.Clear(); _systemSourceHint = ""; RefreshFileLists(); },
                onDropPaths: paths => LoadSystemPaths(paths, false)
            );
            _sysDropPanel.Margin = new Padding(0, 0, S(7), 0);

            _manDropPanel = BuildFileDropCard(
                "手搓的汇总表（一次性拖入 N 个 .xlsx 或文件夹）",
                Color.White,
                Color.FromArgb(229, 231, 235),
                Color.FromArgb(17, 24, 39),
                out _lblManBadge,
                out _lstManFiles,
                onChooseFolder: () => ChooseFolderFor(false),
                onChooseFiles: () => ChooseFilesFor(false),
                onClear: () => { _manualFiles.Clear(); _manualSourceHint = ""; RefreshFileLists(); },
                onDropPaths: paths => LoadManualPaths(paths, true)
            );
            _manDropPanel.Margin = new Padding(S(7), 0, 0, 0);

            topSplit.Controls.Add(_sysDropPanel, 0, 0);
            topSplit.Controls.Add(_manDropPanel, 1, 0);

            // Row 1: Action bar
            TableLayoutPanel actionBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.FromArgb(247, 247, 248),
                Padding = new Padding(S(14), S(10), S(14), S(10)),
                Margin = new Padding(0, 0, 0, S(8))
            };
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.Paint += (s, e) =>
            {
                UiTheme.DrawRoundedRect(e.Graphics, new Rectangle(0, 0, actionBar.Width, actionBar.Height), S(10), Color.White, Color.FromArgb(229, 231, 235), 1f);
            };

            FlowLayoutPanel opts = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Anchor = AnchorStyles.Left,
                BackColor = Color.White,
                Margin = new Padding(0, S(6), S(8), 0)
            };
            _chkStrictSection = new CheckBox { Text = "核对分区", Checked = true, AutoSize = true, Margin = new Padding(0, 0, S(14), 0), ForeColor = Color.FromArgb(55, 65, 81) };
            _chkStrictYield = new CheckBox { Text = "核对收益率", Checked = true, AutoSize = true, Margin = new Padding(0, 0, S(14), 0), ForeColor = Color.FromArgb(55, 65, 81) };
            _chkStrictAux = new CheckBox { Text = "核对简称/到期日", Checked = false, AutoSize = true, Margin = new Padding(0, 0, S(14), 0), ForeColor = Color.FromArgb(55, 65, 81) };
            _chkAutoSaveReport = new CheckBox { Text = "自动生成并打开 HTML 报告", Checked = true, AutoSize = true, Margin = new Padding(0), ForeColor = Color.FromArgb(17, 24, 39) };
            opts.Controls.Add(_chkStrictSection);
            opts.Controls.Add(_chkStrictYield);
            opts.Controls.Add(_chkStrictAux);
            opts.Controls.Add(_chkAutoSaveReport);

            FlowLayoutPanel btns = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                BackColor = Color.White,
                Margin = new Padding(0)
            };

            _btnRunMatch = MakeBtn("开始核对", Color.FromArgb(24, 24, 27), Color.White, S(116), S(36));
            _btnRunMatch.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            _btnRunMatch.FlatAppearance.BorderColor = Color.FromArgb(24, 24, 27);
            _btnRunMatch.Margin = new Padding(0, 0, S(8), 0);
            _btnRunMatch.Click += (s, e) => RunMatch();

            _btnShowAllDetails = MakeBtn("全部明细", Color.White, Color.FromArgb(31, 41, 55), S(88), S(36));
            _btnShowAllDetails.Enabled = false;
            _btnShowAllDetails.Margin = new Padding(0, 0, S(8), 0);
            _btnShowAllDetails.Click += (s, e) => RenderFullDetailReport();

            _btnCopyReport = MakeBtn("复制文本", Color.White, Color.FromArgb(31, 41, 55), S(88), S(36));
            _btnCopyReport.Enabled = false;
            _btnCopyReport.Margin = new Padding(0, 0, S(8), 0);
            _btnCopyReport.Click += (s, e) =>
            {
                if (_lastReport == null) return;
                try
                {
                    Clipboard.SetText(SummaryMatcher.BuildPlainTextReport(_lastReport));
                    MessageBox.Show(this, "已复制完整核对报告到剪贴板。", "复制成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch { }
            };

            _btnOpenReport = MakeBtn("打开报告", Color.White, Color.FromArgb(31, 41, 55), S(88), S(36));
            _btnOpenReport.Enabled = false;
            _btnOpenReport.Margin = new Padding(0);
            _btnOpenReport.Click += (s, e) =>
            {
                if (!string.IsNullOrEmpty(_lastReportPath) && File.Exists(_lastReportPath))
                {
                    try { System.Diagnostics.Process.Start(_lastReportPath); } catch { }
                }
            };

            btns.Controls.Add(_btnRunMatch);
            btns.Controls.Add(_btnShowAllDetails);
            btns.Controls.Add(_btnCopyReport);
            btns.Controls.Add(_btnOpenReport);

            actionBar.Controls.Add(opts, 0, 0);
            actionBar.Controls.Add(btns, 1, 0);

            // Row 2: Result Banner
            _lblResultBanner = new Label
            {
                Dock = DockStyle.Top,
                AutoSize = false,
                Height = S(38),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(S(14), 0, S(14), 0),
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(241, 242, 244),
                ForeColor = Color.FromArgb(55, 65, 81),
                Text = "就绪 — 导入两侧汇总表后点击「开始核对」",
                Margin = new Padding(0, S(4), 0, S(10))
            };

            // Row 3: DPI-safe TableLayoutPanel (Top: Per-file table 52%, Bottom: Detail diff log 48%)
            TableLayoutPanel resultsLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                BackColor = Color.FromArgb(247, 247, 248),
                Margin = new Padding(0)
            };
            resultsLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            resultsLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 52f));
            resultsLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 48f));

            _dgvFiles = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersHeight = S(38),
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = Color.FromArgb(229, 231, 235),
                Font = new Font("Microsoft YaHei UI", 9f),
                Margin = new Padding(0, 0, 0, S(10))
            };
            _dgvFiles.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            _dgvFiles.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(243, 244, 246);
            _dgvFiles.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(55, 65, 81);
            _dgvFiles.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
            _dgvFiles.ColumnHeadersDefaultCellStyle.Padding = new Padding(S(4), 0, S(4), 0);
            _dgvFiles.DefaultCellStyle.Padding = new Padding(S(4), 0, S(4), 0);
            _dgvFiles.DefaultCellStyle.SelectionBackColor = Color.FromArgb(229, 231, 235);
            _dgvFiles.DefaultCellStyle.SelectionForeColor = Color.FromArgb(17, 24, 39);
            _dgvFiles.EnableHeadersVisualStyles = false;
            _dgvFiles.RowTemplate.Height = S(32);

            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColStatus", HeaderText = "状态", FillWeight = 12, MinimumWidth = S(80) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColName", HeaderText = "汇总表名", FillWeight = 28, MinimumWidth = S(160) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColSysCnt", HeaderText = "系统笔数", FillWeight = 9, MinimumWidth = S(72) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColManCnt", HeaderText = "手搓笔数", FillWeight = 9, MinimumWidth = S(72) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColSysAmt", HeaderText = "系统金额(万)", FillWeight = 13, MinimumWidth = S(96) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColManAmt", HeaderText = "手搓金额(万)", FillWeight = 13, MinimumWidth = S(96) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColAmtDiff", HeaderText = "金额差", FillWeight = 10, MinimumWidth = S(72) });
            _dgvFiles.Columns.Add(new DataGridViewTextBoxColumn { Name = "ColDesc", HeaderText = "差异说明", FillWeight = 32, MinimumWidth = S(160) });

            _dgvFiles.SelectionChanged += (s, e) => OnSelectedFileChanged();

            _rtbDetail = new RichTextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(31, 41, 55),
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Microsoft YaHei UI", 9.5f),
                Margin = new Padding(0),
                Text = "核对明细将显示在这里（点击上方任意行单独查看该表差异，点「全部明细」查看所有表）。"
            };

            resultsLayout.Controls.Add(_dgvFiles, 0, 0);
            resultsLayout.Controls.Add(_rtbDetail, 0, 1);

            root.Controls.Add(topSplit, 0, 0);
            root.Controls.Add(actionBar, 0, 1);
            root.Controls.Add(_lblResultBanner, 0, 2);
            root.Controls.Add(resultsLayout, 0, 3);

            Controls.Add(root);
            RefreshFileLists();
        }

        private Panel BuildFileDropCard(
            string title,
            Color bgColor,
            Color borderColor,
            Color titleColor,
            out Label badgeLabel,
            out ListBox listBox,
            Action onChooseFolder,
            Action onChooseFiles,
            Action onClear,
            Action<string[]> onDropPaths)
        {
            Panel card = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(247, 247, 248),
                Padding = new Padding(S(12), S(10), S(12), S(10)),
                AllowDrop = true
            };
            card.Paint += (s, e) =>
            {
                UiTheme.DrawRoundedRect(e.Graphics, new Rectangle(0, 0, card.Width, card.Height), S(10), bgColor, borderColor, 1f);
            };

            DragEventHandler dragEnter = (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                    e.Effect = DragDropEffects.Copy;
                else
                    e.Effect = DragDropEffects.None;
            };
            DragEventHandler dragDrop = (s, e) =>
            {
                string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (dropped != null && dropped.Length > 0) onDropPaths(dropped);
            };
            card.DragEnter += dragEnter;
            card.DragDrop += dragDrop;

            TableLayoutPanel inner = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Color.Transparent
            };
            inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            inner.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            Label lblTitle = new Label
            {
                Text = title,
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold),
                ForeColor = titleColor,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 0, 0, S(4))
            };

            TableLayoutPanel bar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.Transparent,
                Margin = new Padding(0, 0, 0, S(6))
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            badgeLabel = new Label
            {
                Text = "未加载文件",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Microsoft YaHei UI", 8.8f),
                ForeColor = Color.FromArgb(71, 85, 105),
                BackColor = Color.Transparent,
                Margin = new Padding(0, S(4), S(6), 0)
            };

            FlowLayoutPanel btnGroup = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                BackColor = bgColor,
                Margin = new Padding(0)
            };

            Button bFolder = MakeBtn("选文件夹", Color.White, Color.FromArgb(31, 41, 55), S(74), S(26));
            bFolder.Font = new Font("Microsoft YaHei UI", 8.5f);
            bFolder.Margin = new Padding(0, 0, S(4), 0);
            bFolder.Click += (s, e) => onChooseFolder();

            Button bFiles = MakeBtn("多选文件", Color.White, Color.FromArgb(31, 41, 55), S(74), S(26));
            bFiles.Font = new Font("Microsoft YaHei UI", 8.5f);
            bFiles.Margin = new Padding(0, 0, S(4), 0);
            bFiles.Click += (s, e) => onChooseFiles();

            Button bClear = MakeBtn("清空", Color.White, Color.FromArgb(107, 114, 128), S(48), S(26));
            bClear.Font = new Font("Microsoft YaHei UI", 8.5f);
            bClear.Margin = new Padding(0);
            bClear.Click += (s, e) => onClear();

            btnGroup.Controls.Add(bFolder);
            btnGroup.Controls.Add(bFiles);
            btnGroup.Controls.Add(bClear);

            bar.Controls.Add(badgeLabel, 0, 0);
            bar.Controls.Add(btnGroup, 1, 0);

            listBox = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 9f),
                IntegralHeight = false,
                AllowDrop = true
            };
            listBox.DragEnter += dragEnter;
            listBox.DragDrop += dragDrop;

            inner.Controls.Add(lblTitle, 0, 0);
            inner.Controls.Add(bar, 0, 1);
            inner.Controls.Add(listBox, 0, 2);

            card.Controls.Add(inner);
            return card;
        }

        private Button MakeBtn(string text, Color backColor, Color foreColor, int width, int height)
        {
            bool isDark = (backColor.R < 60 && backColor.G < 60 && backColor.B < 60);
            RoundedButton btn = new RoundedButton
            {
                Text = text,
                BackColor = backColor,
                ForeColor = foreColor,
                Size = new Size(width, height),
                CornerRadius = Math.Min(10, Math.Max(7, height / 4)),
                BorderColor = isDark ? backColor : Color.FromArgb(209, 213, 219),
                BorderSize = isDark ? 0f : 1f
            };
            return btn;
        }

        private void ChooseFolderFor(bool isSystem)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = isSystem
                    ? "进入系统汇总表文件夹（可看到里面的 .xlsx，直接点「打开」导入整个文件夹）"
                    : "进入手搓汇总表文件夹（可看到里面的 .xlsx，直接点「打开」导入整个文件夹）";
                ofd.Filter = "Excel 汇总表 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有文件 (*.*)|*.*";
                ofd.ValidateNames = false;
                ofd.CheckFileExists = false;
                ofd.CheckPathExists = true;
                ofd.Multiselect = true;
                ofd.FileName = "选择此文件夹";
                if (ofd.ShowDialog(this) == DialogResult.OK && ofd.FileNames.Length > 0)
                {
                    List<string> realFiles = ofd.FileNames
                        .Where(p => File.Exists(p) && !string.Equals(Path.GetFileName(p), "选择此文件夹", StringComparison.OrdinalIgnoreCase))
                        .ToList();
                    if (realFiles.Count > 0)
                    {
                        if (isSystem) LoadSystemPaths(realFiles, false);
                        else LoadManualPaths(realFiles, true);
                    }
                    else
                    {
                        string folder = Path.GetDirectoryName(ofd.FileNames[0]);
                        if (!string.IsNullOrEmpty(folder) && Directory.Exists(folder))
                        {
                            if (isSystem) LoadSystemPaths(new[] { folder }, false);
                            else LoadManualPaths(new[] { folder }, false);
                        }
                    }
                }
            }
        }

        private void ChooseFilesFor(bool isSystem)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = isSystem ? "多选系统生成的汇总表 (.xlsx)" : "多选手搓的汇总表 (.xlsx)";
                ofd.Filter = "Excel 汇总表 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm";
                ofd.Multiselect = true;
                if (ofd.ShowDialog(this) == DialogResult.OK && ofd.FileNames.Length > 0)
                {
                    if (isSystem) LoadSystemPaths(ofd.FileNames, false);
                    else LoadManualPaths(ofd.FileNames, true);
                }
            }
        }

        private void LoadSystemPaths(IEnumerable<string> paths, bool append)
        {
            List<string> collected = SummaryMatcher.CollectExcelFiles(paths);
            if (!append) _systemFiles.Clear();
            HashSet<string> existing = new HashSet<string>(_systemFiles, StringComparer.OrdinalIgnoreCase);
            foreach (string f in collected)
            {
                if (existing.Add(f)) _systemFiles.Add(f);
            }
            _systemFiles.Sort(StringComparer.OrdinalIgnoreCase);
            string first = paths.FirstOrDefault() ?? "";
            _systemSourceHint = Directory.Exists(first) ? Path.GetFileName(first.TrimEnd('\\', '/')) : "";
            RefreshFileLists();
        }

        private void LoadManualPaths(IEnumerable<string> paths, bool append)
        {
            List<string> rawList = paths.ToList();
            bool isSingleFolder = rawList.Count == 1 && Directory.Exists(rawList[0]);
            if (isSingleFolder || !append) _manualFiles.Clear();

            List<string> collected = SummaryMatcher.CollectExcelFiles(rawList);
            HashSet<string> existing = new HashSet<string>(_manualFiles, StringComparer.OrdinalIgnoreCase);
            foreach (string f in collected)
            {
                if (existing.Add(f)) _manualFiles.Add(f);
            }
            _manualFiles.Sort(StringComparer.OrdinalIgnoreCase);
            _manualSourceHint = isSingleFolder ? Path.GetFileName(rawList[0].TrimEnd('\\', '/')) : "";
            RefreshFileLists();
        }

        private void RefreshFileLists()
        {
            _lstSysFiles.BeginUpdate();
            _lstSysFiles.Items.Clear();
            foreach (string f in _systemFiles) _lstSysFiles.Items.Add(Path.GetFileName(f));
            _lstSysFiles.EndUpdate();

            _lblSysBadge.Text = _systemFiles.Count == 0
                ? "未加载文件（可拖入文件夹或 .xlsx）"
                : string.Format("已加载 {0} 个表{1}", _systemFiles.Count,
                    string.IsNullOrEmpty(_systemSourceHint) ? "" : (" · " + _systemSourceHint));

            _lstManFiles.BeginUpdate();
            _lstManFiles.Items.Clear();
            foreach (string f in _manualFiles) _lstManFiles.Items.Add(Path.GetFileName(f));
            _lstManFiles.EndUpdate();

            _lblManBadge.Text = _manualFiles.Count == 0
                ? "未加载文件（可拖入文件夹或多选 .xlsx）"
                : string.Format("已加载 {0} 个表{1}", _manualFiles.Count,
                    string.IsNullOrEmpty(_manualSourceHint) ? "" : (" · " + _manualSourceHint));
        }

        private void RunMatch()
        {
            if (_systemFiles.Count == 0)
            {
                MessageBox.Show(this, "请先在左侧导入「系统生成的汇总表」（文件夹或多个 .xlsx）。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (_manualFiles.Count == 0)
            {
                MessageBox.Show(this, "请先在右侧导入「手搓的汇总表」（文件夹或多个 .xlsx）。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Cursor prev = Cursor;
            Cursor = Cursors.WaitCursor;
            try
            {
                SummaryMatchOptions opt = new SummaryMatchOptions
                {
                    StrictSection = _chkStrictSection.Checked,
                    StrictYield = _chkStrictYield.Checked,
                    StrictAuxFields = _chkStrictAux.Checked
                };

                _lastReport = SummaryMatcher.CompareFiles(_systemFiles, _manualFiles, opt);
                RenderReport(_lastReport);

                // Auto-save HTML report directly inside the system summary folder (e.g. 2026.12.30日日盈示例委外汇总表)
                string reportDir = "";
                try
                {
                    reportDir = Path.GetDirectoryName(_systemFiles[0]);
                }
                catch { }

                try
                {
                    _lastReportPath = SummaryMatcher.SaveHtmlReport(_lastReport, reportDir, _systemSourceHint, _manualSourceHint);
                    _btnOpenReport.Enabled = File.Exists(_lastReportPath);
                    AppendDetail("\r\n[报告已自动生成] " + _lastReportPath + "\r\n", Color.FromArgb(21, 128, 61), true);
                    if (_chkAutoSaveReport.Checked && File.Exists(_lastReportPath))
                    {
                        try { System.Diagnostics.Process.Start(_lastReportPath); } catch { }
                    }
                }
                catch (Exception rex)
                {
                    AppendDetail("\r\n[报告自动保存失败] " + rex.Message + "\r\n", Color.FromArgb(185, 28, 28), false);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "核对过程中发生错误：" + ex.Message, "核对失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = prev;
            }
        }

        private void RenderReport(SummaryMatchReport report)
        {
            _btnCopyReport.Enabled = true;
            _btnShowAllDetails.Enabled = true;

            if (report.AllMatched)
            {
                _lblResultBanner.BackColor = Color.FromArgb(220, 252, 231);
                _lblResultBanner.ForeColor = Color.FromArgb(21, 128, 61);
                _lblResultBanner.Text = string.Format(
                    "✅ 全部一致！共核对 {0} 个汇总表，总笔数 {1} 笔，总金额 {2:N2} 万元，零差异。",
                    report.TotalPaired, report.TotalSystemRows, report.TotalSystemAmount);
            }
            else
            {
                _lblResultBanner.BackColor = Color.FromArgb(254, 226, 226);
                _lblResultBanner.ForeColor = Color.FromArgb(185, 28, 28);
                _lblResultBanner.Text = string.Format(
                    "❌ 发现差异！一致 {0} 个 / 有差异 {1} 个 / 仅系统有 {2} 个 / 仅手搓有 {3} 个 ｜ 总金额差：{4:+0.##;-0.##;0} 万元",
                    report.ExactMatchCount, report.DiffFileCount, report.OnlyInSystemCount, report.OnlyInManualCount,
                    report.TotalSystemAmount - report.TotalManualAmount);
            }

            _dgvFiles.Rows.Clear();
            foreach (FileMatchResult fr in report.FileResults)
            {
                string stText = fr.Status == FileMatchStatus.ExactMatch ? "✅ 一致"
                    : (fr.Status == FileMatchStatus.OnlyInSystem ? "⚠️ 仅系统有"
                    : (fr.Status == FileMatchStatus.OnlyInManual ? "⚠️ 仅手搓有"
                    : (fr.Status == FileMatchStatus.ReadError ? "❌ 读取失败" : "❌ 有差异")));

                int rowIdx = _dgvFiles.Rows.Add(
                    stText,
                    fr.DisplayName,
                    fr.SystemTable != null ? fr.SystemRowCount.ToString() : "-",
                    fr.ManualTable != null ? fr.ManualRowCount.ToString() : "-",
                    fr.SystemTable != null ? fr.SystemTotalAmount.ToString("N2") : "-",
                    fr.ManualTable != null ? fr.ManualTotalAmount.ToString("N2") : "-",
                    (fr.SystemTable != null && fr.ManualTable != null) ? fr.AmountDiff.ToString("+0.##;-0.##;0") : "-",
                    fr.SummaryText
                );
                DataGridViewRow row = _dgvFiles.Rows[rowIdx];
                row.Tag = fr;

                if (fr.Status == FileMatchStatus.ExactMatch)
                {
                    row.DefaultCellStyle.BackColor = Color.FromArgb(240, 253, 244);
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(22, 101, 52);
                }
                else if (fr.Status == FileMatchStatus.OnlyInSystem || fr.Status == FileMatchStatus.OnlyInManual)
                {
                    row.DefaultCellStyle.BackColor = Color.FromArgb(254, 249, 195);
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(133, 77, 14);
                }
                else
                {
                    row.DefaultCellStyle.BackColor = Color.FromArgb(254, 242, 242);
                    row.DefaultCellStyle.ForeColor = Color.FromArgb(153, 27, 27);
                }
            }

            _dgvFiles.ClearSelection();
            RenderFullDetailReport();
        }

        private void OnSelectedFileChanged()
        {
            if (_lastReport == null || _dgvFiles.SelectedRows.Count == 0) return;
            FileMatchResult fr = _dgvFiles.SelectedRows[0].Tag as FileMatchResult;
            if (fr == null) return;

            _rtbDetail.Clear();
            AppendFileDetail(fr);
        }

        private void RenderFullDetailReport()
        {
            if (_lastReport == null) return;
            _dgvFiles.ClearSelection();
            _rtbDetail.Clear();

            AppendDetail(string.Format("【总览】系统 {0} 个表（{1} 笔 / {2:N2} 万） vs 手搓 {3} 个表（{4} 笔 / {5:N2} 万）\r\n",
                _systemFiles.Count, _lastReport.TotalSystemRows, _lastReport.TotalSystemAmount,
                _manualFiles.Count, _lastReport.TotalManualRows, _lastReport.TotalManualAmount),
                Color.FromArgb(30, 41, 59), true);
            AppendDetail(new string('─', 78) + "\r\n", Color.FromArgb(203, 213, 225), false);

            // Show mismatched / missing files first, then matched files
            var ordered = _lastReport.FileResults
                .OrderBy(f => f.Status == FileMatchStatus.ExactMatch ? 1 : 0)
                .ToList();

            foreach (FileMatchResult fr in ordered)
            {
                AppendFileDetail(fr);
            }
            _rtbDetail.SelectionStart = 0;
            _rtbDetail.ScrollToCaret();
        }

        private void AppendFileDetail(FileMatchResult fr)
        {
            if (fr.Status == FileMatchStatus.ExactMatch)
            {
                AppendDetail(string.Format("✅ {0} — {1}\r\n", fr.DisplayName, fr.SummaryText), Color.FromArgb(21, 128, 61), true);
                return;
            }

            if (fr.Status == FileMatchStatus.OnlyInSystem || fr.Status == FileMatchStatus.OnlyInManual)
            {
                AppendDetail(string.Format("⚠️ {0} — {1}\r\n", fr.DisplayName, fr.SummaryText), Color.FromArgb(180, 83, 9), true);
                ParsedSummaryTable onlyTbl = fr.SystemTable ?? fr.ManualTable;
                if (onlyTbl != null)
                {
                    foreach (SummaryRowItem r in onlyTbl.Rows.Take(20))
                    {
                        AppendDetail(string.Format("    • 第{0}行：{1}\r\n", r.RowNum, r.FormatShort()), Color.FromArgb(120, 53, 15), false);
                    }
                    if (onlyTbl.Rows.Count > 20)
                        AppendDetail(string.Format("    … 其余 {0} 行略\r\n", onlyTbl.Rows.Count - 20), Color.FromArgb(100, 116, 139), false);
                }
                AppendDetail("\r\n", Color.Black, false);
                return;
            }

            AppendDetail(string.Format("❌ {0} — {1}\r\n", fr.DisplayName, fr.SummaryText), Color.FromArgb(185, 28, 28), true);
            foreach (string note in fr.Notes)
            {
                AppendDetail("    [提示] " + note + "\r\n", Color.FromArgb(180, 83, 9), false);
            }
            foreach (RowDiffItem d in fr.Diffs)
            {
                Color c = d.Kind == "合并提示" ? Color.FromArgb(180, 83, 9)
                    : (d.Kind == "数值差异" || d.Kind == "辅助列差异" ? Color.FromArgb(185, 28, 28)
                    : (d.Kind.StartsWith("系统多出") ? Color.FromArgb(29, 78, 216) : Color.FromArgb(147, 51, 234)));
                AppendDetail(string.Format("    • [{0}] {1}\r\n", d.Kind, d.Detail), c, false);
            }
            AppendDetail("\r\n", Color.Black, false);
        }

        private void AppendDetail(string text, Color color, bool bold)
        {
            _rtbDetail.SelectionStart = _rtbDetail.TextLength;
            _rtbDetail.SelectionLength = 0;
            _rtbDetail.SelectionColor = color;
            _rtbDetail.SelectionFont = new Font(_rtbDetail.Font, bold ? FontStyle.Bold : FontStyle.Regular);
            _rtbDetail.AppendText(text);
        }
    }
}
