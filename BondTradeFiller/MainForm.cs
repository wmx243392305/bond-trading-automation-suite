using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace BondTradeFiller
{
    public class MainForm : Form
    {
        private readonly CounterpartyLookup _lookup = new CounterpartyLookup();
        private readonly ExcelService _excelService = new ExcelService();
        private readonly ElementSheetParser _elemParser = new ElementSheetParser();
        private readonly RiriyingExporter _ririyingExporter = new RiriyingExporter();
        private List<DispatchRule> _ririyingRules = new List<DispatchRule>();

        private readonly string _configPath;
        private readonly string _dailyClearStatePath;
        private readonly string _settingsPath;
        private float _dpiScale = 1.0f;

        // Shared top connection bar (shown on Tab 1 & Tab 2 for start6.xlsm)
        private TableLayoutPanel _topCard;
        private TextBox _txtExcelPath;
        private Label _lblConnStatus;

        // 3-Tab Switcher
        private int _activeTab = 0; // 0 = 前3表, 1 = 末表(Sheet2), 2 = 日日盈委外汇总(T+1)
        private Button _btnTab1;
        private Button _btnTab2;
        private Button _btnTab3;
        private Panel _tab1Container;
        private Panel _tab2Container;
        private Panel _tab3Container;

        // Tab 1 controls (前3表)
        private TextBox _txtInput;
        private Label _lblDetectBadge;
        private TextBox _txtLog;
        private Button _btnClearSheets;
        private Button _btnWriteExcel;
        private Button _btnPasteAndWrite;
        private CheckBox _chkAutoSave;
        private CheckBox _chkClearAfterWrite;
        private CheckBox _chkDailyAutoClear;
        private System.Windows.Forms.Timer _countTimer;

        // Tab 2 controls (末表 Sheet2)
        private TextBox _txtElemInput;
        private Label _lblElemDetectBadge;
        private TextBox _txtElemLog;
        private Button _btnClearLastSheet;
        private Button _btnPasteAndWriteElem;
        private Button _btnWriteElem;
        private Button _btnSyncToTab3;
        private CheckBox _chkElemClearBeforeWrite;
        private CheckBox _chkElemAutoSave;
        private CheckBox _chkElemClearInputAfterWrite;
        private System.Windows.Forms.Timer _elemCountTimer;
        private List<ElementRowRecord> _lastTab2Rows = new List<ElementRowRecord>();

        // Tab 3 controls (日日盈委外汇总 T+1 出表)
        private Panel _dropBox;
        private Label _lblDropMain;
        private Label _lblDropSub;
        private string _rrSourcePath = "";
        private TextBox _txtRrTDate;
        private TextBox _txtRrT1Date;
        private Label _lblRrTHint;
        private Label _lblRrT1Hint;
        private TextBox _txtRrOutDir;
        private Label _lblRrFolderPreview;
        private CheckBox _chkRrAutoIfind;
        private CheckBox _chkRrEnableFilter;
        private CheckBox _chkRrSortDesc;
        private Button _btnRrRun;
        private Button _btnRrCancel;
        private Button _btnRrOpenDir;
        private Label _lblRrStatusBanner;
        private RichTextBox _rtbRrLog;
        private string _rrLastOutputDir = "";
        private volatile bool _rrIsRunning = false;
        private volatile bool _rrCancelRequested = false;
        private bool _updatingRrDates = false;

        private bool _dailyCheckTriggered = false;
        private bool _syncingCheckboxes = false;
        private readonly string _initialDroppedFile;

        private static readonly string[] WeekdayCn = new[] { "周日", "周一", "周二", "周三", "周四", "周五", "周六" };

        public MainForm(string initialFile = null)
        {
            _initialDroppedFile = initialFile;
            using (Graphics g = CreateGraphics())
            {
                _dpiScale = g.DpiX / 96.0f;
            }
            if (_dpiScale < 1.0f) _dpiScale = 1.0f;

            string appDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BondTradeFiller");
            try { Directory.CreateDirectory(appDir); } catch { }
            _configPath = Path.Combine(appDir, "config.txt");
            _dailyClearStatePath = Path.Combine(appDir, "daily_clear.txt");
            _settingsPath = Path.Combine(appDir, "settings.txt");
            _ririyingRules = RiriyingRules.LoadRules();

            InitializeUI();
            LoadSettings();
            LoadSavedPath();
            RefreshExcelConnection();
            AutoDetectSiblingRiriyingTemplate();

            if (!string.IsNullOrEmpty(_initialDroppedFile) && File.Exists(_initialDroppedFile))
            {
                string ext = Path.GetExtension(_initialDroppedFile).ToLowerInvariant();
                if (ext == ".xlsx" || ext == ".xlsm")
                {
                    HandleIncomingRiriyingFile(_initialDroppedFile);
                    SwitchTab(2);
                }
                else
                {
                    SwitchTab(0);
                }
            }
            else
            {
                SwitchTab(0);
            }

            Shown += (s, e) =>
            {
                if (_dailyCheckTriggered) return;
                _dailyCheckTriggered = true;
                if (_activeTab != 2)
                {
                    BeginInvoke(new Action(RunStartOfDayClearCheckIfNeeded));
                }
            };
        }

        private int S(int px)
        {
            return (int)Math.Round(px * _dpiScale);
        }

        private void InitializeUI()
        {
            Text = "债券交易与委外汇总一体化工具 v5.8";
            AutoScaleMode = AutoScaleMode.None;
            Size = new Size(S(980), S(740));
            MinimumSize = new Size(S(840), S(600));
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Regular);
            BackColor = Color.FromArgb(247, 247, 248);
            ForeColor = Color.FromArgb(17, 24, 39);
            AllowDrop = true;
            DragEnter += OnFormDragEnter;
            DragDrop += OnFormDragDrop;
            KeyPreview = true;
            KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (_activeTab == 0) ExecuteWriteExcel(false);
                    else if (_activeTab == 1) ExecuteWriteElementSheet(false);
                    else if (_activeTab == 2 && !_rrIsRunning) StartRiriyingExport();
                }
            };

            // Root 3-row layout: Row 0 = Tab Switcher Bar | Row 1 = Shared start6.xlsm bar (Tab 1 & 2) | Row 2 = Active Tab Body
            TableLayoutPanel root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(0),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // Row 0: 3-Tab Switcher
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // Row 1: start6.xlsm Connection Card
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // Row 2: Active Tab Body

            // ==================== ROW 0: 3-Tab Switcher Bar ====================
            FlowLayoutPanel tabBar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Padding = new Padding(S(16), S(10), S(16), S(8)),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(248, 250, 252)
            };
            tabBar.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(p, 0, tabBar.Height - 1, tabBar.Width, tabBar.Height - 1);
            };

            _btnTab1 = CreateTabButton("① 交易要素填表（前3表）", S(226), S(38));
            _btnTab1.Margin = new Padding(0, 0, S(8), 0);
            _btnTab1.Click += (s, e) => SwitchTab(0);

            _btnTab2 = CreateTabButton("② 要素表算结算金额（末表 Sheet2）", S(280), S(38));
            _btnTab2.Margin = new Padding(0, 0, S(8), 0);
            _btnTab2.Click += (s, e) => SwitchTab(1);

            _btnTab3 = CreateTabButton("③ 日日盈委外汇总出表（T+1）", S(254), S(38));
            _btnTab3.Margin = new Padding(0);
            _btnTab3.Click += (s, e) => SwitchTab(2);

            tabBar.Controls.Add(_btnTab1);
            tabBar.Controls.Add(_btnTab2);
            tabBar.Controls.Add(_btnTab3);

            // ==================== ROW 1: Shared start6.xlsm Connection Card ====================
            _topCard = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 5,
                RowCount = 2,
                Padding = new Padding(S(16), S(10), S(16), S(10)),
                Margin = new Padding(0),
                BackColor = Color.White
            };
            _topCard.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _topCard.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            _topCard.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _topCard.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _topCard.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _topCard.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _topCard.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _topCard.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawLine(p, 0, _topCard.Height - 1, _topCard.Width, _topCard.Height - 1);
            };

            Label lblExcel = new Label
            {
                Text = "目标 Excel：",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Margin = new Padding(0, S(6), S(8), S(6))
            };

            _txtExcelPath = new TextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                BackColor = Color.FromArgb(248, 250, 252),
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(0, S(3), S(10), S(3))
            };

            Button btnBrowse = CreateButton("选择 Excel...", Color.White, Color.FromArgb(31, 41, 55), S(112), S(32));
            btnBrowse.Margin = new Padding(0, S(2), S(8), S(2));
            btnBrowse.Click += (s, e) => BrowseExcelFile();

            Button btnOpenExcel = CreateButton("打开 Excel", Color.White, Color.FromArgb(17, 24, 39), S(100), S(32));
            btnOpenExcel.Margin = new Padding(0, S(2), S(8), S(2));
            btnOpenExcel.Click += (s, e) =>
            {
                btnOpenExcel.Enabled = false;
                try
                {
                    _excelService.OpenWorkbookNormally(_txtExcelPath.Text.Trim());
                    SetActiveLog("已打开或切换到 Excel（加载同花顺插件），可随时点击写入。");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                finally
                {
                    System.Windows.Forms.Timer t = new System.Windows.Forms.Timer { Interval = 2500 };
                    t.Tick += (s2, e2) => { t.Stop(); t.Dispose(); btnOpenExcel.Enabled = true; RefreshExcelConnection(); };
                    t.Start();
                }
            };

            Button btnRefresh = CreateButton("刷新连接", Color.White, Color.FromArgb(31, 41, 55), S(92), S(32));
            btnRefresh.Margin = new Padding(0, S(2), 0, S(2));
            btnRefresh.Click += (s, e) => RefreshExcelConnection();

            _lblConnStatus = new Label
            {
                Text = "正在检测已打开的 Excel...",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Color.FromArgb(100, 116, 139),
                Margin = new Padding(0, S(4), 0, 0)
            };

            _topCard.Controls.Add(lblExcel, 0, 0);
            _topCard.Controls.Add(_txtExcelPath, 1, 0);
            _topCard.Controls.Add(btnBrowse, 2, 0);
            _topCard.Controls.Add(btnOpenExcel, 3, 0);
            _topCard.Controls.Add(btnRefresh, 4, 0);
            _topCard.Controls.Add(_lblConnStatus, 0, 1);
            _topCard.SetColumnSpan(_lblConnStatus, 5);

            // ==================== ROW 2: Tab Content Host ====================
            Panel tabHost = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0),
                Padding = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };

            _tab1Container = BuildTab1Panel();
            _tab2Container = BuildTab2Panel();
            _tab3Container = BuildTab3Panel();
            tabHost.Controls.Add(_tab1Container);
            tabHost.Controls.Add(_tab2Container);
            tabHost.Controls.Add(_tab3Container);

            root.Controls.Add(tabBar, 0, 0);
            root.Controls.Add(_topCard, 0, 1);
            root.Controls.Add(tabHost, 0, 2);
            Controls.Add(root);

            _countTimer = new System.Windows.Forms.Timer { Interval = 250 };
            _countTimer.Tick += (s, e) => { _countTimer.Stop(); UpdateLiveCount(); };

            _elemCountTimer = new System.Windows.Forms.Timer { Interval = 250 };
            _elemCountTimer.Tick += (s, e) => { _elemCountTimer.Stop(); UpdateElemLiveCount(); };
        }

        // ==================== TAB 1: 前3表 ====================

        private Panel BuildTab1Panel()
        {
            Panel host = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(245, 247, 250) };

            TableLayoutPanel layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(0),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, S(130)));

            TableLayoutPanel inputPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(S(16), S(12), S(16), S(8)),
                Margin = new Padding(0),
                BackColor = Color.Transparent
            };
            inputPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            inputPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            inputPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            TableLayoutPanel inputHeader = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 4,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, S(8))
            };
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            Label lblInputTitle = new Label
            {
                Text = "粘贴交易员聊天记录（微信/QQ消息直接贴进来即可）：",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Margin = new Padding(0, S(5), S(10), S(4))
            };

            _lblDetectBadge = new Label
            {
                Text = "",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(37, 99, 235),
                Margin = new Padding(0, S(6), S(10), S(4))
            };

            Button btnPaste = CreateButton("粘贴剪贴板", Color.White, Color.FromArgb(31, 41, 55), S(104), S(30));
            btnPaste.Margin = new Padding(0, 0, S(8), 0);
            btnPaste.Click += (s, e) => { if (Clipboard.ContainsText()) { _txtInput.Text = Clipboard.GetText(); UpdateLiveCount(); } };

            Button btnClear = CreateButton("清空", Color.White, Color.FromArgb(107, 114, 128), S(72), S(30));
            btnClear.Margin = new Padding(0);
            btnClear.Click += (s, e) => { _txtInput.Clear(); UpdateLiveCount(); };

            inputHeader.Controls.Add(lblInputTitle, 0, 0);
            inputHeader.Controls.Add(_lblDetectBadge, 1, 0);
            inputHeader.Controls.Add(btnPaste, 2, 0);
            inputHeader.Controls.Add(btnClear, 3, 0);

            _txtInput = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                AcceptsTab = true,
                AcceptsReturn = true,
                Font = new Font("Consolas", 10.5f),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(0)
            };
            _txtInput.TextChanged += (s, e) => { _countTimer.Stop(); _countTimer.Start(); };

            inputPanel.Controls.Add(inputHeader, 0, 0);
            inputPanel.Controls.Add(_txtInput, 0, 1);

            TableLayoutPanel actionBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 1,
                Padding = new Padding(S(16), S(10), S(16), S(10)),
                Margin = new Padding(0),
                BackColor = Color.White
            };
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(226, 232, 240)))
                {
                    e.Graphics.DrawLine(p, 0, 0, actionBar.Width, 0);
                    e.Graphics.DrawLine(p, 0, actionBar.Height - 1, actionBar.Width, actionBar.Height - 1);
                }
            };

            FlowLayoutPanel leftChecks = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(8), S(12), S(4))
            };

            _chkAutoSave = new CheckBox { Text = "写入后自动保存 Excel", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85), Margin = new Padding(0, 0, S(18), 0) };
            _chkAutoSave.CheckedChanged += (s, e) => SyncAutoSaveFrom(true);

            _chkClearAfterWrite = new CheckBox { Text = "写入成功后清空输入框", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85), Margin = new Padding(0, 0, S(18), 0) };
            _chkClearAfterWrite.CheckedChanged += (s, e) => SyncClearAfterWriteFrom(true);

            _chkDailyAutoClear = new CheckBox { Text = "日初自动清空前3表", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85), Margin = new Padding(0) };
            _chkDailyAutoClear.CheckedChanged += (s, e) => SaveSettings();

            leftChecks.Controls.Add(_chkAutoSave);
            leftChecks.Controls.Add(_chkClearAfterWrite);
            leftChecks.Controls.Add(_chkDailyAutoClear);

            FlowLayoutPanel rightButtons = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };

            _btnClearSheets = CreateButton("清空前3表", Color.White, Color.FromArgb(107, 114, 128), S(104), S(40));
            _btnClearSheets.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            _btnClearSheets.Margin = new Padding(0, 0, S(10), 0);
            _btnClearSheets.Click += (s, e) => ExecuteManualClearSheets();

            _btnPasteAndWrite = CreateButton("粘贴并写入", Color.White, Color.FromArgb(17, 24, 39), S(132), S(40));
            _btnPasteAndWrite.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            _btnPasteAndWrite.Margin = new Padding(0, 0, S(10), 0);
            _btnPasteAndWrite.Click += (s, e) => ExecuteWriteExcel(true);

            _btnWriteExcel = CreateButton("一键写入 Excel", Color.FromArgb(24, 24, 27), Color.White, S(162), S(40));
            _btnWriteExcel.Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold);
            _btnWriteExcel.Margin = new Padding(0);
            _btnWriteExcel.Click += (s, e) => ExecuteWriteExcel(false);

            rightButtons.Controls.Add(_btnClearSheets);
            rightButtons.Controls.Add(_btnPasteAndWrite);
            rightButtons.Controls.Add(_btnWriteExcel);

            actionBar.Controls.Add(leftChecks, 0, 0);
            actionBar.Controls.Add(rightButtons, 1, 0);

            TableLayoutPanel logPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(S(16), S(8), S(16), S(12)),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };
            logPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            logPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            logPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            Label lblLogTitle = new Label
            {
                Text = "写入记录（追加写入前 3 个 Sheet，保留所有 iFinD 公式与宏；固收平台与末表不动）：",
                AutoSize = true,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Microsoft YaHei UI", 9f),
                Margin = new Padding(0, 0, 0, S(4))
            };

            _txtLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = Color.FromArgb(30, 41, 59),
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Microsoft YaHei UI", 9f),
                Text = "就绪：请粘贴交易员消息后点击「一键写入 Excel」（或直接点「粘贴并直接写入」）。",
                Margin = new Padding(0)
            };

            logPanel.Controls.Add(lblLogTitle, 0, 0);
            logPanel.Controls.Add(_txtLog, 0, 1);

            layout.Controls.Add(inputPanel, 0, 0);
            layout.Controls.Add(actionBar, 0, 1);
            layout.Controls.Add(logPanel, 0, 2);
            host.Controls.Add(layout);
            return host;
        }

        // ==================== TAB 2: 末表 Sheet2 ====================

        private Panel BuildTab2Panel()
        {
            Panel host = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(245, 247, 250) };

            TableLayoutPanel layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(0),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, S(130)));

            TableLayoutPanel inputPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(S(16), S(12), S(16), S(8)),
                Margin = new Padding(0),
                BackColor = Color.Transparent
            };
            inputPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            inputPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            inputPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            TableLayoutPanel inputHeader = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 4,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, S(8))
            };
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            Label lblTitle = new Label
            {
                Text = "粘贴要素列（支持 3 列或带人名 4 列，直接从 Excel 复制粘贴，保留空行对齐）：",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Margin = new Padding(0, S(5), S(10), S(4))
            };

            _lblElemDetectBadge = new Label
            {
                Text = "",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 118, 110),
                Margin = new Padding(0, S(6), S(10), S(4))
            };

            Button btnPaste = CreateButton("粘贴剪贴板", Color.White, Color.FromArgb(31, 41, 55), S(104), S(30));
            btnPaste.Margin = new Padding(0, 0, S(8), 0);
            btnPaste.Click += (s, e) => { if (Clipboard.ContainsText()) { _txtElemInput.Text = Clipboard.GetText(); UpdateElemLiveCount(); } };

            Button btnClear = CreateButton("清空", Color.White, Color.FromArgb(107, 114, 128), S(72), S(30));
            btnClear.Margin = new Padding(0);
            btnClear.Click += (s, e) => { _txtElemInput.Clear(); UpdateElemLiveCount(); };

            inputHeader.Controls.Add(lblTitle, 0, 0);
            inputHeader.Controls.Add(_lblElemDetectBadge, 1, 0);
            inputHeader.Controls.Add(btnPaste, 2, 0);
            inputHeader.Controls.Add(btnClear, 3, 0);

            _txtElemInput = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                AcceptsTab = true,
                AcceptsReturn = true,
                Font = new Font("Consolas", 10.5f),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(0)
            };
            _txtElemInput.TextChanged += (s, e) => { _elemCountTimer.Stop(); _elemCountTimer.Start(); };

            inputPanel.Controls.Add(inputHeader, 0, 0);
            inputPanel.Controls.Add(_txtElemInput, 0, 1);

            TableLayoutPanel actionBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 1,
                Padding = new Padding(S(16), S(10), S(16), S(10)),
                Margin = new Padding(0),
                BackColor = Color.White
            };
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(226, 232, 240)))
                {
                    e.Graphics.DrawLine(p, 0, 0, actionBar.Width, 0);
                    e.Graphics.DrawLine(p, 0, actionBar.Height - 1, actionBar.Width, actionBar.Height - 1);
                }
            };

            FlowLayoutPanel leftChecks = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(8), S(12), S(4))
            };

            _chkElemClearBeforeWrite = new CheckBox { Text = "写入前清空末表旧数据", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85), Margin = new Padding(0, 0, S(18), 0) };
            _chkElemAutoSave = new CheckBox { Text = "写入后自动保存 Excel", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85), Margin = new Padding(0, 0, S(18), 0) };
            _chkElemAutoSave.CheckedChanged += (s, e) => SyncAutoSaveFrom(false);
            _chkElemClearInputAfterWrite = new CheckBox { Text = "写入成功后清空输入框", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85), Margin = new Padding(0) };
            _chkElemClearInputAfterWrite.CheckedChanged += (s, e) => SyncClearAfterWriteFrom(false);

            leftChecks.Controls.Add(_chkElemClearBeforeWrite);
            leftChecks.Controls.Add(_chkElemAutoSave);
            leftChecks.Controls.Add(_chkElemClearInputAfterWrite);

            FlowLayoutPanel rightButtons = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Right,
                Margin = new Padding(0)
            };

            _btnClearLastSheet = CreateButton("清空末表", Color.White, Color.FromArgb(107, 114, 128), S(90), S(40));
            _btnClearLastSheet.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            _btnClearLastSheet.Margin = new Padding(0, 0, S(8), 0);
            _btnClearLastSheet.Click += (s, e) => ExecuteManualClearLastSheet();

            _btnPasteAndWriteElem = CreateButton("粘贴并写入", Color.White, Color.FromArgb(17, 24, 39), S(124), S(40));
            _btnPasteAndWriteElem.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            _btnPasteAndWriteElem.Margin = new Padding(0, 0, S(8), 0);
            _btnPasteAndWriteElem.Click += (s, e) => ExecuteWriteElementSheet(true);

            _btnWriteElem = CreateButton("一键生成末表", Color.FromArgb(24, 24, 27), Color.White, S(144), S(40));
            _btnWriteElem.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            _btnWriteElem.Margin = new Padding(0, 0, S(8), 0);
            _btnWriteElem.Click += (s, e) => ExecuteWriteElementSheet(false);

            _btnSyncToTab3 = CreateButton("同步到③出表 →", Color.White, Color.FromArgb(17, 24, 39), S(142), S(40));
            _btnSyncToTab3.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            _btnSyncToTab3.Margin = new Padding(0);
            _btnSyncToTab3.Click += (s, e) => ExecuteSyncTab2ToTab3();

            rightButtons.Controls.Add(_btnClearLastSheet);
            rightButtons.Controls.Add(_btnPasteAndWriteElem);
            rightButtons.Controls.Add(_btnWriteElem);
            rightButtons.Controls.Add(_btnSyncToTab3);

            actionBar.Controls.Add(leftChecks, 0, 0);
            actionBar.Controls.Add(rightButtons, 1, 0);

            TableLayoutPanel logPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(S(16), S(8), S(16), S(12)),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };
            logPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            logPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            logPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            Label lblLogTitle = new Label
            {
                Text = "生成结果（写入末表 Sheet2，统一微软雅黑 10 号字；仅银行间 T+1 写 (+1)；写入后自动选中 E:L 列方便直接复制）：",
                AutoSize = true,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Microsoft YaHei UI", 9f),
                Margin = new Padding(0, 0, 0, S(4))
            };

            _txtElemLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = Color.FromArgb(30, 41, 59),
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Microsoft YaHei UI", 9f),
                Text = "就绪：请复制交易员的前三列（或带人名四列）后点击「粘贴并写入末表」或「一键生成末表」。",
                Margin = new Padding(0)
            };

            logPanel.Controls.Add(lblLogTitle, 0, 0);
            logPanel.Controls.Add(_txtElemLog, 0, 1);

            layout.Controls.Add(inputPanel, 0, 0);
            layout.Controls.Add(actionBar, 0, 1);
            layout.Controls.Add(logPanel, 0, 2);
            host.Controls.Add(layout);
            return host;
        }

        // ==================== TAB 3: 日日盈委外汇总出表 (T+1) ====================

        private Panel BuildTab3Panel()
        {
            Panel host = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(245, 247, 250) };

            TableLayoutPanel layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 5,
                Padding = new Padding(S(16), S(10), S(16), S(12)),
                Margin = new Padding(0),
                BackColor = Color.FromArgb(245, 247, 250)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // Row 0: Drop Zone
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // Row 1: Settings Card
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // Row 2: Action Bar
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));      // Row 3: Status Banner
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // Row 4: Rich Log

            // Row 0: Drop Zone Card
            _dropBox = new Panel
            {
                Dock = DockStyle.Top,
                Height = S(76),
                BackColor = Color.FromArgb(247, 247, 248),
                Padding = new Padding(S(14), S(10), S(14), S(10)),
                Margin = new Padding(0, 0, 0, S(10)),
                AllowDrop = true
            };
            _dropBox.Paint += (s, e) =>
            {
                Color bc = string.IsNullOrEmpty(_rrSourcePath) ? Color.FromArgb(209, 213, 219) : Color.FromArgb(16, 185, 129);
                UiTheme.DrawRoundedRect(e.Graphics, new Rectangle(0, 0, _dropBox.Width, _dropBox.Height), S(10), Color.White, bc, 1.2f);
            };
            _dropBox.DragEnter += OnFormDragEnter;
            _dropBox.DragDrop += OnFormDragDrop;

            TableLayoutPanel dropInner = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2,
                BackColor = Color.Transparent
            };
            dropInner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            dropInner.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            dropInner.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            dropInner.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblDropMain = new Label
            {
                Text = "请将【每日数据录入模板.xlsx】直接拖入本窗口（或点击右侧选择文件）",
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 10.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(17, 24, 39),
                BackColor = Color.Transparent,
                Margin = new Padding(0, S(2), 0, S(2))
            };
            _lblDropSub = new Label
            {
                Text = "支持 .xlsx / .xlsm · 拖入后保留窗口方便确认日期与目标文件夹",
                AutoSize = true,
                Font = new Font("Microsoft YaHei UI", 9f),
                ForeColor = Color.FromArgb(71, 85, 105),
                BackColor = Color.Transparent,
                Margin = new Padding(0)
            };

            Button btnBrowseRr = CreateButton("选择模板文件...", Color.White, Color.FromArgb(30, 41, 59), S(124), S(34));
            btnBrowseRr.Anchor = AnchorStyles.Right;
            btnBrowseRr.Click += (s, e) => BrowseRiriyingSource();

            dropInner.Controls.Add(_lblDropMain, 0, 0);
            dropInner.Controls.Add(_lblDropSub, 0, 1);
            dropInner.Controls.Add(btnBrowseRr, 1, 0);
            dropInner.SetRowSpan(btnBrowseRr, 2);
            _dropBox.Controls.Add(dropInner);

            // Row 1: Date & Output Settings Card
            TableLayoutPanel card = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 3,
                RowCount = 4,
                Padding = new Padding(S(14), S(10), S(14), S(10)),
                Margin = new Padding(0, 0, 0, S(8)),
                BackColor = Color.White
            };
            card.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            card.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            card.Paint += (s, e) =>
            {
                using (Pen p = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawRectangle(p, 0, 0, card.Width - 1, card.Height - 1);
            };

            DateTime today = DateTime.Today;
            DateTime t1Def = RiriyingExporter.NextWorkday(today);

            Label lblDates = new Label { Text = "交易日期：", AutoSize = true, Anchor = AnchorStyles.Left, Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold), Margin = new Padding(0, S(5), S(8), S(5)) };

            FlowLayoutPanel dateRow = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = true, Margin = new Padding(0, S(2), 0, S(4)) };
            dateRow.Controls.Add(new Label { Text = "T日：", AutoSize = true, Margin = new Padding(0, S(4), S(2), 0) });
            _txtRrTDate = new TextBox { Width = S(106), Text = today.ToString("yyyy-MM-dd"), BorderStyle = BorderStyle.FixedSingle };
            _txtRrTDate.TextChanged += (s, e) => OnRrTDateChanged();
            dateRow.Controls.Add(_txtRrTDate);

            _lblRrTHint = new Label { AutoSize = true, ForeColor = Color.FromArgb(29, 78, 216), Margin = new Padding(S(4), S(4), S(16), 0) };
            dateRow.Controls.Add(_lblRrTHint);

            dateRow.Controls.Add(new Label { Text = "T+1目标工作日：", AutoSize = true, Margin = new Padding(0, S(4), S(2), 0) });
            _txtRrT1Date = new TextBox { Width = S(106), Text = t1Def.ToString("yyyy-MM-dd"), BorderStyle = BorderStyle.FixedSingle };
            _txtRrT1Date.TextChanged += (s, e) => UpdateRrDateHints();
            dateRow.Controls.Add(_txtRrT1Date);

            _lblRrT1Hint = new Label { AutoSize = true, ForeColor = Color.FromArgb(21, 128, 61), Margin = new Padding(S(4), S(4), 0, 0) };
            dateRow.Controls.Add(_lblRrT1Hint);

            Label lblOut = new Label { Text = "目标文件夹：", AutoSize = true, Anchor = AnchorStyles.Left, Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold), Margin = new Padding(0, S(5), S(8), S(5)) };
            _txtRrOutDir = new TextBox { Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(0, S(3), S(8), S(3)) };
            Button btnChooseOut = CreateButton("选择目录...", Color.FromArgb(241, 245, 249), Color.FromArgb(30, 41, 59), S(98), S(30));
            btnChooseOut.Click += (s, e) =>
            {
                using (FolderBrowserDialog fbd = new FolderBrowserDialog())
                {
                    fbd.Description = "选择母文件夹所在的目标文件夹";
                    if (Directory.Exists(_txtRrOutDir.Text.Trim())) fbd.SelectedPath = _txtRrOutDir.Text.Trim();
                    if (fbd.ShowDialog(this) == DialogResult.OK) _txtRrOutDir.Text = fbd.SelectedPath;
                }
            };

            _lblRrFolderPreview = new Label { AutoSize = true, ForeColor = Color.FromArgb(71, 85, 105), Font = new Font("Microsoft YaHei UI", 9f), Margin = new Padding(0, S(2), 0, S(4)) };

            FlowLayoutPanel opts = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = new Padding(0, S(2), 0, 0) };
            _chkRrAutoIfind = new CheckBox { Text = "生成前自动打开后台 Excel 加载 iFinD 插件并等待数据计算完毕（推荐）", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85) };
            _chkRrEnableFilter = new CheckBox { Text = "自动筛选 T+1 头寸（T日存单分销/T+1买卖 + T+1日非存单分销缴款/T+0买卖；清算速度空默认T+0）", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85) };
            _chkRrSortDesc = new CheckBox { Text = "每个分区内按【账户名】降序排列（同时自动清除户名前后空格）", Checked = true, AutoSize = true, ForeColor = Color.FromArgb(51, 65, 85) };
            opts.Controls.Add(_chkRrAutoIfind);
            opts.Controls.Add(_chkRrEnableFilter);
            opts.Controls.Add(_chkRrSortDesc);

            card.Controls.Add(lblDates, 0, 0);
            card.Controls.Add(dateRow, 1, 0);
            card.SetColumnSpan(dateRow, 2);
            card.Controls.Add(lblOut, 0, 1);
            card.Controls.Add(_txtRrOutDir, 1, 1);
            card.Controls.Add(btnChooseOut, 2, 1);
            card.Controls.Add(_lblRrFolderPreview, 1, 2);
            card.SetColumnSpan(_lblRrFolderPreview, 2);
            card.Controls.Add(opts, 1, 3);
            card.SetColumnSpan(opts, 2);

            // Row 2: Action Buttons
            TableLayoutPanel actBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, S(8))
            };
            actBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            actBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            FlowLayoutPanel leftActs = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false };
            _btnRrRun = CreateButton("生成 T+1 汇总表", Color.FromArgb(24, 24, 27), Color.White, S(172), S(40));
            _btnRrRun.Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold);
            _btnRrRun.Margin = new Padding(0, 0, S(8), 0);
            _btnRrRun.Click += (s, e) => StartRiriyingExport();

            _btnRrCancel = CreateButton("取消", Color.White, Color.FromArgb(107, 114, 128), S(72), S(40));
            _btnRrCancel.Enabled = false;
            _btnRrCancel.Margin = new Padding(0, 0, S(8), 0);
            _btnRrCancel.Click += (s, e) => CancelRiriyingExport();

            Button btnRules = CreateButton("分表规则", Color.White, Color.FromArgb(31, 41, 55), S(98), S(40));
            btnRules.Margin = new Padding(0, 0, S(8), 0);
            btnRules.Click += (s, e) => OpenRiriyingRulesEditor();

            Button btnMatch = CreateButton("汇总表核对 (Match)", Color.White, Color.FromArgb(17, 24, 39), S(162), S(40));
            btnMatch.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            btnMatch.Margin = new Padding(0);
            btnMatch.Click += (s, e) => OpenSummaryMatchDialog();

            leftActs.Controls.Add(_btnRrRun);
            leftActs.Controls.Add(_btnRrCancel);
            leftActs.Controls.Add(btnRules);
            leftActs.Controls.Add(btnMatch);

            _btnRrOpenDir = CreateButton("打开母文件夹", Color.White, Color.FromArgb(31, 41, 55), S(118), S(40));
            _btnRrOpenDir.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            _btnRrOpenDir.Enabled = false;
            _btnRrOpenDir.Click += (s, e) =>
            {
                string tgt = !string.IsNullOrEmpty(_rrLastOutputDir) ? _rrLastOutputDir : _txtRrOutDir.Text.Trim();
                if (!string.IsNullOrEmpty(tgt) && Directory.Exists(tgt))
                {
                    try { Process.Start("explorer.exe", tgt); } catch { }
                }
            };

            actBar.Controls.Add(leftActs, 0, 0);
            actBar.Controls.Add(_btnRrOpenDir, 1, 0);

            // Row 3: Status Banner
            _lblRrStatusBanner = new Label
            {
                Dock = DockStyle.Top,
                AutoSize = false,
                Height = S(34),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(S(10), 0, S(10), 0),
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85),
                BackColor = Color.FromArgb(226, 232, 240),
                Text = "状态：等待拖入或选择【每日数据录入模板.xlsx】...",
                Margin = new Padding(0, 0, 0, S(8))
            };

            // Row 4: Rich Log
            _rtbRrLog = new RichTextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Microsoft YaHei UI", 9.5f),
                Margin = new Padding(0)
            };
            AppendRrLog("就绪：将【每日数据录入模板.xlsx】直接拖入本窗口，确认 T日/T+1日 与目标文件夹后，点击「▶ 一键生成 T+1 汇总表」。\r\n", Color.FromArgb(51, 65, 85), false);

            layout.Controls.Add(_dropBox, 0, 0);
            layout.Controls.Add(card, 0, 1);
            layout.Controls.Add(actBar, 0, 2);
            layout.Controls.Add(_lblRrStatusBanner, 0, 3);
            layout.Controls.Add(_rtbRrLog, 0, 4);
            host.Controls.Add(layout);

            UpdateRrDateHints();
            return host;
        }

        // ==================== Tab Switching & Drag-Drop ====================

        private void SwitchTab(int tabIndex)
        {
            _activeTab = tabIndex;
            _topCard.Visible = (tabIndex == 0 || tabIndex == 1);
            _tab1Container.Visible = (tabIndex == 0);
            _tab2Container.Visible = (tabIndex == 1);
            _tab3Container.Visible = (tabIndex == 2);

            StyleTabButton(_btnTab1, tabIndex == 0, Color.FromArgb(24, 24, 27));
            StyleTabButton(_btnTab2, tabIndex == 1, Color.FromArgb(24, 24, 27));
            StyleTabButton(_btnTab3, tabIndex == 2, Color.FromArgb(24, 24, 27));

            if (tabIndex == 0) _txtInput.Focus();
            else if (tabIndex == 1) _txtElemInput.Focus();
        }

        private void OnFormDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0)
                {
                    string ext = Path.GetExtension(files[0]).ToLowerInvariant();
                    if (ext == ".xlsx" || ext == ".xlsm")
                    {
                        e.Effect = DragDropEffects.Copy;
                        return;
                    }
                }
            }
            e.Effect = DragDropEffects.None;
        }

        private void OnFormDragDrop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files == null || files.Length == 0) return;

            string f = files[0];
            string ext = Path.GetExtension(f).ToLowerInvariant();
            if (ext != ".xlsx" && ext != ".xlsm")
            {
                MessageBox.Show(this, "请拖入 Excel 文件（.xlsx 或 .xlsm）。", "文件类型不支持", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (_activeTab == 2 || ext == ".xlsx")
            {
                HandleIncomingRiriyingFile(f);
                SwitchTab(2);
            }
            else
            {
                _txtExcelPath.Text = f;
                SavePath(f);
                RefreshExcelConnection();
            }
        }

        // ==================== Tab 3 (日日盈委外汇总) Logic ====================

        private void AutoDetectSiblingRiriyingTemplate()
        {
            try
            {
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string sibling = Path.Combine(exeDir, "每日数据录入模板.xlsx");
                if (File.Exists(sibling))
                {
                    HandleIncomingRiriyingFile(sibling);
                }
            }
            catch { }
        }

        private void BrowseRiriyingSource()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "选择日日盈【每日数据录入模板.xlsx】";
                ofd.Filter = "Excel 文件 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有文件 (*.*)|*.*";
                if (!string.IsNullOrEmpty(_rrSourcePath) && Directory.Exists(Path.GetDirectoryName(_rrSourcePath)))
                    ofd.InitialDirectory = Path.GetDirectoryName(_rrSourcePath);
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    HandleIncomingRiriyingFile(ofd.FileName);
                }
            }
        }

        private void HandleIncomingRiriyingFile(string path)
        {
            _rrSourcePath = path;
            if (string.IsNullOrWhiteSpace(_txtRrOutDir.Text))
            {
                _txtRrOutDir.Text = Path.GetDirectoryName(path);
            }
            string fname = Path.GetFileName(path);
            _dropBox.BackColor = Color.FromArgb(236, 253, 245);
            _dropBox.Invalidate();
            _lblDropMain.Text = "✔ 已加载模板：" + fname;
            _lblDropMain.ForeColor = Color.FromArgb(6, 95, 70);
            _lblDropSub.Text = "路径：" + path + "（可直接拖入新文件替换）";
            _lblDropSub.ForeColor = Color.FromArgb(4, 120, 87);
            SetRrStatus(string.Format("已加载【{0}】，确认日期与目标文件夹后点击「▶ 一键生成 T+1 汇总表」。", fname), "info");
        }

        private void OnRrTDateChanged()
        {
            if (_updatingRrDates) return;
            DateTime? td = RiriyingExporter.ParseUserDate(_txtRrTDate.Text);
            if (td.HasValue)
            {
                _updatingRrDates = true;
                try
                {
                    _txtRrT1Date.Text = RiriyingExporter.NextWorkday(td.Value).ToString("yyyy-MM-dd");
                }
                finally { _updatingRrDates = false; }
            }
            UpdateRrDateHints();
        }

        private void UpdateRrDateHints()
        {
            DateTime? td = RiriyingExporter.ParseUserDate(_txtRrTDate.Text);
            DateTime? t1d = RiriyingExporter.ParseUserDate(_txtRrT1Date.Text, td);
            _lblRrTHint.Text = td.HasValue ? ("(" + WeekdayCn[(int)td.Value.DayOfWeek] + ")") : "(格式如 2026-12-25)";
            if (t1d.HasValue)
            {
                string prefix = RiriyingExporter.FormatDatePrefix(t1d.Value);
                string folder = RiriyingExporter.FormatParentFolderName(t1d.Value);
                _lblRrT1Hint.Text = string.Format("({0} · 文件前缀 {1})", WeekdayCn[(int)t1d.Value.DayOfWeek], prefix);
                _lblRrFolderPreview.Text = "↳ 将在目标文件夹下新建母文件夹：【" + folder + "】并放入有数据的子表";
            }
            else
            {
                _lblRrT1Hint.Text = "(格式如 2026-12-28)";
                _lblRrFolderPreview.Text = "";
            }
        }

        private void SetRrStatus(string text, string kind)
        {
            Color fg = Color.FromArgb(51, 65, 85);
            Color bg = Color.FromArgb(226, 232, 240);
            if (kind == "info") { fg = Color.FromArgb(30, 64, 175); bg = Color.FromArgb(239, 246, 255); }
            else if (kind == "running") { fg = Color.FromArgb(146, 64, 14); bg = Color.FromArgb(254, 243, 199); }
            else if (kind == "done") { fg = Color.FromArgb(6, 95, 70); bg = Color.FromArgb(209, 250, 229); }
            else if (kind == "warn") { fg = Color.FromArgb(154, 52, 18); bg = Color.FromArgb(255, 237, 213); }
            else if (kind == "error") { fg = Color.FromArgb(153, 27, 27); bg = Color.FromArgb(254, 226, 226); }

            _lblRrStatusBanner.Text = text;
            _lblRrStatusBanner.ForeColor = fg;
            _lblRrStatusBanner.BackColor = bg;
        }

        private void AppendRrLog(string text, Color color, bool bold)
        {
            _rtbRrLog.SelectionStart = _rtbRrLog.TextLength;
            _rtbRrLog.SelectionLength = 0;
            _rtbRrLog.SelectionColor = color;
            _rtbRrLog.SelectionFont = new Font("Microsoft YaHei UI", 9.5f, bold ? FontStyle.Bold : FontStyle.Regular);
            _rtbRrLog.AppendText(text);
            _rtbRrLog.ScrollToCaret();
        }

        private void OpenRiriyingRulesEditor()
        {
            using (RulesEditorForm dlg = new RulesEditorForm(_ririyingRules, newRules =>
            {
                _ririyingRules = newRules;
                AppendRrLog(string.Format("\r\n[配置] 已更新分表规则（共 {0} 条），保存于 {1}\r\n", newRules.Count, RiriyingRules.GetRulesPath()),
                    Color.FromArgb(21, 128, 61), true);
            }, _dpiScale))
            {
                dlg.ShowDialog(this);
            }
        }

        private void OpenSummaryMatchDialog()
        {
            string defaultDir = _rrLastOutputDir;
            if (string.IsNullOrEmpty(defaultDir) || !Directory.Exists(defaultDir))
            {
                string outBase = _txtRrOutDir.Text.Trim();
                DateTime? t1 = RiriyingExporter.ParseUserDate(_txtRrT1Date.Text.Trim(), DateTime.Today);
                if (!string.IsNullOrEmpty(outBase) && t1.HasValue)
                {
                    string cand = Path.Combine(outBase, RiriyingExporter.FormatParentFolderName(t1.Value));
                    if (Directory.Exists(cand)) defaultDir = cand;
                }
            }
            using (SummaryMatchForm dlg = new SummaryMatchForm(defaultDir))
            {
                dlg.ShowDialog(this);
            }
        }

        private void StartRiriyingExport()
        {
            if (string.IsNullOrEmpty(_rrSourcePath) || !File.Exists(_rrSourcePath))
            {
                MessageBox.Show(this, "请先拖入或选择【每日数据录入模板.xlsx】。", "尚未选择文件", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            DateTime? tDate = RiriyingExporter.ParseUserDate(_txtRrTDate.Text);
            DateTime? t1Date = RiriyingExporter.ParseUserDate(_txtRrT1Date.Text, tDate);
            if (!tDate.HasValue || !t1Date.HasValue)
            {
                MessageBox.Show(this, "请正确填写【T日】和【T+1日】，格式如 2026-12-25 或 12.25。", "日期格式有误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (t1Date.Value <= tDate.Value)
            {
                if (MessageBox.Show(this, string.Format("T+1日({0:yyyy-MM-dd}) 不晚于 T日({1:yyyy-MM-dd})，确定继续吗？", t1Date.Value, tDate.Value),
                    "日期确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;
            }

            string outDir = _txtRrOutDir.Text.Trim();
            if (string.IsNullOrEmpty(outDir))
            {
                outDir = Path.GetDirectoryName(_rrSourcePath);
                _txtRrOutDir.Text = outDir;
            }

            string src = _rrSourcePath;
            string datePrefix = RiriyingExporter.FormatDatePrefix(t1Date.Value);
            string parentFolder = Path.Combine(outDir, RiriyingExporter.FormatParentFolderName(t1Date.Value));
            bool autoIfind = _chkRrAutoIfind.Checked;
            bool enableFilter = _chkRrEnableFilter.Checked;
            bool sortDesc = _chkRrSortDesc.Checked;
            List<DispatchRule> rulesCopy = new List<DispatchRule>();
            foreach (DispatchRule r in _ririyingRules) rulesCopy.Add(r.Clone());

            _rrCancelRequested = false;
            _rrIsRunning = true;
            _btnRrRun.Enabled = false;
            _btnRrCancel.Enabled = true;
            SetRrStatus("正在筛选 T+1 头寸并生成子表，如遇卡顿可随时点击「■ 取消」...", "running");
            _rtbRrLog.Clear();
            AppendRrLog(string.Format("源文件：{0}\r\nT日：{1:yyyy-MM-dd} ({2})  →  T+1目标头寸日：{3:yyyy-MM-dd} ({4})\r\n母文件夹：{5}\r\n\r\n",
                src, tDate.Value, WeekdayCn[(int)tDate.Value.DayOfWeek], t1Date.Value, WeekdayCn[(int)t1Date.Value.DayOfWeek], parentFolder),
                Color.FromArgb(30, 41, 59), false);

            Thread worker = new Thread(() =>
            {
                try
                {
                    string effectiveSrc = src;
                    if (autoIfind)
                    {
                        bool allReady;
                        string refreshMsg;
                        effectiveSrc = _ririyingExporter.RefreshExcelWithIfind(
                            src, "原数据", 60,
                            msg => BeginInvoke(new Action(() =>
                            {
                                SetRrStatus(msg, "running");
                                AppendRrLog("[iFinD] " + msg + "\r\n", Color.FromArgb(100, 116, 139), false);
                            })),
                            () => _rrCancelRequested,
                            out allReady,
                            out refreshMsg);
                    }

                    if (_rrCancelRequested)
                    {
                        BeginInvoke(new Action(OnRiriyingCancelled));
                        return;
                    }

                    BeginInvoke(new Action(() => SetRrStatus("iFinD 数据已就绪，正在生成 T+1 子表...", "running")));
                    RiriyingExportReport report = _ririyingExporter.RunExport(
                        effectiveSrc, outDir, datePrefix, rulesCopy, sortDesc, "原数据", enableFilter, tDate.Value, t1Date.Value);

                    if (_rrCancelRequested)
                    {
                        BeginInvoke(new Action(OnRiriyingCancelled));
                        return;
                    }

                    BeginInvoke(new Action(() => OnRiriyingDone(report)));
                }
                catch (Exception ex)
                {
                    BeginInvoke(new Action(() => OnRiriyingError(ex)));
                }
            });
            worker.IsBackground = true;
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void CancelRiriyingExport()
        {
            if (_rrIsRunning)
            {
                _rrCancelRequested = true;
                _btnRrCancel.Enabled = false;
                SetRrStatus("正在取消并安全关闭后台 Excel，请稍候...", "warn");
                AppendRrLog("\r\n[取消] 用户点击了取消，正在中止任务...\r\n", Color.FromArgb(180, 83, 9), false);
            }
        }

        private void OnRiriyingCancelled()
        {
            _rrIsRunning = false;
            _btnRrRun.Enabled = true;
            _btnRrCancel.Enabled = false;
            SetRrStatus("已取消本次生成，你可以修改表格后重新拖入或再次点击生成。", "warn");
            AppendRrLog("[已取消] 本次任务已安全停止。\r\n", Color.FromArgb(180, 83, 9), true);
        }

        private void OnRiriyingDone(RiriyingExportReport report)
        {
            _rrIsRunning = false;
            _btnRrRun.Enabled = true;
            _btnRrCancel.Enabled = false;
            _rrLastOutputDir = report.OutputDir;
            _btnRrOpenDir.Enabled = true;

            Color cTitle = Color.FromArgb(26, 54, 93);
            Color cOk = Color.FromArgb(21, 128, 61);
            Color cWarn = Color.FromArgb(180, 83, 9);
            Color cErr = Color.FromArgb(185, 28, 28);
            Color cMuted = Color.FromArgb(100, 116, 139);
            Color cText = Color.FromArgb(30, 41, 59);

            AppendRrLog(string.Format("========== 输出完成：共生成 {0} 个 T+1 子表 ==========\r\n", report.GeneratedFiles.Count), cTitle, true);
            for (int i = 0; i < report.GeneratedFiles.Count; i++)
            {
                RiriyingFileSummary f = report.GeneratedFiles[i];
                List<string> secParts = new List<string>();
                foreach (KeyValuePair<string, int> kv in f.SectionCounts)
                {
                    secParts.Add((kv.Key == "NORMAL" ? "常规" : kv.Key) + ":" + kv.Value + "条");
                }
                AppendRrLog(string.Format("  {0}. {1}  [{2}]\r\n     命中 {3} 笔 → 合并后 {4} 行（{5}），合计金额：{6:#,##0.######} 万元\r\n",
                    i + 1, f.FileName, f.HasYield ? "含收益率" : "无收益率", f.RawCount, f.MergedCount, string.Join("，", secParts), f.TotalAmount), cText, false);
            }

            AppendRrLog("\r\n---------- 金额与笔数核对 ----------\r\n", cTitle, true);
            AppendRrLog(string.Format("  读取总交易：      {0} 笔，总金额：{1:#,##0.######} 万元\r\n", report.TotalReadRows, report.TotalReadAmount), cText, false);
            if (report.FilterEnabled)
                AppendRrLog(string.Format("  已自动排除非T+1： {0} 笔，金额：{1:#,##0.######} 万元\r\n", report.FilteredOutRows.Count, report.FilteredOutAmount), cMuted, false);
            AppendRrLog(string.Format("  纳入 T+1 头寸：   {0} 笔，总金额：{1:#,##0.######} 万元\r\n", report.TotalRawRows, report.TotalRawAmount), cText, false);
            AppendRrLog(string.Format("  已导出子表合计：  {0} 行，总金额：{1:#,##0.######} 万元\r\n", report.TotalOutputRows, report.TotalOutputAmount), cText, false);

            if (report.UnmatchedRows.Count > 0)
                AppendRrLog(string.Format("  未匹配（漏分）：  {0} 笔，总金额：{1:#,##0.######} 万元\r\n", report.UnmatchedRows.Count, report.UnmatchedAmount), cErr, true);

            if (report.AmountBalanced && report.UnmatchedRows.Count == 0)
                AppendRrLog("  ✔ 核对通过：纳入 T+1 头寸总金额与各导出子表总金额完全一致！\r\n", cOk, true);
            else if (report.AmountBalanced)
                AppendRrLog("  ⚠ 金额守恒，但存在未匹配规则的漏分记录，请人工核查下方明细！\r\n", cErr, true);
            else
                AppendRrLog("  ✘ 金额核对不一致，请检查原始数据！\r\n", cErr, true);

            if (report.FilteredOutRows.Count > 0)
            {
                AppendRrLog(string.Format("\r\n---------- 已自动排除的非 T+1 头寸明细（共 {0} 笔） ----------\r\n", report.FilteredOutRows.Count), cTitle, true);
                foreach (RiriyingFilteredOutRow item in report.FilteredOutRows)
                {
                    RiriyingTradeRow r = item.Row;
                    string dStr = r.TradeDate.HasValue ? r.TradeDate.Value.ToString("MM.dd") : "无日期";
                    AppendRrLog(string.Format("  - 第{0}行 | {1} | {2} | {3} | {4} | {5:#,##0.######}万 → 排除原因：{6}\r\n",
                        r.RowNum, dStr, r.Product, r.Direction, r.BondCode, r.Amount, item.Reason), cMuted, false);
                }
            }

            if (report.UnmatchedRows.Count > 0)
            {
                AppendRrLog("\r\n---------- ⚠ 漏分预警（未命中任何分表规则，需人工兜底） ----------\r\n", cErr, true);
                foreach (RiriyingTradeRow u in report.UnmatchedRows)
                {
                    AppendRrLog(string.Format("  - 原数据第 {0} 行 | 账户：{1} | 代码：{2} | 金额：{3:#,##0.######} 万元 | 备注：{4}\r\n",
                        u.RowNum, u.Product, u.BondCode, u.Amount, u.Remark), cErr, false);
                }
            }

            if (report.Warnings.Count > 0)
            {
                AppendRrLog(string.Format("\r\n---------- 提示与数据异常预警（共 {0} 条） ----------\r\n", report.Warnings.Count), cWarn, true);
                foreach (string w in report.Warnings)
                {
                    AppendRrLog("  ! " + w + "\r\n", cWarn, false);
                }
            }

            string folderBase = Path.GetFileName(report.OutputDir);
            if (report.UnmatchedRows.Count == 0 && report.Warnings.Count == 0)
            {
                SetRrStatus(string.Format("✔ 输出完成！共生成 {0} 个子表，已保存至【{1}】", report.GeneratedFiles.Count, folderBase), "done");
                MessageBox.Show(this,
                    string.Format("输出完成！\n\n已生成 {0} 个 T+1（{1}）子表\n纳入 T+1 头寸：{2} 笔（{3:#,##0.######} 万元）\n自动排除非 T+1：{4} 笔\n\n母文件夹路径：\n{5}",
                        report.GeneratedFiles.Count, report.DatePrefix, report.TotalRawRows, report.TotalOutputAmount, report.FilteredOutRows.Count, report.OutputDir),
                    "输出完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                SetRrStatus(string.Format("⚠ 输出完成（有 {0} 条漏分 / {1} 条预警，请查看下方日志）", report.UnmatchedRows.Count, report.Warnings.Count), "warn");
                MessageBox.Show(this,
                    string.Format("输出完成！已生成 {0} 个子表，\n但存在 {1} 条漏分记录、{2} 条预警，\n请在下方日志区核查！\n\n母文件夹路径：\n{3}",
                        report.GeneratedFiles.Count, report.UnmatchedRows.Count, report.Warnings.Count, report.OutputDir),
                    "输出完成（请查看预警）", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnRiriyingError(Exception ex)
        {
            _rrIsRunning = false;
            _btnRrRun.Enabled = true;
            _btnRrCancel.Enabled = false;
            SetRrStatus("✘ 输出失败：" + ex.Message, "error");
            AppendRrLog("\r\n[错误] 导出失败：" + ex.Message + "\r\n", Color.FromArgb(185, 28, 28), true);
            MessageBox.Show(this, "导出失败：\n\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        // ==================== Shared Styling & Tab 1/2 Helpers ====================

        private Button CreateTabButton(string text, int width, int height)
        {
            RoundedButton btn = new RoundedButton
            {
                Text = text,
                Width = width,
                Height = height,
                CornerRadius = height / 2,
                BorderSize = 1f,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold)
            };
            return btn;
        }

        private static void StyleTabButton(Button btn, bool active, Color accentColor)
        {
            RoundedButton rb = btn as RoundedButton;
            if (active)
            {
                btn.BackColor = accentColor;
                btn.ForeColor = Color.White;
                if (rb != null)
                {
                    rb.BorderColor = accentColor;
                    rb.BorderSize = 0f;
                }
            }
            else
            {
                btn.BackColor = Color.White;
                btn.ForeColor = Color.FromArgb(75, 85, 99);
                if (rb != null)
                {
                    rb.BorderColor = Color.FromArgb(229, 231, 235);
                    rb.BorderSize = 1f;
                }
            }
            btn.Invalidate();
        }

        private void SyncAutoSaveFrom(bool fromTab1)
        {
            if (_syncingCheckboxes) return;
            _syncingCheckboxes = true;
            try
            {
                if (fromTab1) _chkElemAutoSave.Checked = _chkAutoSave.Checked;
                else _chkAutoSave.Checked = _chkElemAutoSave.Checked;
            }
            finally { _syncingCheckboxes = false; }
        }

        private void SyncClearAfterWriteFrom(bool fromTab1)
        {
            if (_syncingCheckboxes) return;
            _syncingCheckboxes = true;
            try
            {
                if (fromTab1) _chkElemClearInputAfterWrite.Checked = _chkClearAfterWrite.Checked;
                else _chkClearAfterWrite.Checked = _chkElemClearInputAfterWrite.Checked;
            }
            finally { _syncingCheckboxes = false; }
        }

        private void SetActiveLog(string msg)
        {
            if (_activeTab == 0) _txtLog.Text = msg;
            else if (_activeTab == 1) _txtElemLog.Text = msg;
        }

        private static Button CreateButton(string text, Color backColor, Color foreColor, int width, int height)
        {
            bool isDark = (backColor.R < 60 && backColor.G < 60 && backColor.B < 60);
            RoundedButton btn = new RoundedButton
            {
                Text = text,
                Width = width,
                Height = height,
                BackColor = backColor,
                ForeColor = foreColor,
                CornerRadius = Math.Min(10, Math.Max(7, height / 4)),
                BorderColor = isDark ? backColor : Color.FromArgb(209, 213, 219),
                BorderSize = isDark ? 0f : 1f
            };
            return btn;
        }

        private void LoadSavedPath()
        {
            try
            {
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string siblingStart6 = Path.Combine(exeDir, "start6.xlsm");
                if (File.Exists(siblingStart6)) { _txtExcelPath.Text = siblingStart6; return; }
                string[] siblingXlsms = Directory.GetFiles(exeDir, "*.xlsm");
                if (siblingXlsms.Length > 0) { _txtExcelPath.Text = siblingXlsms[0]; return; }
            }
            catch { }

            try
            {
                if (File.Exists(_configPath))
                {
                    string saved = File.ReadAllText(_configPath, Encoding.UTF8).Trim();
                    if (!string.IsNullOrEmpty(saved) && File.Exists(saved)) _txtExcelPath.Text = saved;
                }
            }
            catch { }
        }

        private void SavePath(string path)
        {
            try { if (!string.IsNullOrEmpty(path)) File.WriteAllText(_configPath, path, Encoding.UTF8); }
            catch { }
        }

        private void LoadSettings()
        {
            try
            {
                if (File.Exists(_settingsPath))
                {
                    foreach (string line in File.ReadAllLines(_settingsPath, Encoding.UTF8))
                    {
                        if (line.StartsWith("DailyAutoClear=", StringComparison.OrdinalIgnoreCase))
                        {
                            string v = line.Substring("DailyAutoClear=".Length).Trim();
                            _chkDailyAutoClear.Checked = !string.Equals(v, "false", StringComparison.OrdinalIgnoreCase);
                        }
                    }
                }
            }
            catch { }
        }

        private void SaveSettings()
        {
            try { File.WriteAllText(_settingsPath, "DailyAutoClear=" + (_chkDailyAutoClear.Checked ? "true" : "false"), Encoding.UTF8); }
            catch { }
        }

        private bool HasClearedTodayForWorkbook(string excelPath)
        {
            try
            {
                if (!File.Exists(_dailyClearStatePath)) return false;
                string today = DateTime.Today.ToString("yyyy-MM-dd");
                string normPath = Path.GetFullPath(excelPath).ToLowerInvariant();
                foreach (string line in File.ReadAllLines(_dailyClearStatePath, Encoding.UTF8))
                {
                    if (line.Trim() == today + "|" + normPath) return true;
                }
            }
            catch { }
            return false;
        }

        private void MarkClearedTodayForWorkbook(string excelPath)
        {
            try
            {
                string today = DateTime.Today.ToString("yyyy-MM-dd");
                string normPath = Path.GetFullPath(excelPath).ToLowerInvariant();
                string entry = today + "|" + normPath;
                List<string> kept = new List<string>();
                if (File.Exists(_dailyClearStatePath))
                {
                    foreach (string line in File.ReadAllLines(_dailyClearStatePath, Encoding.UTF8))
                    {
                        string t = line.Trim();
                        if (t.StartsWith(today + "|") && t != entry) kept.Add(t);
                    }
                }
                kept.Add(entry);
                File.WriteAllLines(_dailyClearStatePath, kept.ToArray(), Encoding.UTF8);
            }
            catch { }
        }

        private void RunStartOfDayClearCheckIfNeeded()
        {
            if (!_chkDailyAutoClear.Checked) return;
            string excelPath = _txtExcelPath.Text.Trim();
            if (string.IsNullOrEmpty(excelPath) || !File.Exists(excelPath)) return;
            if (HasClearedTodayForWorkbook(excelPath)) return;

            bool modifiedToday = false;
            try { modifiedToday = File.GetLastWriteTime(excelPath).Date >= DateTime.Today; } catch { }

            if (modifiedToday)
            {
                DialogResult dr = MessageBox.Show(this,
                    string.Format("今日首次启动工具，但检测到「{0}」今天已有修改记录。\n\n是否仍要执行日初清空？（仅清空前3个Sheet录入数据，保留所有 iFinD 公式、固收平台及末表）",
                        Path.GetFileName(excelPath)),
                    "日初清空确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                if (dr != DialogResult.Yes)
                {
                    MarkClearedTodayForWorkbook(excelPath);
                    _txtLog.Text = string.Format("[{0:HH:mm:ss}] 今日已跳过日初清空，保留当前工作簿数据（如需清空可随时点击「清空前3表」）。", DateTime.Now);
                    return;
                }
            }

            ExecuteClearSheetsInternal(true);
        }

        private void ExecuteManualClearSheets()
        {
            string excelPath = _txtExcelPath.Text.Trim();
            if (string.IsNullOrEmpty(excelPath) || !File.Exists(excelPath))
            {
                MessageBox.Show(this, "请先选择有效的目标 Excel 文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            DialogResult dr = MessageBox.Show(this,
                string.Format("确定要清空「{0}」前3个Sheet的所有录入数据吗？\n\n说明：\n• 仅清空数据行（保留表头及全部 iFinD / 净价 / 结算公式）\n• 自动恢复 N 列结算日期公式为 TODAY()\n• 第4表「固收平台」与末表「Sheet2」完全不动",
                    Path.GetFileName(excelPath)),
                "确认清空前3表", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (dr != DialogResult.Yes) return;
            ExecuteClearSheetsInternal(false);
        }

        private void ExecuteClearSheetsInternal(bool isDailyAuto)
        {
            string excelPath = _txtExcelPath.Text.Trim();
            SetTab12ActionButtonsEnabled(false);
            Cursor prevCursor = Cursor;
            Cursor = Cursors.WaitCursor;
            try
            {
                string prefix = isDailyAuto ? "日初自动清空：" : "手动清空：";
                _txtLog.Text = prefix + "正在连接 Excel 并清空前3个Sheet...";
                Application.DoEvents();
                ClearResult res = _excelService.ClearFirstThreeSheets(excelPath, _chkAutoSave.Checked, !isDailyAuto, msg =>
                {
                    _txtLog.Text = prefix + msg;
                    Application.DoEvents();
                });
                MarkClearedTodayForWorkbook(excelPath);
                RefreshExcelConnection();
                string dateRestoreNote = res.RestoredDateFormulas > 0 ? string.Format("，已恢复 {0} 个N列日期公式", res.RestoredDateFormulas) : "";
                _txtLog.Text = string.Format("[{0:HH:mm:ss}] {1}完成 {2}（净价算价 清空{3}行 | 收益率算净价-总额 清空{4}行 | 行权收益率算净价-总额 清空{5}行，保留全部公式与第4、5表{6}）{7}",
                    DateTime.Now, isDailyAuto ? "日初自动清空" : "清空前3表", res.WorkbookName,
                    res.NetPriceClearedRows, res.YieldClearedRows, res.ExerciseYieldClearedRows,
                    dateRestoreNote, res.Saved ? " [已自动保存]" : "");
                if (isDailyAuto) { try { Activate(); } catch { } }
            }
            catch (Exception ex)
            {
                _txtLog.Text = string.Format("[{0:HH:mm:ss}] {1}失败：{2}", DateTime.Now, isDailyAuto ? "日初自动清空" : "清空前3表", ex.Message);
                MessageBox.Show(this, "清空 Excel 失败：\n\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = prevCursor;
                SetTab12ActionButtonsEnabled(true);
            }
        }

        private void ExecuteManualClearLastSheet()
        {
            string excelPath = _txtExcelPath.Text.Trim();
            if (string.IsNullOrEmpty(excelPath) || !File.Exists(excelPath))
            {
                MessageBox.Show(this, "请先选择有效的目标 Excel 文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            DialogResult dr = MessageBox.Show(this,
                string.Format("确定要清空「{0}」最后一个 Sheet（Sheet2）的数据吗？（不影响前 4 个 Sheet）", Path.GetFileName(excelPath)),
                "确认清空末表", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (dr != DialogResult.Yes) return;

            SetTab12ActionButtonsEnabled(false);
            Cursor prevCursor = Cursor;
            Cursor = Cursors.WaitCursor;
            try
            {
                string sheetName = _excelService.ClearLastSheet(excelPath, _chkElemAutoSave.Checked, true, msg =>
                {
                    _txtElemLog.Text = msg;
                    Application.DoEvents();
                });
                RefreshExcelConnection();
                _txtElemLog.Text = string.Format("[{0:HH:mm:ss}] 已清空末表「{1}」的数据并保留标准表头。", DateTime.Now, sheetName);
            }
            catch (Exception ex)
            {
                _txtElemLog.Text = string.Format("[{0:HH:mm:ss}] 清空末表失败：{1}", DateTime.Now, ex.Message);
                MessageBox.Show(this, "清空末表失败：\n\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = prevCursor;
                SetTab12ActionButtonsEnabled(true);
            }
        }

        private void SetTab12ActionButtonsEnabled(bool enabled)
        {
            _btnClearSheets.Enabled = enabled;
            _btnWriteExcel.Enabled = enabled;
            _btnPasteAndWrite.Enabled = enabled;
            _btnClearLastSheet.Enabled = enabled;
            _btnWriteElem.Enabled = enabled;
            _btnPasteAndWriteElem.Enabled = enabled;
            _btnSyncToTab3.Enabled = enabled;
        }

        private void BrowseExcelFile()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "选择包含 iFinD 公式和「固收平台」的 Excel 文件";
                ofd.Filter = "Excel 文件 (*.xlsm;*.xlsx;*.xls)|*.xlsm;*.xlsx;*.xls|所有文件 (*.*)|*.*";
                if (!string.IsNullOrEmpty(_txtExcelPath.Text) && Directory.Exists(Path.GetDirectoryName(_txtExcelPath.Text)))
                    ofd.InitialDirectory = Path.GetDirectoryName(_txtExcelPath.Text);
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    _txtExcelPath.Text = ofd.FileName;
                    SavePath(ofd.FileName);
                    RefreshExcelConnection();
                }
            }
        }

        private void RefreshExcelConnection()
        {
            ExcelConnectionInfo info = _excelService.DetectConnectionAndLoadLookup(_txtExcelPath.Text.Trim(), _lookup);
            if (!string.IsNullOrEmpty(info.WorkbookFullPath))
            {
                _txtExcelPath.Text = info.WorkbookFullPath;
                SavePath(info.WorkbookFullPath);
            }
            _lblConnStatus.Text = (info.IsConnectedToLiveExcel ? "● " : "○ ") + info.StatusMessage;
            if (info.IsConnectedToLiveExcel) _lblConnStatus.ForeColor = Color.FromArgb(21, 128, 61);
            else if (!string.IsNullOrEmpty(info.WorkbookFullPath)) _lblConnStatus.ForeColor = Color.FromArgb(29, 78, 216);
            else _lblConnStatus.ForeColor = Color.FromArgb(180, 83, 9);

            UpdateLiveCount();
            UpdateElemLiveCount();
        }

        private void UpdateLiveCount()
        {
            if (string.IsNullOrWhiteSpace(_txtInput.Text))
            {
                _lblDetectBadge.Text = "";
                _btnWriteExcel.Text = "一键写入 Excel";
                return;
            }
            TradeParser parser = new TradeParser(_lookup);
            List<TradeRecord> recs = parser.Parse(_txtInput.Text);
            if (recs.Count == 0)
            {
                _lblDetectBadge.Text = "未识别到交易要素";
                _lblDetectBadge.ForeColor = Color.FromArgb(180, 83, 9);
                _btnWriteExcel.Text = "一键写入 Excel";
            }
            else
            {
                int n1 = 0, n2 = 0, n3 = 0;
                foreach (TradeRecord r in recs)
                {
                    if (r.TargetSheet == SheetTarget.YieldToMaturity) n2++;
                    else if (r.TargetSheet == SheetTarget.YieldToExercise) n3++;
                    else n1++;
                }
                _lblDetectBadge.Text = string.Format("已识别 {0} 笔（净价 {1} / 收益率 {2} / 行权 {3}）", recs.Count, n1, n2, n3);
                _lblDetectBadge.ForeColor = Color.FromArgb(37, 99, 235);
                _btnWriteExcel.Text = string.Format("一键写入 Excel ({0}笔)", recs.Count);
            }
        }

        private void UpdateElemLiveCount()
        {
            if (string.IsNullOrWhiteSpace(_txtElemInput.Text))
            {
                _lblElemDetectBadge.Text = "";
                _btnWriteElem.Text = "一键生成末表";
                return;
            }
            List<ElementRowRecord> rows = _elemParser.Parse(_txtElemInput.Text);
            int dataCount = 0, blankCount = 0, t1Count = 0;
            foreach (ElementRowRecord r in rows)
            {
                if (r.IsBlankRow) blankCount++;
                else { dataCount++; if (r.ClearingSpeedTag == "(+1)") t1Count++; }
            }
            if (dataCount == 0)
            {
                _lblElemDetectBadge.Text = "未识别到有效要素行";
                _lblElemDetectBadge.ForeColor = Color.FromArgb(180, 83, 9);
                _btnWriteElem.Text = "一键生成末表";
            }
            else
            {
                string extra = t1Count > 0 ? string.Format(" / 银行间(+1): {0}笔", t1Count) : "";
                _lblElemDetectBadge.Text = string.Format("已识别 {0} 笔（含 {1} 空行{2}）", dataCount, blankCount, extra);
                _lblElemDetectBadge.ForeColor = Color.FromArgb(15, 118, 110);
                _btnWriteElem.Text = string.Format("一键生成末表 ({0}笔)", dataCount);
            }
        }

        private void ExecuteWriteExcel(bool pasteFromClipboardFirst)
        {
            if (pasteFromClipboardFirst)
            {
                if (!Clipboard.ContainsText())
                {
                    MessageBox.Show(this, "剪贴板里没有文本内容，请先复制交易员消息。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                _txtInput.Text = Clipboard.GetText();
            }
            string text = _txtInput.Text;
            if (string.IsNullOrWhiteSpace(text))
            {
                MessageBox.Show(this, "请先粘贴交易员消息，再点击「一键写入 Excel」。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            RefreshExcelConnection();
            TradeParser parser = new TradeParser(_lookup);
            List<TradeRecord> records = parser.Parse(text);
            if (records.Count == 0)
            {
                _txtLog.Text = "未能从输入内容中识别出有效的债券交易要素，请检查粘贴内容是否包含债券代码、方向与价格。";
                MessageBox.Show(this, _txtLog.Text, "未识别到记录", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string excelPath = _txtExcelPath.Text.Trim();
            Cursor prevCursor = Cursor;
            Cursor = Cursors.WaitCursor;
            SetTab12ActionButtonsEnabled(false);
            try
            {
                WriteResult res = _excelService.AppendTrades(excelPath, records, _chkAutoSave.Checked, _lookup, msg =>
                {
                    _txtLog.Text = msg;
                    Application.DoEvents();
                });
                RefreshExcelConnection();
                StringBuilder log = new StringBuilder();
                log.AppendFormat("[{0:HH:mm:ss}] 成功追加写入 {1} 共 {2} 笔（净价算价 {3} | 收益率 {4} | 行权收益率 {5}）{6}\r\n",
                    DateTime.Now, res.WorkbookName, res.TotalCount, res.NetPriceCount, res.YieldCount, res.ExerciseYieldCount,
                    res.Saved ? " [已自动保存]" : "");
                foreach (string d in res.Details) log.AppendLine("  " + d);
                _txtLog.Text = log.ToString();
                if (_chkClearAfterWrite.Checked) { _txtInput.Clear(); UpdateLiveCount(); }
            }
            catch (Exception ex)
            {
                _txtLog.Text = string.Format("[{0:HH:mm:ss}] 写入失败：{1}", DateTime.Now, ex.Message);
                MessageBox.Show(this, "写入 Excel 失败：\n\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = prevCursor;
                SetTab12ActionButtonsEnabled(true);
            }
        }

        private void ExecuteWriteElementSheet(bool pasteFromClipboardFirst)
        {
            if (pasteFromClipboardFirst)
            {
                if (!Clipboard.ContainsText())
                {
                    MessageBox.Show(this, "剪贴板里没有文本内容，请先从 Excel 复制交易员要素列。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                _txtElemInput.Text = Clipboard.GetText();
            }
            string text = _txtElemInput.Text;
            if (string.IsNullOrWhiteSpace(text))
            {
                MessageBox.Show(this, "请先粘贴交易员的要素内容，再点击「一键生成末表」。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            List<ElementRowRecord> rows = _elemParser.Parse(text);
            int dataCount = 0;
            foreach (ElementRowRecord r in rows) if (!r.IsBlankRow) dataCount++;
            if (dataCount == 0)
            {
                _txtElemLog.Text = "未能从粘贴内容中识别出有效数据行，请检查是否包含债券要素。";
                MessageBox.Show(this, _txtElemLog.Text, "未识别到记录", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string excelPath = _txtExcelPath.Text.Trim();
            Cursor prevCursor = Cursor;
            Cursor = Cursors.WaitCursor;
            SetTab12ActionButtonsEnabled(false);
            try
            {
                ElementWriteResult res = _excelService.WriteElementSummaryToLastSheet(excelPath, rows, _chkElemClearBeforeWrite.Checked, _chkElemAutoSave.Checked, msg =>
                {
                    _txtElemLog.Text = msg;
                    Application.DoEvents();
                });
                RefreshExcelConnection();
                StringBuilder log = new StringBuilder();
                log.AppendFormat("[{0:HH:mm:ss}] 已生成末表「{1}」第 {2}~{3} 行（共 {4} 笔，保留空行对齐，微软雅黑 10 号，已自动选中 E:L 列方便复制）{5}\r\n",
                    DateTime.Now, res.SheetName, res.StartRow, res.EndRow, res.DataRowCount, res.Saved ? " [已自动保存]" : "");
                foreach (string d in res.Details) log.AppendLine("  " + d);
                _txtElemLog.Text = log.ToString();
                _lastTab2Rows = rows;

                if (_chkElemClearInputAfterWrite.Checked) { _txtElemInput.Clear(); UpdateElemLiveCount(); }
            }
            catch (Exception ex)
            {
                _txtElemLog.Text = string.Format("[{0:HH:mm:ss}] 写入末表失败：{1}", DateTime.Now, ex.Message);
                MessageBox.Show(this, "写入末表失败：\n\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = prevCursor;
                SetTab12ActionButtonsEnabled(true);
            }
        }

        private void ExecuteSyncTab2ToTab3()
        {
            // Prefer current input box text; if empty (auto-cleared after clicking 一键生成末表), reuse last generated batch!
            List<ElementRowRecord> rows = null;
            if (!string.IsNullOrWhiteSpace(_txtElemInput.Text))
            {
                rows = _elemParser.Parse(_txtElemInput.Text);
            }
            else if (_lastTab2Rows != null && _lastTab2Rows.Count > 0)
            {
                rows = _lastTab2Rows;
            }

            int dataCount = 0;
            if (rows != null)
            {
                foreach (ElementRowRecord r in rows) if (!r.IsBlankRow) dataCount++;
            }
            if (dataCount == 0)
            {
                MessageBox.Show(this, "请先在②粘贴交易要素（或先点击一次「一键生成末表」），再点「同步到③出表 →」。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // Locate target 每日数据录入模板.xlsx
            string tplPath = _rrSourcePath;
            if (string.IsNullOrEmpty(tplPath) || !File.Exists(tplPath))
            {
                string sibling = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "每日数据录入模板.xlsx");
                if (File.Exists(sibling)) tplPath = sibling;
            }
            if (string.IsNullOrEmpty(tplPath) || !File.Exists(tplPath))
            {
                using (OpenFileDialog ofd = new OpenFileDialog())
                {
                    ofd.Title = "选择要写入的【每日数据录入模板.xlsx】";
                    ofd.Filter = "Excel 文件 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm";
                    if (ofd.ShowDialog(this) != DialogResult.OK) return;
                    tplPath = ofd.FileName;
                }
            }

            DateTime defDate = RiriyingExporter.ParseUserDate(_txtRrTDate.Text) ?? DateTime.Today;
            DialogResult mode = MessageBox.Show(
                this,
                string.Format("即将把 {0} 笔要素同步到：\n{1}（Sheet1）\n\n点「是」：清空 Sheet1 旧数据后写入\n点「否」：追加到 Sheet1 末尾\n点「取消」：中止同步",
                    dataCount, Path.GetFileName(tplPath)),
                "同步到功能③（每日数据录入模板）",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button1);
            if (mode == DialogResult.Cancel) return;
            bool clearFirst = (mode == DialogResult.Yes);

            Cursor prevCursor = Cursor;
            Cursor = Cursors.WaitCursor;
            SetTab12ActionButtonsEnabled(false);
            try
            {
                _txtElemLog.Text = "正在同步到【每日数据录入模板.xlsx】...";
                Application.DoEvents();

                ElementWriteResult res = _excelService.WriteElementRowsToRiriyingTemplate(
                    tplPath, rows, defDate, clearFirst, true,
                    msg => { _txtElemLog.Text = msg; Application.DoEvents(); });

                _lastTab2Rows = rows;
                HandleIncomingRiriyingFile(tplPath);
                SwitchTab(2);

                string doneMsg = string.Format(
                    "[{0:HH:mm:ss}] 已从功能②同步 {1} 笔交易到「{2}」Sheet1（第 {3}~{4} 行）{5}\r\n现在可直接点击「▶ 一键生成 T+1 汇总表」（将自动唤起 iFinD 刷数并生成全部子表）。\r\n",
                    DateTime.Now, res.DataRowCount, res.WorkbookName, res.StartRow, res.EndRow,
                    res.Saved ? " [已自动保存]" : "");
                _txtElemLog.Text = doneMsg;
                AppendRrLog("\r\n" + doneMsg, Color.FromArgb(21, 128, 61), true);
            }
            catch (Exception ex)
            {
                _txtElemLog.Text = string.Format("[{0:HH:mm:ss}] 同步到③失败：{1}", DateTime.Now, ex.Message);
                MessageBox.Show(this, "同步到功能③失败：\n\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = prevCursor;
                SetTab12ActionButtonsEnabled(true);
            }
        }
    }
}
