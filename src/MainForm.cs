using System.Diagnostics;
using System.Runtime.InteropServices;

namespace DocxPrint;

public sealed class MainForm : Form
{
    private readonly AppSettings _cfg;
    private readonly string? _loadNotice;
    private readonly string[] _startupPaths;
    private readonly Dictionary<string, ListViewItem> _map = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<int> _counted = new();

    private ComboBox _cboPrinter = null!;
    private NumericUpDown _numCopies = null!;
    private NumericUpDown _numInterval = null!;
    private TextBox _txtPages = null!;
    private RadioButton _rbModeDaily = null!;
    private RadioButton _rbModeCover = null!;
    private RadioButton _rbModePage = null!;
    private RadioButton _rbModeSet = null!;
    private FlowLayoutPanel _dailyParams = null!;
    private FlowLayoutPanel _coverParams = null!;
    private FlowLayoutPanel _pageParams = null!;
    private Label _lblModeHint = null!;
    private Label _lblCopiesParam = null!;
    private Label _lblCopiesUnit = null!;
    private Label _lblIntervalParam = null!;
    private Label _lblIntervalUnit = null!;
    private Label _lblPagesParam = null!;
    private readonly Dictionary<string, string> _setRanges = new(StringComparer.OrdinalIgnoreCase);
    private LinkLabel _lnkCoverSequence = null!;
    private LinkLabel _lnkBatchSet = null!;
    private ContextMenuStrip _coverSeqMenu = null!;
    private ContextMenuStrip? _contextMenu;
    private ToolTip? _modeHintTip;
    private ComboBox _cboCoverSource = null!;
    private Button _btnSwapCover = null!;
    private Label _lblCoverCount = null!;
    private Label _lblContentCount = null!;
    private Label _lblCoverUnit = null!;
    private Label _lblContentUnit = null!;
    private Control[] _coverCountControls = Array.Empty<Control>();
    private NumericUpDown _numCoverCopies = null!;
    private NumericUpDown _numContentCopies = null!;
    private NumericUpDown _numPageCoverPages = null!;
    private NumericUpDown _numPageCoverCopies = null!;
    private NumericUpDown _numPageContentCopies = null!;
    private PrintRule? _runRule;
    private CoverPairJob? _runCoverPair;
    private CoverPairPlan? _runCoverPageSequence;
    private bool _batchRunning;
    private bool _batchAwaitingDecision;
    private bool _setStopRequested;
    private SetBatchProgressForm? _setBatchBoard;
    private SetBatchPlan? _setBatchOriginalPlan;
    private SetBatchPlan? _setBatchPendingPlan;
    private int _setBatchSucceeded;
    private int _setBatchFailed;
    private int _setBatchNotStarted;
    private int _setBatchOriginalCopies;
    private SetBatchProgressForm? _activeBoard;
    private int _activeBoardGroupIndex = -1;
    private bool _lastRunAllOk;
    private string _runDailyNote = string.Empty;
    private bool _runHadWarnings;
    private bool _dualSwap;
    private string _runSetLabel = string.Empty;
    private string _runSetNote = string.Empty;
    private ListView _list = null!;
    private Panel _lblEmpty = null!;
    private readonly List<Control> _emptyStateSurfaces = new();
    private readonly List<Control> _emptyMenuTargets = new();
    private TableLayoutPanel _splitGrid = null!;
    private Panel _splitBar = null!;
    private int _logHeight;              // 日志区当前高度（像素，始终夹在合法范围内）
    private bool _draggingSplit;
    private int _dragStartY;
    private int _dragStartLogHeight;
    private Button _btnStart = null!;
    private Button _btnStop = null!;
    private Button _btnAdd = null!;
    private Button _btnClear = null!;
    private Button _btnHelp = null!;
    private Button _btnPurge = null!;
    private ProgressBar _bar = null!;
    private Label _lblProgress = null!;
    private Label _lblUpdateStatus = null!;
    private Button _btnRefresh = null!;
    private RichTextBox _log = null!;
    private Label _logHeader = null!;
    private ToolTip? _progressTip;

    private List<PrinterEntry> _printers = new();
    private UpdateInfo? _pendingUpdate;
    private string? _pendingZip;
    private bool _pendingZipFromGitee;
    private static readonly Color UpdateAccent = Color.FromArgb(0, 0, 192);
    private CancellationTokenSource? _cts;
    private Task<PrintSummary>? _engineTask;
    private bool _running;
    private bool _updateCheckFailed;
    private bool _updateChecking;
    private bool _updateDownloading;
    private bool _updateDialogOpen;
    private ToolTip? _updateTip;
    private System.Windows.Forms.Timer _updateTimer = null!;
    private Label _lblDeviceStatus = null!;
    private Label _lblReadiness = null!;
    private Label _lblSupplies = null!;
    private Label _lblTrays = null!;
    private Label _lblAlerts = null!;
    private ToolTip? _deviceTip;
    private PrinterStatusSnapshot? _lastSnapshot;
    private string? _lastSnapshotPrinterName;
    private System.Windows.Forms.Timer _statusTimer = null!;
    private CancellationTokenSource? _statusCts;
    private int _statusSeq;
    private bool _allowClose;
    private bool _closeInProgress;
    private bool _loadingPrinters;
    private bool _openingInstructions;
    private bool _settingsImportedPendingRestart;
    private string? _lastConfigSaveError;
    private Label? _toast;
    private System.Windows.Forms.Timer? _toastTimer;
    private int _runTotal;
    private int _runDone;
    private int _runSucceeded;

    public MainForm(string[] startupPaths)
    {
        _startupPaths = startupPaths;
        _cfg = AppSettings.Load();
        _loadNotice = AppSettings.LastLoadNotice;
        NormalizeCoverSequenceState();

        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        BuildUi();
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)!; } catch { }

        _updateTimer = new System.Windows.Forms.Timer { Interval = Math.Clamp(_cfg.UpdateCheckIntervalMin, 5, 1440) * 60 * 1000 };
        _updateTimer.Tick += (_, _) => { if (!_running && !_batchRunning) _ = CheckForUpdatesAsync(); };
        _statusTimer = new System.Windows.Forms.Timer { Interval = Math.Clamp(_cfg.StatusRefreshSec, 3, 3600) * 1000 };
        _statusTimer.Tick += (_, _) => { if (!_running && !_batchRunning) _ = RefreshSelectedStatusAsync(showProgress: false); };
        Shown += (_, _) => BeginInvoke(new Action(ApplySavedLogHeight));

        Shown += (_, _) => BeginInvoke(new Action(() =>
        {
            CleanupOldLogs();
            Log($"程序启动，首屏 {Program.StartupClock.ElapsedMilliseconds} ms，日志目录 " + Path.Combine(AppSettings.DataDir, "logs"));
            if (!string.IsNullOrEmpty(_loadNotice)) Log(_loadNotice);
            Log($"打印模式：{ModeName}。");
            LoadPrinters();
            if (_startupPaths.Length > 0) AddPaths(_startupPaths);
            _ = CheckForUpdatesAsync();
            _updateTimer.Start();
            _statusTimer.Start();
        }));
    }

    // ------------------------------------------------------------------ 界面

    private void BuildUi()
    {
        SuspendLayout();

        Text = $"{AppInfo.DisplayName} {AppInfo.VersionText}";
        StartPosition = FormStartPosition.Manual;
        MinimumSize = new Size(Sc(880), Sc(520));
        Size = new Size(_cfg.Width, _cfg.Height);
        KeyPreview = true;
        AllowDrop = true;
        BackColor = UiTheme.Canvas;
        ForeColor = UiTheme.TextPrimary;

        // ---------- 顶部：设备与主操作 / 固定高度的打印设置 ----------
        var top = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            Padding = new Padding(8, 3, 8, 2),
            Margin = new Padding(0),
            BackColor = UiTheme.Canvas,
        };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // 第一行：只有设备（打印机/状态/刷新）。主操作已挪到右侧操作栏，打印机下拉吃掉剩余宽度。
        var deviceCluster = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 4,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 2),
        };
        deviceCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        deviceCluster.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        deviceCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        deviceCluster.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        deviceCluster.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var lblPrinter = NewLabel("打印机");
        lblPrinter.Anchor = AnchorStyles.Left;
        lblPrinter.Margin = new Padding(0, 0, 8, 0);

        _cboPrinter = new ComboBox
        {
            Anchor = AnchorStyles.Left | AnchorStyles.Right,
            DropDownStyle = ComboBoxStyle.DropDownList,
            MinimumSize = new Size(Sc(150), 0),
            Margin = new Padding(0, 0, 10, 0),
        };
        _cboPrinter.SelectedIndexChanged += (_, _) =>
        {
            _lastSnapshot = null;
            _lastSnapshotPrinterName = null;
            ShowPrinterHint();
            _ = RefreshSelectedStatusAsync();
        };

        _btnRefresh = NewButton("刷新");
        _btnRefresh.Anchor = AnchorStyles.Left;
        _btnRefresh.Margin = new Padding(0, 0, 0, 0);
        _btnRefresh.Click += (_, _) => { if (!_running) LoadPrinters(); };
        UiTheme.StyleButton(_btnRefresh);

        // 状态区全部靠右（打印机下拉右侧、刷新按钮左侧），两行小字高度 34px：
        //   行1：[● 可打印]   设备：就绪   │   告警：纸盒4 缺纸
        //   行2：耗材：…                │   纸盒：1 75% · 2 75% · … · 4 空
        // 左右两列共用同一条分界线（左列 Sc(166)）；可用状态显式做成彩色小标签。
        // 「是否可打印」是独立结论（Readiness），不再和单个纸盒缺纸混在一起；完整明细在悬停提示。
        var statusFont = new Font(Font.FontFamily, Math.Max(7.5f, Font.Size - 0.75f));
        var statusCluster = new TableLayoutPanel
        {
            Anchor = AnchorStyles.Right,
            AutoSize = false,
            Size = new Size(Sc(404), Sc(36)),
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0, 0, Sc(8), 0),
            BackColor = UiTheme.Canvas,
        };
        statusCluster.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        statusCluster.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(18)));
        statusCluster.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(18)));

        var statusTop = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0),
        };
        statusTop.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Sc(68)));
        statusTop.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Sc(98)));
        statusTop.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        statusTop.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(18)));

        _lblReadiness = new Label
        {
            Text = "● —",
            Dock = DockStyle.Fill,
            AutoSize = false,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font(statusFont, FontStyle.Bold),
            ForeColor = SystemColors.GrayText,
            BackColor = Color.FromArgb(235, 237, 240),
            Cursor = Cursors.Hand,
            Margin = new Padding(0),
            AccessibleName = "是否可打印",
        };
        _lblReadiness.Click += (_, _) => _ = RefreshSelectedStatusAsync();
        _lblDeviceStatus = new Label
        {
            Text = "设备：—",
            Dock = DockStyle.Fill,
            AutoSize = false,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = statusFont,
            ForeColor = SystemColors.GrayText,
            Cursor = Cursors.Hand,
            Margin = new Padding(0),
            AccessibleName = "打印机状态",
        };
        _lblDeviceStatus.Click += (_, _) => _ = RefreshSelectedStatusAsync();
        _lblAlerts = NewStatusSlot("告警：—", "告警状态", statusFont, new Padding(0));
        statusTop.Controls.Add(_lblReadiness, 0, 0);
        statusTop.Controls.Add(_lblDeviceStatus, 1, 0);
        statusTop.Controls.Add(_lblAlerts, 2, 0);

        var statusBottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        statusBottom.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Sc(166)));
        statusBottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        statusBottom.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(18)));
        _lblSupplies = NewStatusSlot("耗材：—", "耗材状态", statusFont, new Padding(0, 0, Sc(6), 0));
        _lblTrays = NewStatusSlot("纸盒：—", "纸盒状态", statusFont, new Padding(0));
        statusBottom.Controls.Add(_lblSupplies, 0, 0);
        statusBottom.Controls.Add(_lblTrays, 1, 0);

        statusCluster.Controls.Add(statusTop, 0, 0);
        statusCluster.Controls.Add(statusBottom, 0, 1);
        _deviceTip = new ToolTip();
        foreach (Control slot in new Control[] { _lblReadiness, _lblDeviceStatus, _lblSupplies, _lblTrays, _lblAlerts })
            _deviceTip.SetToolTip(slot, "正在获取打印机状态…");

        deviceCluster.Controls.Add(lblPrinter, 0, 0);
        deviceCluster.Controls.Add(_cboPrinter, 1, 0);
        deviceCluster.Controls.Add(statusCluster, 2, 0);
        deviceCluster.Controls.Add(_btnRefresh, 3, 0);

        top.Controls.Add(deviceCluster, 0, 0);

        // 第二段：固定高度的「打印设置」——模式单选 + 参数行 + 提示行。
        // 三段始终存在，切换模式只切换参数面板/提示文字，窗口高度和列表位置不变。
        var settingsBox = new GroupBox
        {
            Text = "打印设置",
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8, 4, 8, 6),
            Margin = new Padding(0),
            BackColor = UiTheme.Surface,
            ForeColor = UiTheme.TextPrimary,
        };
        var settingsGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 4,
            RowCount = 2,
            Margin = new Padding(0),
        };
        settingsGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        settingsGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        settingsGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        settingsGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        settingsGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(32)));
        settingsGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(20)));

        var lblMode = NewLabel("打印方式");
        lblMode.Anchor = AnchorStyles.Left;
        lblMode.ForeColor = SystemColors.GrayText;
        lblMode.Margin = new Padding(0, 4, 8, 3);

        var initialMode = Math.Clamp(_cfg.PrintMode, 0, 3);
        _rbModeDaily = new RadioButton
        {
            Text = "日常打印",
            AutoSize = true,
            Checked = initialMode == 0,
            Margin = new Padding(0, 2, 10, 0),
            AccessibleName = "打印模式：日常打印",
        };
        _rbModeCover = new RadioButton
        {
            Text = "封面/内容分打",
            AutoSize = true,
            Checked = initialMode == 1,
            Margin = new Padding(0, 2, 10, 0),
            AccessibleName = "打印模式：封面/内容分打",
        };
        _rbModePage = new RadioButton
        {
            Text = "封皮按页分打",
            AutoSize = true,
            Checked = initialMode == 2,
            Margin = new Padding(0, 2, 0, 0),
            AccessibleName = "打印模式：封皮按页分打",
        };
        _rbModeSet = new RadioButton
        {
            Text = "成套打印",
            AutoSize = true,
            Checked = initialMode == 3,
            Margin = new Padding(0, 2, 0, 0),
            AccessibleName = "打印模式：成套打印",
        };
        _rbModeDaily.CheckedChanged += OnModeRadioChanged;
        _rbModeCover.CheckedChanged += OnModeRadioChanged;
        _rbModePage.CheckedChanged += OnModeRadioChanged;
        _rbModeSet.CheckedChanged += OnModeRadioChanged;

        var modeFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0),
        };
        modeFlow.Controls.Add(_rbModeDaily);
        modeFlow.Controls.Add(_rbModeCover);
        modeFlow.Controls.Add(_rbModePage);
        modeFlow.Controls.Add(_rbModeSet);

        var lblParams = NewLabel("参数");
        lblParams.Anchor = AnchorStyles.Left;
        lblParams.ForeColor = SystemColors.GrayText;
        lblParams.Margin = new Padding(0, 4, 6, 3);

        FlowLayoutPanel ParamFlow(params Control[] controls)
        {
            var flow = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Location = new Point(0, 2),
                Margin = new Padding(0),
            };
            flow.Controls.AddRange(controls);
            return flow;
        }
        Label ParamLabel(string text, int right = 4) => new()
        {
            Text = text,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 4, right, 0),
        };
        Label UnitLabel(string text, int right = 10) => ParamLabel(text, right);

        // 日常参数
        _numCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.Copies, 1, 999),
            Margin = new Padding(0, 3, 6, 0),
        };
        _numCopies.MouseWheel += OnCopiesWheel;
        _numCopies.ValueChanged += (_, _) => UpdateModeHint();
        _numCopies.AccessibleName = "份数";
        _numInterval = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(46),
            Minimum = 0,
            Maximum = 600,
            Increment = 1,
            Value = Math.Clamp(_cfg.DailyIntervalSec, 0, 600),
            Margin = new Padding(0, 3, 4, 0),
        };
        _numInterval.MouseWheel += OnCopiesWheel;
        _numInterval.AccessibleName = "每份间隔秒数";
        _numInterval.ValueChanged += (_, _) => UpdateModeHint();
        _txtPages = new TextBox
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(104),
            Text = _cfg.DailyPages ?? string.Empty,
            PlaceholderText = "如 1,3,5-7",
            MaxLength = 80,
            Margin = new Padding(0, 3, 0, 0),
            AccessibleName = "打印页范围",
        };
        _txtPages.TextChanged += (_, _) => UpdateModeHint();
        _lblCopiesParam = ParamLabel("份数");
        _lblCopiesUnit = UnitLabel("份", 6);
        _lblIntervalParam = ParamLabel("间隔");
        _lblIntervalUnit = UnitLabel("秒", 6);
        _lblPagesParam = ParamLabel("页范围");
        _dailyParams = ParamFlow(
            _lblCopiesParam, _numCopies, _lblCopiesUnit,
            _lblIntervalParam, _numInterval, _lblIntervalUnit,
            _lblPagesParam, _txtPages);

        // 旧封面参数（同一文档第 1 页作封皮 / 两个独立文件）
        var initialCoverSource = _cfg.CoverSource == 1 ? 1 : 0;
        _cboCoverSource = new ComboBox
        {
            Anchor = AnchorStyles.Left,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = Sc(80),
            Margin = new Padding(0, 3, 8, 0),
            AccessibleName = "封皮来源",
        };
        _cboCoverSource.Items.AddRange(new object[] { "同一文档", "两个文件" });
        _cboCoverSource.SelectedIndex = initialCoverSource;
        _cboCoverSource.SelectedIndexChanged += OnCoverSourceChanged;
        _numCoverCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.CoverCopies, 1, 999),
            Margin = new Padding(0, 3, 6, 0),
        };
        _numCoverCopies.MouseWheel += OnCopiesWheel;
        _numCoverCopies.ValueChanged += (_, _) => UpdateModeHint();
        _numCoverCopies.AccessibleName = "封皮份数";
        _numContentCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.ContentCopies, 1, 999),
            Margin = new Padding(0, 3, 6, 0),
        };
        _numContentCopies.MouseWheel += OnCopiesWheel;
        _numContentCopies.ValueChanged += (_, _) => UpdateModeHint();
        _numContentCopies.AccessibleName = "内容份数";
        _btnSwapCover = NewButton("互换", false);
        _btnSwapCover.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        _btnSwapCover.Anchor = AnchorStyles.Left;
        _btnSwapCover.Margin = new Padding(2, 2, 0, 0);
        _btnSwapCover.Padding = new Padding(6, 0, 6, 0);
        _btnSwapCover.AccessibleName = "互换封皮和内容";
        _btnSwapCover.Visible = false;
        _btnSwapCover.Click += (_, _) => SwapCoverRoles();
        UiTheme.StyleButton(_btnSwapCover);
        _lblCoverCount = ParamLabel("封皮");
        _lblCoverUnit = UnitLabel("份");
        _lblContentCount = ParamLabel("内容");
        _lblContentUnit = UnitLabel("份", 0);
        _coverCountControls = new Control[]
        {
            _lblCoverCount, _numCoverCopies, _lblCoverUnit,
            _lblContentCount, _numContentCopies, _lblContentUnit,
        };
        _coverParams = ParamFlow(
            ParamLabel("来源"), _cboCoverSource,
            _lblCoverCount, _numCoverCopies, _lblCoverUnit,
            _lblContentCount, _numContentCopies, _lblContentUnit,
            _btnSwapCover);

        // 新封面参数
        _numPageCoverPages = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.PageCoverPages, 1, 999),
            Margin = new Padding(0, 3, 6, 0),
        };
        _numPageCoverPages.MouseWheel += OnCopiesWheel;
        _numPageCoverPages.AccessibleName = "封皮页数";
        _numPageCoverPages.ValueChanged += (_, _) => UpdateModeHint();
        _numPageCoverCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.PageCoverCopies, 1, 999),
            Margin = new Padding(0, 3, 6, 0),
        };
        _numPageCoverCopies.MouseWheel += OnCopiesWheel;
        _numPageCoverCopies.AccessibleName = "封皮每页份数";
        _numPageContentCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.PageContentCopies, 1, 999),
            Margin = new Padding(0, 3, 6, 0),
        };
        _numPageContentCopies.MouseWheel += OnCopiesWheel;
        _numPageContentCopies.AccessibleName = "内容份数";
        _pageParams = ParamFlow(
            ParamLabel("封皮页数"), _numPageCoverPages, UnitLabel("页"),
            ParamLabel("封皮每页"), _numPageCoverCopies, UnitLabel("份"),
            ParamLabel("内容"), _numPageContentCopies, UnitLabel("份", 0));

        var paramHost = new Panel
        {
            Dock = DockStyle.Fill,
            Height = Sc(28),
            Margin = new Padding(0),
        };
        paramHost.Controls.Add(_dailyParams);
        paramHost.Controls.Add(_coverParams);
        paramHost.Controls.Add(_pageParams);
        _dailyParams.Visible = initialMode is 0 or 3;
        _coverParams.Visible = initialMode == 1;
        _pageParams.Visible = initialMode == 2;

        _lblModeHint = new Label
        {
            AutoSize = false,
            AutoEllipsis = true,
            Dock = DockStyle.Fill,
            Height = Sc(18),
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 1, 0, 0),
        };
        _modeHintTip = new ToolTip();
        _modeHintTip.SetToolTip(_txtPages, "只打印指定页：docx/PDF 按打印页，Excel 表格按工作表序号并整表打印；如 3、2-5、1,3,5-7（留空=全部）。仅日常打印生效。");
        _modeHintTip.SetToolTip(_numInterval, "每份/每个作业之间的等待秒数（0=不等待，最大 600）。仅日常打印生效；设了间隔后每份单独送印，等队列清空再等待。");
        _modeHintTip.SetToolTip(_cboCoverSource, "封皮来源：同一文档 = 第 1 页作封皮；两个文件 = 单独的封皮文件 + 内容文件（文件名带「封皮」「报验」「报审」「封面」的自动认作封皮）。仅封面/内容分打生效。");
        _modeHintTip.SetToolTip(_btnSwapCover, "自动识别的封皮/内容角色不对时点这里互换。");

        _lnkCoverSequence = new LinkLabel
        {
            AutoSize = true,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(8, 1, 0, 0),
            Text = "顺序：默认规则 ▾",
            Visible = false,
            LinkBehavior = LinkBehavior.AlwaysUnderline,
            LinkColor = Color.FromArgb(0, 84, 166),
            ActiveLinkColor = Color.FromArgb(180, 30, 30),
            VisitedLinkColor = Color.FromArgb(0, 84, 166),
            AccessibleName = "封面/内容输出顺序",
        };
        _lnkCoverSequence.LinkClicked += (_, _) => ShowCoverSequenceMenu();
        _coverSeqMenu = new ContextMenuStrip { ShowItemToolTips = true };
        _lnkBatchSet = new LinkLabel
        {
            AutoSize = true,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(8, 1, 0, 0),
            Text = "按文件夹成套…",
            Visible = false,
            LinkBehavior = LinkBehavior.AlwaysUnderline,
            LinkColor = Color.FromArgb(0, 84, 166),
            ActiveLinkColor = Color.FromArgb(180, 30, 30),
            VisitedLinkColor = Color.FromArgb(0, 84, 166),
            AccessibleName = "按文件夹生成成套清单",
        };
        _lnkBatchSet.LinkClicked += (_, _) => OpenSetBatchWorkbench(preferFolder: true);
        _modeHintTip.SetToolTip(_lnkBatchSet, "直接打开成套工作台并切到“按文件夹生成”：选父文件夹自动生成清单，不需要先配置规则；可在清单里核对/勾选/改范围与套数，打印中查看整批进度。");
        UiTheme.StyleLink(_lnkCoverSequence);
        UiTheme.StyleLink(_lnkBatchSet);
        var hintRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0),
            Padding = new Padding(0),
            AutoSize = false,
        };
        hintRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        hintRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        hintRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        hintRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        hintRow.Controls.Add(_lblModeHint, 0, 0);
        hintRow.Controls.Add(_lnkCoverSequence, 1, 0);
        hintRow.Controls.Add(_lnkBatchSet, 2, 0);

        settingsGrid.Controls.Add(lblMode, 0, 0);
        settingsGrid.Controls.Add(modeFlow, 1, 0);
        settingsGrid.Controls.Add(lblParams, 2, 0);
        settingsGrid.Controls.Add(paramHost, 3, 0);
        settingsGrid.Controls.Add(hintRow, 0, 1);
        settingsGrid.SetColumnSpan(hintRow, 4);
        settingsBox.Controls.Add(settingsGrid);
        top.Controls.Add(settingsBox, 0, 1);

        // ---------- 文件列表 ----------
        _list = new ListView
        {
            Dock = DockStyle.Fill,
            View = View.Details,
            FullRowSelect = true,
            MultiSelect = true,
            HideSelection = false,
            AllowDrop = true,
            BorderStyle = BorderStyle.FixedSingle,
            HeaderStyle = ColumnHeaderStyle.Clickable,
            ShowItemToolTips = true,
            BackColor = Color.White,
        };
        _list.Columns.Add("文件名", 480);
        _list.Columns.Add("页数/表数", 78, HorizontalAlignment.Right);
        _list.Columns.Add("状态", 200);
        _list.Columns.Add("耗时", 78, HorizontalAlignment.Right);
        _list.Resize += (_, _) =>
        {
            LayoutColumns();
            // 拖动窗口时 Resize 可能早于布局完成，下一帧再算一次，避免残留横向滚动条。
            // 注意：构造期间句柄还没建好，这时候 BeginInvoke 会抛异常。
            if (!IsHandleCreated || IsDisposed) return;
            try { BeginInvoke(new Action(() => { if (!IsDisposed && IsHandleCreated) LayoutColumns(); })); }
            catch (InvalidOperationException) { }
        };
        _list.ItemDrag += OnItemDrag;
        _list.ColumnClick += OnColumnClick;
        _list.KeyDown += (_, e) => { if (e.KeyCode == Keys.Delete) RemoveSelected(); };
        _list.MouseDoubleClick += (_, e) =>
        {
            if (e.Button != MouseButtons.Left) return;
            var hit = _list.HitTest(e.Location);
            if (hit.Item?.Tag is string path) OpenFile(path);
        };

        // 空列表提示只盖住表头下方的内容区，表头（文件名/页数/状态/耗时）常驻；
        // 位置由 PositionEmptyHint() 按表头实际高度算，见 LayoutColumns()。
        _lblEmpty = new Panel { BackColor = UiTheme.Surface, AllowDrop = true };
        var emptyLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        emptyLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 50f));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 50f));
        var emptyContent = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 4,
            BackColor = UiTheme.Surface,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        emptyContent.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        for (var i = 0; i < 4; i++) emptyContent.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var emptyPill = new Label
        {
            Text = "Word  ·  Excel  ·  PDF",
            AutoSize = true,
            BackColor = UiTheme.AccentSoft,
            ForeColor = UiTheme.AccentPressed,
            Font = new Font(Font.FontFamily, Font.SizeInPoints, FontStyle.Bold),
            Padding = new Padding(10, 4, 10, 4),
            Margin = new Padding(0, 0, 0, 10),
            Anchor = AnchorStyles.None,
        };
        var emptyTitle = new Label
        {
            Text = "把文件或文件夹拖到这里",
            AutoSize = true,
            MaximumSize = new Size(600, 0),
            Font = new Font(Font.FontFamily, Font.SizeInPoints + 3.5f, FontStyle.Bold),
            ForeColor = UiTheme.TextPrimary,
            BackColor = UiTheme.Surface,
            TextAlign = ContentAlignment.MiddleCenter,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0, 0, 0, 6),
        };
        var emptyHint = new Label
        {
            Text = "支持 Word、Excel、PDF。也可以直接选择文件，或把多个文件夹做成一套清单，按套打印。",
            AutoSize = true,
            MaximumSize = new Size(560, 0),
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Surface,
            TextAlign = ContentAlignment.MiddleCenter,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0),
        };
        Button EmptyButton(string text, bool primary)
        {
            var button = new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(16, 6, 16, 6),
                Margin = new Padding(0),
            };
            UiTheme.StyleButton(button, primary ? UiButtonKind.Primary : UiButtonKind.Secondary);
            return button;
        }
        var emptySelect = EmptyButton("选择文件…", true);
        emptySelect.Click += (_, _) => AddFilesDialog();
        var emptyFolder = EmptyButton("按文件夹成套…", false);
        emptyFolder.Margin = new Padding(8, 0, 0, 0);
        emptyFolder.Click += (_, _) => OpenSetBatchWorkbench(preferFolder: true);
        var emptyActions = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            BackColor = UiTheme.Surface,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0, 14, 0, 0),
        };
        emptyActions.Controls.Add(emptySelect);
        emptyActions.Controls.Add(emptyFolder);
        emptyContent.Controls.Add(emptyPill, 0, 0);
        emptyContent.Controls.Add(emptyTitle, 0, 1);
        emptyContent.Controls.Add(emptyHint, 0, 2);
        emptyContent.Controls.Add(emptyActions, 0, 3);
        emptyLayout.Controls.Add(emptyContent, 0, 1);
        _lblEmpty.Controls.Add(emptyLayout);
        void EmptyDoubleClick(object? sender, EventArgs e) => AddFilesDialog();
        foreach (var c in new Control[] { _lblEmpty, emptyLayout, emptyContent, emptyPill, emptyTitle, emptyHint })
            c.DoubleClick += EmptyDoubleClick;
        _emptyStateSurfaces.AddRange(new Control[] { _lblEmpty, emptyLayout, emptyContent, emptyTitle, emptyHint, emptyActions });
        _emptyMenuTargets.AddRange(new Control[]
        {
            _lblEmpty, emptyLayout, emptyContent, emptyPill, emptyTitle, emptyHint, emptyActions, emptySelect, emptyFolder,
        });

        // 文件区不再单独占一行工具条：添加靠拖放 / Ctrl+O / 双击空列表 / 右键；
        // 清空列表收进右键菜单，把纵向空间全部留给文件列表。
        var listHost = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0), Padding = new Padding(0), BackColor = UiTheme.Canvas };
        listHost.Controls.Add(_list);
        listHost.Controls.Add(_lblEmpty);
        _lblEmpty.BringToFront();

        // ---------- 日志：和文件列表同一套观感 ----------
        // 外层 1px 单线边框 + 白底，顶部一行与列表表头等高的标题行（“运行日志”），
        // 不再用 GroupBox 的刻线标题；左右/底部留白与列表一致。
        _log = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            Font = new Font("Consolas", DefaultFont.SizeInPoints),
            BackColor = Color.White,
            DetectUrls = false,
            WordWrap = false,
            HideSelection = false,
            Margin = new Padding(0),
        };
        _log.HandleCreated += (_, _) => ApplyLogMargins();

        // 高度/文字位置与列表原生表头对齐（96 DPI 下实测表头 24px、文字距顶约 5px、距左约 5px）；
        // 真实高度在 Load 时按原生表头再同步一次，换主题/DPI 也不会差一两个像素。
        _logHeader = new Label
        {
            Dock = DockStyle.Top,
            Height = Sc(DefaultListHeaderHeight),
            Text = "运行日志",
            BackColor = Color.White,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(Sc(4), 0, 0, Sc(6)),
            Margin = new Padding(0),
        };

        var logPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = UiTheme.Surface,
            BorderStyle = BorderStyle.FixedSingle,
        };
        logPanel.Controls.Add(_log);
        logPanel.Controls.Add(_logHeader);

        var logHost = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0), Padding = new Padding(0, 0, 0, 6), BackColor = UiTheme.Canvas };
        logHost.Controls.Add(logPanel);

        // 列表 / 日志两行 + 一条可拖动的分隔条。不用 WinForms SplitContainer：
        // 它在尺寸过渡/高 DPI 下会从内部布局抛 SplitterDistance 越界异常，且无法可靠兜住。
        // 这里高度完全由 SplitLayoutMath 夹取，只有普通行高赋值，不存在会抛异常的属性。
        _splitGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(0),
            BackColor = UiTheme.Divider,   // 分隔条看得见，才知道能拖
        };
        _splitGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _splitGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));                 // 文件列表
        _splitGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(6)));               // 分隔条
        _splitGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, Sc(86)));              // 日志（稍后恢复保存值）
        _splitBar = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            BackColor = UiTheme.Divider,
            Cursor = Cursors.SizeNS,
            TabStop = false,
            AccessibleName = "日志分隔条",
        };
        _splitGrid.Controls.Add(listHost, 0, 0);
        _splitGrid.Controls.Add(_splitBar, 0, 1);
        _splitGrid.Controls.Add(logHost, 0, 2);
        _splitGrid.SizeChanged += (_, _) => NormalizeLogHeight();
        _splitBar.MouseDown += (_, e) =>
        {
            if (e.Button != MouseButtons.Left) return;
            _draggingSplit = true;
            _dragStartY = Cursor.Position.Y;
            _dragStartLogHeight = _logHeight;
            _splitBar.Capture = true;
        };
        _splitBar.MouseMove += (_, _) =>
        {
            if (_draggingSplit) ApplyLogHeight(_dragStartLogHeight - (Cursor.Position.Y - _dragStartY));
        };
        _splitBar.MouseUp += (_, _) => EndSplitDrag();
        _splitBar.MouseCaptureChanged += (_, _) => { if (!_splitBar.Capture) _draggingSplit = false; };

        // ---------- 右侧操作栏：开始/停止 + 添加/清空 + 关于/设置/更多 ----------
        // 只占列表/日志右侧一列；顶部设备行和打印设置保持整宽，底部只留进度和更新状态。
        Button RailButton(string text, bool primary = false, UiButtonKind kind = UiButtonKind.Secondary)
        {
            var b = NewButton(text);
            b.AutoSize = false;
            b.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            // 主按钮（开始/停止）保持 48；次按钮 25 并收紧上下间距，保证 880×520 最小窗也能完整放下整列。
            b.Height = Sc(primary ? 48 : 25);
            b.TextAlign = ContentAlignment.MiddleCenter;
            b.Margin = new Padding(0, 0, 0, 2);
            if (primary) b.Font = new Font(b.Font, FontStyle.Bold);
            UiTheme.StyleButton(b, primary ? UiButtonKind.Primary : kind);
            return b;
        }

        _btnStart = RailButton("开始打印", primary: true);
        // 稍微下移 2px：按钮顶部与左侧文件列表的顶边对齐
        _btnStart.Margin = new Padding(0, Sc(2), 0, 2);
        _btnStart.Click += async (_, _) => await StartPrintingAsync(null);

        _btnStop = RailButton("停止", kind: UiButtonKind.Danger);
        _btnStop.Height = Sc(48);   // 与「开始打印」同尺寸
        _btnStop.Enabled = false;
        _btnStop.Margin = new Padding(0, 0, 0, 2);
        _btnStop.Click += (_, _) =>
        {
            if (_batchRunning && SelectedModeIndex == 3 && !_batchAwaitingDecision) _setStopRequested = true;
            _cts?.Cancel();
            _btnStop.Enabled = false;
            Log("已请求停止：当前这份送完后不再送新的。");
        };

        _btnAdd = RailButton("添加文件…");
        _btnAdd.Margin = new Padding(0, 0, 0, 2);
        _btnAdd.Click += (_, _) => AddFilesDialog();

        _btnClear = RailButton("清空列表");
        _btnClear.Height = Sc(36);
        _btnClear.Margin = new Padding(0, 0, 0, 2);
        _btnClear.Click += (_, _) => ClearList();

        _btnPurge = RailButton("清空打印队列");
        _btnPurge.Height = _btnClear.Height;
        _btnPurge.Margin = new Padding(0, 0, 0, 2);
        _btnPurge.Click += (_, _) => PurgeQueue();

        var rail = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 10,
            Margin = new Padding(8, 0, 0, 0),
            Padding = new Padding(0, 0, 0, 6),
            BackColor = UiTheme.Canvas,
        };
        rail.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 开始打印
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 停止
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 添加文件
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 清空列表
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 清空打印队列
        rail.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // 弹性空白
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 分隔线
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 说明
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 关于
        rail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // 设置

        var railSep = new Panel
        {
            Height = 1,
            Dock = DockStyle.Fill,
            BackColor = UiTheme.Divider,
            Margin = new Padding(0, 3, 0, 3),
        };

        _btnHelp = RailButton("说明");
        _btnHelp.Margin = new Padding(0, 0, 0, 1);
        _btnHelp.Click += (_, _) => OpenInstructions();
        _modeHintTip.SetToolTip(_btnHelp, "四种打印方式的模式演示、本次打印核对与常见问题；只读，不打印、不改设置。");

        var btnAbout = RailButton("关于");
        btnAbout.Margin = new Padding(0, 0, 0, 1);
        btnAbout.Click += (_, _) =>
        {
            using var dlg = new AboutForm();
            dlg.ShowDialog(this);
            if (dlg.CheckUpdateRequested) OpenUpdateDialog();
        };

        var btnSettings = RailButton("设置");
        btnSettings.Margin = new Padding(0, 0, 0, 1);
        btnSettings.Click += (_, _) => OpenSettings();

        rail.Controls.Add(_btnStart, 0, 0);
        rail.Controls.Add(_btnStop, 0, 1);
        rail.Controls.Add(_btnAdd, 0, 2);
        rail.Controls.Add(_btnClear, 0, 3);
        rail.Controls.Add(_btnPurge, 0, 4);
        rail.Controls.Add(railSep, 0, 6);
        rail.Controls.Add(_btnHelp, 0, 7);
        rail.Controls.Add(btnAbout, 0, 8);
        rail.Controls.Add(btnSettings, 0, 9);

        // ---------- 底部：左边进度/当前文件，右边更新状态（按钮都在右栏） ----------
        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Padding = new Padding(6, 4, 6, 6),
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottom.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // 进度条固定宽，进度文字吃掉剩余宽度并自动省略，不能反过来把右侧“检查更新”挤出窗口。
        var bottomLeft = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Height = Sc(24),
            AutoSize = false,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        bottomLeft.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottomLeft.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottomLeft.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        _bar = new ProgressBar
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(112),
            Height = Sc(14),
            Margin = new Padding(0, 0, 8, 0),
        };
        _lblProgress = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Text = "0 个文件",
            Margin = new Padding(0),
            AccessibleName = "打印进度",
        };

        bottomLeft.Controls.Add(_bar, 0, 0);
        bottomLeft.Controls.Add(_lblProgress, 1, 0);
        _progressTip = new ToolTip();
        _progressTip.SetToolTip(_lblProgress, _lblProgress.Text);

        // 更新状态入口固定在底部右侧，兼作手动“检查更新”；按钮已移到右栏，不再需要防推动按钮
        _lblUpdateStatus = new Label
        {
            Anchor = AnchorStyles.Right,
            AutoSize = false,
            Width = Sc(220),
            Height = Sc(24),
            TextAlign = ContentAlignment.MiddleRight,
            AutoEllipsis = true,
            Text = "检查更新",
            ForeColor = UpdateAccent,
            Cursor = Cursors.Hand,
            Margin = new Padding(8, 0, 0, 0),
        };
        _lblUpdateStatus.Click += (_, _) => OpenUpdateDialog();
        _updateTip = new ToolTip();
        _updateTip.SetToolTip(_lblUpdateStatus, "检查更新");

        var skipMenu = new ContextMenuStrip();
        skipMenu.Items.Add("检查更新", null, (_, _) => { _ = CheckForUpdatesAsync(manual: true); });
        skipMenu.Items.Add(new ToolStripSeparator());
        skipMenu.Items.Add("跳过此版本", null, (_, _) =>
        {
            if (_lblUpdateStatus.Tag is not UpdateInfo info) return;
            _cfg.SkippedVersion = info.Version.ToString();
            PersistConfig();
            ClearPendingUpdate(deleteTemp: true);
            SetUpdateStatus($"已跳过 {info.Tag}", SystemColors.GrayText, clickable: true);
            Log($"已跳过版本 {info.Tag}。");
        });
        skipMenu.Opening += (_, _) =>
        {
            foreach (ToolStripItem menuItem in skipMenu.Items)
                if (menuItem.Text == "跳过此版本") menuItem.Enabled = _lblUpdateStatus.Tag is UpdateInfo;
        };
        _lblUpdateStatus.ContextMenuStrip = skipMenu;

        bottom.Controls.Add(bottomLeft, 0, 0);
        bottom.Controls.Add(_lblUpdateStatus, 1, 0);

        // ---------- 主体：列表/日志在左，操作栏在右 ----------
        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Padding = new Padding(6, 0, 6, 0),
            Margin = new Padding(0),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, Sc(128)));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        body.Controls.Add(_splitGrid, 0, 0);
        body.Controls.Add(rail, 1, 0);

        // 先加 Fill，再加 Top/Bottom：WinForms 按反向 z-order 停靠，Fill 最后取剩余空间
        Controls.Add(body);
        Controls.Add(bottom);
        Controls.Add(top);


        BuildContextMenu();

        ApplyModeUi(log: false);
        UpdateCounters();
        FormClosing += OnFormClosing;
        KeyDown += OnShortcut;

        // 整个窗口都能接文件：给每个子控件挂同一套拖放处理（列表/空状态/日志/按钮/参数框均可）
        EnableWholeWindowDrop(this);

        ResumeLayout(true);
    }

    private void EnableWholeWindowDrop(Control control)
    {
        control.AllowDrop = true;
        control.DragEnter += OnDragEnter;
        control.DragLeave += (_, _) => ResetDropHighlight();
        control.DragDrop += OnDragDrop;
        foreach (Control child in control.Controls) EnableWholeWindowDrop(child);
    }

    /// <summary>
    /// WinForms 的 Dpi 自动缩放与手工 Sc() 混用时，MinimumSize 会被缩成略小于 1.5 倍的值；
    /// 在自动缩放完成后按实际 DeviceDpi 重设一次，保证 150% 下最小窗仍能完整容纳右栏全部按钮。
    /// </summary>
    private void NormalizeDpiMinimumSize()
    {
        var min = new Size(Sc(880), Sc(520));
        MinimumSize = min;
        if (Width < min.Width || Height < min.Height)
            Size = new Size(Math.Max(Width, min.Width), Math.Max(Height, min.Height));
    }

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        NormalizeDpiMinimumSize();
        RestoreWindow();
        var headerHeight = GetListHeaderHeight();
        if (_logHeader.Height != headerHeight) _logHeader.Height = headerHeight;
        LayoutColumns();
    }

    protected override void OnDpiChanged(DpiChangedEventArgs e)
    {
        var oldDpi = e.DeviceDpiOld;
        var newDpi = e.DeviceDpiNew;
        base.OnDpiChanged(e);
        NormalizeDpiMinimumSize();
        if (_logHeight > 0 && oldDpi > 0 && newDpi > 0 && newDpi != oldDpi)
        {
            _logHeight = (int)Math.Round(_logHeight * (double)newDpi / oldDpi);
            ApplyLogHeight(_logHeight);
        }
    }

    /// <summary>当前打印模式：0 日常 / 1 封面内容分打 / 2 封皮按页分打 / 3 成套打印。</summary>
    private int SelectedModeIndex => _rbModeSet.Checked ? 3 : _rbModePage.Checked ? 2 : _rbModeCover.Checked ? 1 : 0;

    private int CoverSourceIndex => _cboCoverSource?.SelectedIndex == 1 ? 1 : 0;

    private string ModeName => SelectedModeIndex switch
    {
        1 => "封面/内容分打",
        2 => "封皮按页分打",
        3 => "成套打印",
        _ => "日常打印",
    };

    private void OnModeRadioChanged(object? sender, EventArgs e)
    {
        if (sender is RadioButton { Checked: false }) return;
        if (_batchRunning) return;

        ApplyModeUi(log: true);
        // 切换即保存：即使随后异常退出/被杀，下次启动仍能沿用该模式；模式参数在关闭时统一保存
        _cfg.PrintMode = SelectedModeIndex;
        PersistConfig();
    }

    /// <summary>切换模式时只切换参数面板和提示；三段始终占位，顶部高度不变，列表不跳动。</summary>
    private void ApplyModeUi(bool log)
    {
        var mode = SelectedModeIndex;
        _dailyParams.Visible = mode is 0 or 3;
        _coverParams.Visible = mode == 1;
        _pageParams.Visible = mode == 2;
        var setMode = mode == 3;
        _lblCopiesParam.Text = setMode ? "套数" : "份数";
        _lblCopiesUnit.Text = setMode ? "套" : "份";
        _lblIntervalParam.Visible = !setMode;
        _numInterval.Visible = !setMode;
        _lblIntervalUnit.Visible = !setMode;
        _lblPagesParam.Visible = !setMode;
        _txtPages.Visible = !setMode;
        RefreshCoverFileUi();

        if (!log || _log is null) return;
        if (mode == 1 && SelectedCoverTemplate is { } sequenceTemplate)
        {
            var sequencePlan = CoverSequenceParser.Parse(sequenceTemplate.Pattern, out _);
            if (sequencePlan is not null)
                Log($"切换为封面/内容分打（封皮来源：{(CoverSourceIndex == 1 ? "两个文件" : "同一文档")}；顺序模板：{CoverSequenceDisplayName(sequenceTemplate)}）：封皮 {sequencePlan.CoverCopies} 份、内容 {sequencePlan.ContentCopies} 份。");
            else
                Log("切换为封面/内容分打（顺序模板无效，请重新选择）。");
        }
        else if (mode == 1)
            Log($"切换为封面/内容分打（封皮来源：{(CoverSourceIndex == 1 ? "两个文件" : "同一文档")}）：封皮 {(int)_numCoverCopies.Value} 份、内容 {(int)_numContentCopies.Value} 份。");
        else if (mode == 2)
            Log($"切换为封皮按页分打：前 {(int)_numPageCoverPages.Value} 页封皮，每页 {(int)_numPageCoverCopies.Value} 份，内容 {(int)_numPageContentCopies.Value} 份。");
        else if (mode == 3)
            Log($"切换为{BuildSetHint(out _)}");
        else
            Log("切换为日常打印。");
    }

    private void OnCoverSourceChanged(object? sender, EventArgs e)
    {
        if (_cboCoverSource is null || _cboCoverSource.SelectedIndex < 0) return;
        if (_batchRunning) return;
        _dualSwap = false;
        _cfg.CoverSource = CoverSourceIndex;
        PersistConfig();
        RefreshCoverFileUi();
        if (_lblModeHint is not null)
            Log(CoverSourceIndex == 1 ? "封面来源切换为两个文件（封皮 + 内容）。" : "封面来源切换为同一文档（第 1 页作封皮）。");
    }

    private void NormalizeCoverSequenceState()
    {
        _cfg.CoverSequenceTemplates ??= new List<CoverSequenceTemplate>();
        _cfg.CoverSequenceTemplates = _cfg.CoverSequenceTemplates.Where(t => t is not null).ToList();
        _cfg.CoverSequenceTemplateId ??= string.Empty;
        if (_cfg.CoverSequenceTemplateId.Length > 0 && GetValidCoverTemplate(_cfg.CoverSequenceTemplateId) is null)
            _cfg.CoverSequenceTemplateId = string.Empty;
    }

    private CoverSequenceTemplate? GetValidCoverTemplate(string? id)
    {
        if (string.IsNullOrEmpty(id)) return null;
        foreach (var template in _cfg.CoverSequenceTemplates)
        {
            if (template is null || !string.Equals(template.Id, id, StringComparison.Ordinal)) continue;
            if (CoverSequenceParser.Parse(template.Pattern, out _) is not null) return template;
        }
        return null;
    }

    private CoverSequenceTemplate? SelectedCoverTemplate => GetValidCoverTemplate(_cfg.CoverSequenceTemplateId);

    private static string CoverSequenceDisplayName(CoverSequenceTemplate? template) =>
        template is null ? "默认规则（先补后交替）" : (string.IsNullOrWhiteSpace(template.Name) ? "（未命名模板）" : template.Name.Trim());

    private void ShowCoverSequenceMenu()
    {
        if (_running || _coverSeqMenu is null) return;
        PopulateCoverSequenceMenu();
        _coverSeqMenu.Show(_lnkCoverSequence, new Point(0, _lnkCoverSequence.Height));
    }

    private void PopulateCoverSequenceMenu()
    {
        _coverSeqMenu.Items.Clear();
        var selected = SelectedCoverTemplate;
        var def = new ToolStripMenuItem("默认规则（先补后交替）")
        {
            Checked = selected is null,
            ToolTipText = CoverSourceIndex == 1
                ? "两个文件：先补 P−N 份封皮，再循环 N 次（封皮 → 内容）。"
                : "同一文档：第 1 页按封皮，其余按内容；需 P≥N。",
        };
        def.Click += (_, _) => PostToUi(() => SelectCoverSequence(string.Empty));
        _coverSeqMenu.Items.Add(def);

        if (_cfg.CoverSequenceTemplates.Count > 0) _coverSeqMenu.Items.Add(new ToolStripSeparator());
        foreach (var template in _cfg.CoverSequenceTemplates)
        {
            var plan = CoverSequenceParser.Parse(template.Pattern, out var error);
            var label = CoverSequenceDisplayName(template);
            var item = new ToolStripMenuItem(plan is null ? $"{label}（模板无效）" : label)
            {
                Enabled = plan is not null,
                Checked = plan is not null && ReferenceEquals(template, selected),
                ToolTipText = plan is null
                    ? error ?? "模板无效"
                    : $"{template.Pattern}  →  {CoverSequenceParser.DescribeSteps(plan.Steps)}（封皮 {plan.CoverCopies} 份、内容 {plan.ContentCopies} 份）",
            };
            var id = template.Id;
            item.Click += (_, _) => PostToUi(() => SelectCoverSequence(id));
            _coverSeqMenu.Items.Add(item);
        }
        _coverSeqMenu.Items.Add(new ToolStripSeparator());
        var manage = new ToolStripMenuItem("管理顺序模板…");
        manage.Click += (_, _) => PostToUi(ManageCoverSequences);
        _coverSeqMenu.Items.Add(manage);
    }

    private void SelectCoverSequence(string id)
    {
        if (_running || _batchRunning || string.Equals(_cfg.CoverSequenceTemplateId, id, StringComparison.Ordinal)) return;
        if (id.Length > 0 && GetValidCoverTemplate(id) is null) return;
        _cfg.CoverSequenceTemplateId = id;
        PersistConfig();
        RefreshCoverFileUi();
        Log($"封面/内容输出顺序：{CoverSequenceDisplayName(SelectedCoverTemplate)}。");
    }

    private void ManageCoverSequences()
    {
        if (_running || _batchRunning) return;
        using var dlg = new CoverSequenceManagerForm(_cfg.CoverSequenceTemplates);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        _cfg.CoverSequenceTemplates = dlg.CoverSequenceTemplates;
        NormalizeCoverSequenceState();
        PersistConfig();
        RefreshCoverFileUi();
        Log($"顺序模板已保存：{_cfg.CoverSequenceTemplates.Count} 条；当前顺序：{CoverSequenceDisplayName(SelectedCoverTemplate)}。");
    }

    private string BuildCoverSequenceTooltip()
    {
        var template = SelectedCoverTemplate;
        if (template is null)
            return CoverSourceIndex == 1
                ? "封面/内容输出顺序：默认规则（先补 P−N 份封皮，再循环 N 次 封皮→内容）。点击切换自定义模板或管理模板。"
                : "封面/内容输出顺序：默认规则（第 1 页按封皮，其余按内容，需 P≥N）。点击切换自定义模板或管理模板。";
        var plan = CoverSequenceParser.Parse(template.Pattern, out var error);
        if (plan is null) return $"顺序模板「{template.Name}」无效：{error}";
        var meaning = CoverSourceIndex == 1
            ? "两个文件：皮 = 一份封皮文件，内 = 一份内容文件。"
            : "同一文档：皮 = 第 1 页（封皮），内 = 第 2 页到末页（内容）；至少需 2 页。";
        return $"封面/内容输出顺序：{CoverSequenceDisplayName(template)}\r\n模板：{template.Pattern}\r\n{meaning}\r\n输出：{CoverSequenceParser.DescribeSteps(plan.Steps)}\r\n模板份数：封皮 {plan.CoverCopies} 份、内容 {plan.ContentCopies} 份。点击切换或管理模板。";
    }

    private void SwapCoverRoles()
    {
        if (_running || _batchRunning) return;
        _dualSwap = !_dualSwap;
        RefreshCoverFileUi();
        if (_list is not null && _list.Items.Count == 2)
        {
            var first = (string)_list.Items[0].Tag!;
            var second = (string)_list.Items[1].Tag!;
            var pair = CoverFilePairer.Pair(first, second, _dualSwap);
            if (pair is not null)
                Log($"已互换封皮/内容：封皮 → {Path.GetFileName(pair.CoverPath)}，内容 → {Path.GetFileName(pair.ContentPath)}。");
        }
    }

    private bool CanPairDualCover()
    {
        if (_list is null || _list.Items.Count < 2) return false;
        var paths = _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList();
        if (!paths.All(PrintFileKinds.IsWord)) return false;
        return paths.Count == 2
            ? CoverFilePairer.Pair(paths[0], paths[1], _dualSwap) is not null
            : paths.Count % 2 == 0 && CoverFilePairer.PairMany(paths, false, out _) is not null;
    }

    /// <summary>
    /// 仅「封面/内容分打 + 两个文件」时：给两个文件加角色前缀，并显示/启用「互换」。
    /// 其他模式恢复纯文件名，避免角色标识残留。
    /// </summary>
    private void RefreshCoverFileUi()
    {
        if (_list is null) return;
        var coverActive = SelectedModeIndex == 1;
        var dualActive = coverActive && CoverSourceIndex == 1;
        var setActive = SelectedModeIndex == 3;
        var selectedTemplate = coverActive ? SelectedCoverTemplate : null;
        var customActive = selectedTemplate is not null;
        if (_lnkCoverSequence is not null)
        {
            _lnkCoverSequence.Visible = coverActive;
            _lnkCoverSequence.Enabled = !_running && !_batchRunning;
            var sequenceName = selectedTemplate is null ? "默认规则" : CoverSequenceDisplayName(selectedTemplate);
            _lnkCoverSequence.Text = $"顺序：{ShortName(sequenceName, 14)} ▾";
            _modeHintTip?.SetToolTip(_lnkCoverSequence, BuildCoverSequenceTooltip());
        }
        if (_lnkBatchSet is not null)
        {
            _lnkBatchSet.Visible = setActive;
            _lnkBatchSet.Enabled = setActive && !_running && !_batchRunning;
        }
        if (_btnHelp is not null) _btnHelp.Enabled = !_running && !_batchRunning;
        if (_btnStart is not null)
        {
            _btnStart.Text = setActive ? "成套清单…" : "开始打印";
            if (!_running && !_batchRunning) _btnStart.Enabled = setActive || _list.Items.Count > 0;
        }
        foreach (var control in _coverCountControls)
            control.Visible = !customActive;
        if (!dualActive || _list.Items.Count != 2) _dualSwap = false;
        var canPair = dualActive && CanPairDualCover();
        var roles = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (canPair)
        {
            if (_list.Items.Count == 2)
            {
                var pair = CoverFilePairer.Pair((string)_list.Items[0].Tag!, (string)_list.Items[1].Tag!, _dualSwap);
                if (pair is not null)
                {
                    roles[pair.CoverPath] = "封皮";
                    roles[pair.ContentPath] = "内容";
                }
            }
            else
            {
                var pairs = CoverFilePairer.PairMany(_list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList(), false, out _);
                if (pairs is not null)
                    foreach (var p in pairs)
                    {
                        roles[p.CoverPath] = "封皮";
                        roles[p.ContentPath] = "内容";
                    }
            }
        }

        foreach (ListViewItem item in _list.Items)
        {
            var path = (string)item.Tag!;
            item.Text = Path.GetFileName(path);
        }
        foreach (ListViewItem item in _list.Items)
        {
            var path = (string)item.Tag!;
            if (roles.TryGetValue(path, out var role)) item.Text = role + "｜" + Path.GetFileName(path);
            else if (setActive)
            {
                var scope = SetPrintPlanBuilder.DescribeScope(path, GetSetRange(path));
                item.Text = Path.GetFileName(path) + $" ［{scope}］";
            }
        }
        if (_btnSwapCover is not null)
        {
            _btnSwapCover.Visible = dualActive;
            _btnSwapCover.Enabled = dualActive && canPair && _list.Items.Count == 2 && !_running && !_batchRunning;
        }
        UpdateModeHint();
    }

    private string GetSetRange(string path) =>
        _setRanges.TryGetValue(path, out var range) ? range : string.Empty;

    private static string DescribeSetOrder(SetPrintPlan plan) =>
        string.Join(" → ", plan.Items.Select(i => $"{Path.GetFileName(i.Path)}（{i.Scope}）"));

    private string BuildSetHint(out bool valid)
    {
        valid = true;
        if (_list is null || _list.Items.Count == 0)
            return "成套打印：点右侧「成套清单…」用当前列表或选父文件夹自动生成清单；核对后开始，可保存/导入导出方案。";
        return $"成套打印：当前列表 {_list.Items.Count} 个文件；点右侧「成套清单…」核对文件、范围和套数后开始（也可在清单里改为按文件夹生成多组）。";
    }

    private void UpdateModeHint()
    {
        if (_lblModeHint is null) return;
        var interval = _numInterval is null ? 0 : (int)_numInterval.Value;
        var pagesText = (_txtPages?.Text ?? string.Empty).Trim();
        var pagesHint = pagesText.Length == 0 ? "全部" : (pagesText.Length > 22 ? pagesText[..22] + "…" : pagesText);
        var valid = true;
        var text = SelectedModeIndex switch
        {
            1 when CoverSourceIndex == 1 => BuildDualFileHint(out valid),
            1 when SelectedCoverTemplate is not null => BuildSameDocTemplateHint(out valid),
            1 => "第 1 页按封皮，其余按内容；请使用单面打印。",
            2 => $"前 {(int)_numPageCoverPages.Value} 页为封皮，每页按页分组；其余为内容；请使用单面打印。",
            3 => BuildSetHint(out valid),
            _ => $"间隔 {interval} 秒（每份/作业之间）；页范围：{pagesHint}（Word/PDF 按页，表格按工作表序号）。",
        };
        _lblModeHint.ForeColor = valid ? SystemColors.GrayText : Color.Firebrick;
        _lblModeHint.Text = text;
        _modeHintTip?.SetToolTip(_lblModeHint, text);
    }

    private string BuildDualFileHint(out bool valid)
    {
        valid = false;
        var template = SelectedCoverTemplate;
        CoverPairPlan? customPlan = null;
        if (template is not null)
        {
            customPlan = CoverSequenceParser.Parse(template.Pattern, out var patternError);
            if (customPlan is null)
                return $"顺序模板「{CoverSequenceDisplayName(template)}」无效：{patternError}";
        }
        else
        {
            var defaultCoverCopies = _numCoverCopies is null ? 0 : (int)_numCoverCopies.Value;
            var defaultContentCopies = _numContentCopies is null ? 0 : (int)_numContentCopies.Value;
            if (defaultCoverCopies < defaultContentCopies)
                return $"封皮份数（{defaultCoverCopies}）不能小于内容份数（{defaultContentCopies}）；请调整份数，仅支持单面打印。";
        }
        if (!CanPairDualCover())
        {
            if (_list is { Items.Count: 2 })
            {
                var a = (string)_list.Items[0].Tag!;
                var b = (string)_list.Items[1].Tag!;
                if (PrintFileKinds.IsWord(a) && PrintFileKinds.IsWord(b))
                    return "无法配对封皮/内容：请放入两个不同的 Word 文档。";
            }
            if (customPlan is not null)
                return $"已选顺序模板「{CoverSequenceDisplayName(template)}」（{CoverSequenceParser.DescribeSteps(customPlan.Steps)}）；列表需放 1 个封皮 + 1 个内容，或成对的多对文档（当前 {_list!.Items.Count} 个，均为 docx/doc）；仅单面打印。";
            return $"两个文件：列表放 1 个封皮 + 1 个内容（均为 docx/doc），也可放多对（如 项目A-封皮.docx + 项目A-内容.docx…，当前 {_list!.Items.Count} 个）；文件名带「封皮」「报验」「报审」「封面」的自动认作封皮；仅单面打印。";
        }

        if (_list!.Items.Count > 2)
        {
            var pairs = CoverFilePairer.PairMany(_list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList(), false, out _);
            if (pairs is null) return "无法自动配成多对封皮/内容，请检查文件名或分批打印。";
            if (customPlan is not null)
                return $"批量已配 {pairs.Count} 对（{_list.Items.Count} 个文件）；每对顺序：{CoverSequenceParser.DescribeSteps(customPlan.Steps)}；请使用单面打印。";
            var batchCover = _numCoverCopies is null ? 0 : (int)_numCoverCopies.Value;
            var batchContent = _numContentCopies is null ? 0 : (int)_numContentCopies.Value;
            return $"批量已配 {pairs.Count} 对（{_list.Items.Count} 个文件）；每对：封皮 {batchCover} 份、内容 {batchContent} 份；请使用单面打印。";
        }

        var pair = CoverFilePairer.Pair((string)_list!.Items[0].Tag!, (string)_list.Items[1].Tag!, _dualSwap);
        if (pair is null) return "无法配对封皮/内容，请放入两个不同的 Word 文档。";
        valid = true;
        if (customPlan is not null)
        {
            var customPrefix = _dualSwap ? "已互换" : "已配对";
            return $"{customPrefix}：{CoverSequenceParser.DescribeSteps(customPlan.Steps)}；请使用单面打印。";
        }
        var coverCopies = _numCoverCopies is null ? 0 : (int)_numCoverCopies.Value;
        var contentCopies = _numContentCopies is null ? 0 : (int)_numContentCopies.Value;
        var extra = coverCopies - contentCopies;
        var order = extra > 0
            ? $"先补 {extra} 张封皮，再（封皮 → 内容）×{contentCopies}"
            : $"（封皮 → 内容）×{contentCopies}";
        var prefix = _dualSwap ? "已互换" : "已配对";
        return $"{prefix}：{Path.GetFileName(pair.CoverPath)}（封皮）×{coverCopies}、{Path.GetFileName(pair.ContentPath)}（内容）×{contentCopies}；输出：{order}；请使用单面打印。";
    }

    private string BuildSameDocTemplateHint(out bool valid)
    {
        valid = false;
        var template = SelectedCoverTemplate;
        if (template is null) return "第 1 页按封皮，其余按内容；请使用单面打印。";
        var plan = CoverSequenceParser.Parse(template.Pattern, out var error);
        if (plan is null)
            return $"顺序模板「{CoverSequenceDisplayName(template)}」无效：{error}";
        valid = true;
        return $"顺序：{CoverSequenceParser.DescribeSteps(plan.Steps)}（皮=第 1 页，内=第 2 页起；文档至少 2 页）；请使用单面打印。";
    }

    private Button NewButton(string text, bool enabled = true) => new()
    {
        Text = text,
        AutoSize = true,
        Anchor = AnchorStyles.Left,
        Enabled = enabled,
        Padding = new Padding(8, 1, 8, 1),
        Margin = new Padding(0, 0, 4, 0),
    };

    private static Label NewLabel(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Margin = new Padding(0),
    };

    private Label NewStatusSlot(string text, string accessibleName, Font font, Padding margin)
    {
        var label = new Label
        {
            Text = text,
            AutoSize = false,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            AutoEllipsis = true,
            ForeColor = SystemColors.GrayText,
            Cursor = Cursors.Hand,
            Margin = margin,
            AccessibleName = accessibleName,
            Font = font,
        };
        label.Click += (_, _) => _ = RefreshSelectedStatusAsync();
        return label;
    }

    /// <summary>份数：滚轮每格只走 1（不吃系统加速），上下箭头同样 1。</summary>
    private void OnCopiesWheel(object? sender, MouseEventArgs e)
    {
        if (e is HandledMouseEventArgs handled) handled.Handled = true;
        if (sender is not NumericUpDown num) return;
        var step = e.Delta > 0 ? 1 : -1;
        num.Value = Math.Clamp(num.Value + step, num.Minimum, num.Maximum);
    }

    /// <summary>按当前 DPI 缩放像素值（列宽、固定尺寸用）。</summary>
    private int Sc(int value) => (int)Math.Round(value * DeviceDpi / 96.0);

    /// <summary>
    /// 列宽：页数/状态/耗时按"实际会出现的文字"现场量出来，文件名吃掉剩余宽度。
    /// 量的是这一列可能出现的最宽文本（含表头），所以打印过程中文字变化也不会让列宽跳动。
    /// </summary>
    private void LayoutColumns()
    {
        if (_list.Columns.Count < 4) return;
        var total = _list.ClientSize.Width;
        if (total <= 0) return;

        var padding = Sc(20);
        int Measure(string text) =>
            TextRenderer.MeasureText(text, _list.Font, new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding).Width + padding;

        var pages = Math.Max(Sc(38), new[] { "页数/表数", "9999", "999 表" }.Max(Measure));
        var status = Math.Max(Sc(58), new[] { "状态", "待打印", "打印中…", "正在送印…", "正在打开表格…", "间隔等待 600s…", "完成", "失败", "已取消" }.Max(Measure));
        var elapsed = Math.Max(Sc(48), new[] { "耗时", "999.9s" }.Max(Measure));

        var name = Math.Max(Sc(120), total - pages - status - elapsed - Sc(6));
        ApplyColumnWidths(name, pages, status, elapsed);

        // 缩放窗口时 ListView 偶尔会残留横向滚动条（列宽明明没超），按实际样式位自纠一次
        if (ListHasHorizontalScroll() && name > Sc(120))
        {
            name = Math.Max(Sc(120), name - SystemInformation.VerticalScrollBarWidth - Sc(4));
            ApplyColumnWidths(name, pages, status, elapsed);
        }

        PositionEmptyHint();
    }

    /// <summary>表头拿不到时（句柄还没建好）的兜底高度：96 DPI 实测 24px。</summary>
    private const int DefaultListHeaderHeight = 24;

    private const int LVM_GETHEADER = 0x101F;

    [StructLayout(LayoutKind.Sequential)]
    private struct Rect
    {
        public int Left, Top, Right, Bottom;
    }

    [DllImport("user32.dll")]
    private static extern bool GetWindowRect(IntPtr hWnd, out Rect lpRect);

    /// <summary>取列表原生表头的真实高度（随主题和 DPI 变化），不再写死 24。</summary>
    private int GetListHeaderHeight()
    {
        if (_list.IsHandleCreated)
        {
            try
            {
                var header = SendMessage(_list.Handle, LVM_GETHEADER, IntPtr.Zero, IntPtr.Zero);
                if (header != IntPtr.Zero && GetWindowRect(header, out var rc))
                {
                    var h = rc.Bottom - rc.Top;
                    if (h > 0) return h;
                }
            }
            catch { }
        }
        return Sc(DefaultListHeaderHeight);
    }

    /// <summary>列表为空时，提示文字只铺在表头下面，表头始终可见。</summary>
    private void PositionEmptyHint()
    {
        if (_lblEmpty is null || _lblEmpty.Parent is null || !_list.IsHandleCreated) return;

        // 提示层放在 ListView 客户区（不含 1px 边框）内，避免盖住边框和表头。
        var header = GetListHeaderHeight();
        var origin = _lblEmpty.Parent.PointToClient(_list.PointToScreen(Point.Empty));
        var bodyHeight = Math.Max(0, _list.ClientSize.Height - header);
        var bounds = new Rectangle(origin.X, origin.Y + header, _list.ClientSize.Width, bodyHeight);
        if (_lblEmpty.Bounds != bounds) _lblEmpty.Bounds = bounds;
    }

    private void ApplyColumnWidths(int name, int pages, int status, int elapsed)
    {
        _list.Columns[0].Width = name;
        _list.Columns[1].Width = pages;
        _list.Columns[2].Width = status;
        _list.Columns[3].Width = elapsed;
    }

    private const int GWL_STYLE = -16;
    private const int WS_HSCROLL = 0x00100000;

    [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = false)]
    private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

    private bool ListHasHorizontalScroll()
    {
        if (!_list.IsHandleCreated) return false;
        try { return (GetWindowLong(_list.Handle, GWL_STYLE) & WS_HSCROLL) != 0; }
        catch { return false; }
    }

    private const int EM_SETMARGINS = 0x00D3;
    private const int EC_LEFTMARGIN = 0x0001;
    private const int EC_RIGHTMARGIN = 0x0002;

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

    /// <summary>日志文字左侧留白，和列表文字（距边框约 8px）对齐，不贴着边框写。</summary>
    private void ApplyLogMargins()
    {
        if (!_log.IsHandleCreated) return;
        try
        {
            var left = Sc(6);
            var right = Sc(8);
            var margins = (IntPtr)((left & 0xFFFF) | ((right & 0xFFFF) << 16));
            SendMessage(_log.Handle, EM_SETMARGINS, (IntPtr)(EC_LEFTMARGIN | EC_RIGHTMARGIN), margins);
        }
        catch { }
    }

    private void BuildContextMenu()
    {
        var menu = new ContextMenuStrip();
        _contextMenu = menu;
        void Add(string text, Action action) => menu.Items.Add(text, null, (_, _) => PostToUi(action));
        Add("打印选中(&P)", PrintSelectedOnly);
        Add("移除选中(&R)", RemoveSelected);
        Add("打开文档(&D)", OpenSelectedFile);
        Add("打开所在文件夹(&O)", OpenContainingFolder);
        menu.Items.Add(new ToolStripSeparator());
        Add("添加文件(&A)…", AddFilesDialog);
        Add("清空列表(&C)", ClearList);
        Add("说明…(&H)", OpenInstructions);
        Add("成套清单(&L)…", () => OpenSetBatchWorkbench(preferFolder: false));
        menu.Opening += (_, _) =>
        {
            var hasSelection = _list.SelectedItems.Count > 0;
            var busy = _running || _batchRunning;
            foreach (ToolStripItem item in menu.Items)
            {
                if (item is ToolStripSeparator) continue;
                var text = item.Text ?? string.Empty;
                if (text.StartsWith("添加") || text.StartsWith("清空")) item.Enabled = !busy;
                else if (text.StartsWith("说明"))
                {
                    item.Visible = true;
                    item.Enabled = !busy;
                }
                else if (text.StartsWith("成套清单"))
                {
                    item.Visible = SelectedModeIndex == 3;
                    item.Enabled = !busy && SelectedModeIndex == 3;
                }
                else item.Enabled = !busy && hasSelection;
            }
        };
        _list.ContextMenuStrip = menu;
        // 空列表时提示层盖住列表；右键也要能「添加文件…」，不然删掉工具条后空状态只剩拖放/双击
        foreach (var c in _emptyMenuTargets) c.ContextMenuStrip = menu;
    }

    private void OnShortcut(object? sender, KeyEventArgs e)
    {
        if (e.Control && e.KeyCode == Keys.O) { AddFilesDialog(); e.Handled = true; }
        else if (e.Control && e.KeyCode == Keys.Enter) { _btnStart.PerformClick(); e.Handled = true; }
        else if (e.KeyCode == Keys.F5) { if (!_running && !_batchRunning) LoadPrinters(); e.Handled = true; }
    }

    // ------------------------------------------------------------------ 打印机

    private void LoadPrinters()
    {
        if (_loadingPrinters) return;
        _loadingPrinters = true;
        _ = LoadPrintersAsync();
    }

    private async Task LoadPrintersAsync()
    {
        try
        {
            // 枚举网络打印机/驱动可能很慢，放后台，绝不阻塞 UI
            var printers = await Task.Run(Spooler.ListPrinters);
            if (IsDisposed) return;
            _printers = printers;

            var keep = (_cboPrinter.SelectedItem as PrinterEntry)?.Name ?? _cfg.Printer;

            _cboPrinter.BeginUpdate();
            _cboPrinter.Items.Clear();
            foreach (var p in printers) _cboPrinter.Items.Add(p);
            _cboPrinter.EndUpdate();

            var pick = printers.FirstOrDefault(p => p.Name == keep)
                       ?? printers.FirstOrDefault(p => p.IsDefault)
                       ?? printers.FirstOrDefault();
            if (pick is not null) _cboPrinter.SelectedItem = pick;

            if (printers.Count == 0) Log("[警告] 没有找到任何打印机。");
            else Log($"打印机列表：{printers.Count} 台。");

            // 端口/在线状态要问驱动，网络打印机会慢几百毫秒 —— 同样放后台
            _ = Task.Run(() =>
            {
                foreach (var p in printers)
                {
                    try { p.RefreshDetails(); } catch { }
                }
                PostToUi(RefreshPrinterLabels);
            });
        }
        catch (Exception ex)
        {
            if (!IsDisposed) Log("[错误] 读取打印机列表失败：" + ex.Message);
        }
        finally
        {
            _loadingPrinters = false;
        }
    }

    private void RefreshPrinterLabels()
    {
        if (IsDisposed || _printers.Count == 0) return;

        var keep = (_cboPrinter.SelectedItem as PrinterEntry)?.Name;
        _cboPrinter.BeginUpdate();
        _cboPrinter.Items.Clear();
        foreach (var p in _printers) _cboPrinter.Items.Add(p);
        _cboPrinter.EndUpdate();

        var pick = _printers.FirstOrDefault(p => p.Name == keep) ?? _printers.FirstOrDefault();
        if (pick is not null) _cboPrinter.SelectedItem = pick;

        ShowPrinterHint();
        _ = RefreshSelectedStatusAsync();
    }

    /// <summary>
    /// 探测当前选中打印机的状态：后台状态（spooler）+ 网络打印机的 PJL 设备状态。
    /// 只更新「设备：xxx」标签和 tooltip，不阻塞界面、不影响任何打印行为。
    /// </summary>
    private async Task RefreshSelectedStatusAsync(bool showProgress = true)
    {
        _statusCts?.Cancel();
        _statusCts?.Dispose();
        var cts = new CancellationTokenSource();
        _statusCts = cts;
        var seq = ++_statusSeq;
        var printer = Selected;

        if (printer is null)
        {
            PostToUi(() =>
            {
                if (seq != _statusSeq) return;
                SetDeviceStatus("—", SystemColors.GrayText, "未选择打印机。");
                SetStatusPlaceholders("未选择打印机。");
            });
            return;
        }

        if (_running || _batchRunning)
        {
            PostToUi(() =>
            {
                if (seq != _statusSeq) return;
                SetDeviceStatus("打印中", Color.FromArgb(0, 80, 170), "本机正在批量打印；打印结束后会自动刷新设备状态。");
                SetStatusPlaceholders("本机正在批量打印；打印结束后再刷新耗材/纸盒/告警。");
            });
            return;
        }

        if (showProgress)
        {
            PostToUi(() =>
            {
                if (seq != _statusSeq) return;
                SetDeviceStatus("检测中…", SystemColors.GrayText, $"正在探测「{printer.Name}」…");
                SetStatusPlaceholders($"正在探测「{printer.Name}」…");
            });
        }

        try
        {
            var snapshot = await PrinterStatusProbe.ProbeAsync(printer, cts.Token).ConfigureAwait(false);
            if (cts.IsCancellationRequested) return;
            PostToUi(() =>
            {
                if (seq != _statusSeq || Selected?.Name != printer.Name) return;
                ApplyStatusSnapshot(snapshot);
            });
        }
        catch (OperationCanceledException) { }
        catch
        {
            PostToUi(() =>
            {
                if (seq == _statusSeq && Selected?.Name == printer.Name)
                {
                    SetDeviceStatus("未知", SystemColors.GrayText, $"设备状态探测失败：{printer.Name}");
                    SetStatusPlaceholders("设备状态探测失败。");
                }
            });
        }
    }

    private void SetDeviceStatus(string shortText, Color color, string tooltip)
    {
        _lblDeviceStatus.Text = $"设备：{shortText}";
        _lblDeviceStatus.ForeColor = color;
        _deviceTip?.SetToolTip(_lblDeviceStatus, tooltip + "\r\n点击可重新探测");
    }

    private void ApplyStatusSnapshot(PrinterStatusSnapshot snapshot)
    {
        _lastSnapshot = snapshot;
        _lastSnapshotPrinterName = Selected?.Name;
        SetDeviceStatus(snapshot.ShortText, StatusColor(snapshot.ShortText), snapshot.Tooltip);
        _lblReadiness.Text = snapshot.ReadinessText;
        _lblReadiness.ForeColor = ReadinessColor(snapshot.ReadinessLevel);
        _lblReadiness.BackColor = ReadinessBackColor(snapshot.ReadinessLevel);
        _deviceTip?.SetToolTip(_lblReadiness, snapshot.ReadinessTip + "\r\n点击可重新探测");
        _lblSupplies.Text = $"耗材：{snapshot.SuppliesText}";
        _lblSupplies.ForeColor = SlotColor(snapshot.SuppliesLevel);
        _deviceTip?.SetToolTip(_lblSupplies, snapshot.SuppliesTip + "\r\n点击可重新探测");
        _lblTrays.Text = $"纸盒：{snapshot.TraysText}";
        // 单个纸盒空/低不把整行染黄（否则所有数字都像异常）；只在整行级别严重（全空）时标红。
        _lblTrays.ForeColor = snapshot.TraysLevel >= 3 ? Color.Firebrick : SystemColors.ControlText;
        _deviceTip?.SetToolTip(_lblTrays, snapshot.TraysTip + "\r\n点击可重新探测");
        _lblAlerts.Text = $"告警：{snapshot.AlertsText}";
        _lblAlerts.ForeColor = SlotColor(snapshot.AlertLevel);
        _deviceTip?.SetToolTip(_lblAlerts, snapshot.AlertsTip + "\r\n点击可重新探测");
    }

    private void SetStatusPlaceholders(string tip)
    {
        _lblReadiness.Text = "● —";
        _lblReadiness.ForeColor = SystemColors.GrayText;
        _lblReadiness.BackColor = Color.FromArgb(235, 237, 240);
        _lblSupplies.Text = "耗材：—";
        _lblTrays.Text = "纸盒：—";
        _lblAlerts.Text = "告警：—";
        _lblSupplies.ForeColor = SystemColors.GrayText;
        _lblTrays.ForeColor = SystemColors.GrayText;
        _lblAlerts.ForeColor = SystemColors.GrayText;
        _deviceTip?.SetToolTip(_lblSupplies, tip);
        _deviceTip?.SetToolTip(_lblTrays, tip);
        _deviceTip?.SetToolTip(_lblAlerts, tip);
        _deviceTip?.SetToolTip(_lblReadiness, tip);
    }

    private void ShowDeviceDetails(Form? owner = null)
    {
        var snapshot = _lastSnapshot;
        var printer = Selected;
        if (snapshot is null || printer is null ||
            !string.Equals(_lastSnapshotPrinterName, printer.Name, StringComparison.Ordinal)) return;
        using var form = new DeviceDetailsForm(printer.Name, snapshot, printer);
        form.ShowDialog(owner ?? this);
    }

    private static Color SlotColor(int level) => level switch
    {
        3 => Color.Firebrick,
        2 => Color.FromArgb(180, 95, 0),
        1 => SystemColors.ControlText,
        _ => SystemColors.GrayText,
    };

    private static Color ReadinessColor(int level) => level switch
    {
        1 => Color.FromArgb(0, 110, 70),
        2 => Color.Firebrick,
        _ => SystemColors.GrayText,
    };

    private static Color ReadinessBackColor(int level) => level switch
    {
        1 => Color.FromArgb(225, 243, 233),
        2 => Color.FromArgb(253, 233, 230),
        _ => Color.FromArgb(235, 237, 240),
    };

    private static Color StatusColor(string shortText) => shortText switch
    {
        "就绪" => Color.FromArgb(0, 110, 70),
        "正在打印" or "打印中" or "处理中" or "预热" => Color.FromArgb(0, 80, 170),
        "离线" or "暂停" => Color.FromArgb(180, 95, 0),
        "未知" or "虚拟" or "—" or "在线" => SystemColors.GrayText,
        _ => Color.Firebrick,
    };

    private string? _lastPrinterHint;

    private void ShowPrinterHint()
    {
        var p = Selected;
        if (p is null) return;

        // 选择变化和后台刷新完成都会走到这里；同一条提示只记一次，避免日志里出现两条一模一样的离线提示。
        var hint = p.IsOffline
            ? $"[提示] 「{p.Name}」当前离线，作业会堆在队列里。"
            : p.NeedsInteraction
                ? $"[提示] 「{p.Name}」需要另存为对话框，不适合批量打印。"
                : null;
        if (hint == _lastPrinterHint) return;
        _lastPrinterHint = hint;
        if (hint is not null) Log(hint);
    }

    private PrinterEntry? Selected => _cboPrinter.SelectedItem as PrinterEntry;

    /// <summary>后台线程安全地回到 UI 线程。</summary>
    private void PostToUi(Action action)
    {
        try
        {
            if (IsDisposed || !IsHandleCreated) return;
            BeginInvoke(action);
        }
        catch (InvalidOperationException) { /* 窗口已关闭 */ }
    }

    // ------------------------------------------------------------------ 文件列表

    private const string RowDragFormat = "DocxPrint.RowIndex";

    private void OnDragEnter(object? sender, DragEventArgs e)
    {
        // 列表内部拖动行：只接受在列表上移动
        if (e.Data?.GetDataPresent(RowDragFormat) == true)
        {
            e.Effect = (_running || !ReferenceEquals(sender, _list)) ? DragDropEffects.None : DragDropEffects.Move;
            return;
        }

        var ok = e.Data?.GetDataPresent(DataFormats.FileDrop) == true && !_running;
        e.Effect = ok ? DragDropEffects.Copy : DragDropEffects.None;
        if (!ok) return;

        var highlight = Color.FromArgb(226, 240, 255);
        _list.BackColor = highlight;
        if (_lblEmpty.Visible) SetEmptyStateBackColor(highlight);
    }

    private void ResetDropHighlight()
    {
        _list.BackColor = Color.White;
        SetEmptyStateBackColor(UiTheme.Surface);
    }

    private void SetEmptyStateBackColor(Color color)
    {
        foreach (var control in _emptyStateSurfaces) control.BackColor = color;
    }

    private void OnDragDrop(object? sender, DragEventArgs e)
    {
        ResetDropHighlight();

        if (e.Data?.GetDataPresent(RowDragFormat) == true)
        {
            if (!_running && ReferenceEquals(sender, _list)) ReorderFromDrop(e);
            return;
        }

        if (e.Data?.GetData(DataFormats.FileDrop) is not string[] paths) return;
        QueueDropPaths(paths);
    }

    private void OnItemDrag(object? sender, ItemDragEventArgs e)
    {
        if (_running || _batchRunning) return;
        if (e.Item is not ListViewItem item) return;
        _list.DoDragDrop(new DataObject(RowDragFormat, item.Index), DragDropEffects.Move);
    }

    /// <summary>把选中的行移动到鼠标落点处（落点所在行的上半 → 插在它前面，下半 → 插在它后面）。</summary>
    private void ReorderFromDrop(DragEventArgs e)
    {
        var point = _list.PointToClient(new Point(e.X, e.Y));
        var hit = _list.HitTest(point);
        var anchor = hit.Item;
        var after = false;
        if (anchor is not null)
        {
            var bounds = anchor.Bounds;
            after = point.Y > bounds.Top + bounds.Height / 2;
        }

        var selected = _list.SelectedItems.Cast<ListViewItem>().ToList();
        if (selected.Count == 0) return;
        if (anchor is not null && selected.Contains(anchor)) return;   // 拖到自己身上，不处理

        _list.BeginUpdate();
        try
        {
            foreach (var item in selected) _list.Items.Remove(item);

            int position;
            if (anchor is not null && anchor.ListView == _list)
                position = anchor.Index + (after ? 1 : 0);
            else
                position = _list.Items.Count;

            position = Math.Clamp(position, 0, _list.Items.Count);
            _list.SelectedItems.Clear();
            foreach (var item in selected)
            {
                _list.Items.Insert(position++, item);
                item.Selected = true;
            }
        }
        finally
        {
            _list.EndUpdate();
        }

        _list.Focus();
        _sortColumn = -1;
        _list.Columns[0].Text = "文件名";
        RefreshCoverFileUi();
        Log("已调整顺序。");
    }

    private int _sortColumn = -1;
    private bool _sortAscending = true;

    /// <summary>点击列标题排序：再点一次切换升序/降序（目前只对「文件名」列生效）。</summary>
    private void OnColumnClick(object? sender, ColumnClickEventArgs e)
    {
        if (_running || _batchRunning) { Log("打印中，不能排序。"); return; }
        if (e.Column != 0) return;

        if (_sortColumn == 0) _sortAscending = !_sortAscending;
        else { _sortColumn = 0; _sortAscending = true; }

        SortByFileName(_sortAscending);
    }

    /// <summary>按文件名自然排序（与资源管理器一致的 2 在 10 前、中文按本地规则）。</summary>
    private void SortByFileName(bool ascending)
    {
        if (_list.Items.Count < 2) return;

        var items = _list.Items.Cast<ListViewItem>().ToList();
        items.Sort((a, b) => StrCmpLogicalW(Path.GetFileName((string)a.Tag!), Path.GetFileName((string)b.Tag!)));
        if (!ascending) items.Reverse();

        _list.BeginUpdate();
        try
        {
            _list.Items.Clear();
            foreach (var item in items) _list.Items.Add(item);
        }
        finally
        {
            _list.EndUpdate();
        }

        _list.SelectedItems.Clear();
        _list.Columns[0].Text = ascending ? "文件名 ▲" : "文件名 ▼";
        RefreshCoverFileUi();
    }
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    private static extern int StrCmpLogicalW(string x, string y);

    // 原生文件拖放兜底：即使拖到某些内嵌子窗口（下拉框/数字框等）上，也由顶层窗口接收
    private const int WM_DROPFILES = 0x0233;
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern void DragAcceptFiles(IntPtr hWnd, bool fAccept);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern uint DragQueryFile(IntPtr hDrop, uint iFile, System.Text.StringBuilder? lpszFile, uint cch);
    [DllImport("shell32.dll")]
    private static extern void DragFinish(IntPtr hDrop);

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        try { DragAcceptFiles(Handle, true); } catch { }
    }

    protected override void WndProc(ref Message m)
    {
        if (m.Msg == WM_DROPFILES)
        {
            try
            {
                var hDrop = m.WParam;
                var count = DragQueryFile(hDrop, 0xFFFFFFFF, null, 0);
                var paths = new List<string>();
                for (uint i = 0; i < count; i++)
                {
                    var len = DragQueryFile(hDrop, i, null, 0);
                    var sb = new System.Text.StringBuilder((int)len + 1);
                    if (DragQueryFile(hDrop, i, sb, (uint)sb.Capacity) > 0) paths.Add(sb.ToString());
                }
                DragFinish(hDrop);
                ResetDropHighlight();
                if (paths.Count > 0)
                {
                    QueueDropPaths(paths);
                }
            }
            catch { }
            m.Result = IntPtr.Zero;
            return;
        }
        base.WndProc(ref m);
    }

    /// <summary>
    /// 拖放完成后再处理路径：不能在 OLE DragDrop / WM_DROPFILES 回调里同步弹模态窗口，
    /// 否则 Explorer 的拖放循环和鼠标捕获会一直等到窗口关闭（表现为鼠标被勾住/卡住）。
    /// </summary>
    private void QueueDropPaths(IReadOnlyList<string> paths)
    {
        if (paths.Count == 0) return;
        try
        {
            BeginInvoke(new Action(() =>
            {
                if (IsDisposed) return;
                if (_running || _batchRunning)
                {
                    Log("打印中，先停止再添加文件。");
                    return;
                }
                AddPaths(paths, fromDrop: true);
            }));
        }
        catch (InvalidOperationException) { }
    }

    private void AddFilesDialog()
    {
        if (_running || _batchRunning) { Log("打印中，先停止再添加文件。"); return; }
        using var dlg = new OpenFileDialog
        {
            Multiselect = true,
            Filter = "支持的文档 (*.docx;*.doc;*.xlsx;*.xls;*.pdf)|*.docx;*.doc;*.xlsx;*.xls;*.pdf|Word 文档 (*.docx;*.doc)|*.docx;*.doc|Excel 表格 (*.xlsx;*.xls)|*.xlsx;*.xls|PDF 文档 (*.pdf)|*.pdf|所有文件 (*.*)|*.*",
            Title = "选择要打印的文档",
        };
        if (dlg.ShowDialog(this) == DialogResult.OK) AddPaths(dlg.FileNames);
    }

    private void AddPaths(IEnumerable<string> paths, bool fromDrop = false)
    {
        if (_running || _batchRunning) return;
        var incoming = paths.ToList();
        if (fromDrop && SelectedModeIndex == 3)
        {
            var folders = incoming.Where(Directory.Exists).ToList();
            if (folders.Count > 0)
            {
                var files = incoming.Where(File.Exists).ToList();
                OpenSetBatchWorkbench(preferFolder: false, initialFolders: folders, initialFiles: files);
                return;
            }
        }
        var added = 0;
        var skipped = 0;

        _list.BeginUpdate();
        try
        {
            foreach (var p in incoming)
            {
                List<string> files;
                try
                {
                    if (Directory.Exists(p))
                        files = Directory.EnumerateFiles(p, "*.*", SearchOption.TopDirectoryOnly).ToList();
                    else if (File.Exists(p)) files = new List<string> { p };
                    else { skipped++; continue; }
                }
                catch (Exception ex)
                {
                    Log($"[跳过] {p}：{ex.Message}");
                    skipped++;
                    continue;
                }

                foreach (var f in files)
                {
                    try
                    {
                        if (Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal)) continue;   // 临时文件
                        if (!PrintFileKinds.TryGetKind(f, out _)) { skipped++; continue; }

                        var full = Path.GetFullPath(f);
                        if (_map.ContainsKey(full)) continue;

                        var item = new ListViewItem(Path.GetFileName(full)) { Tag = full, ToolTipText = full };
                        item.SubItems.Add("—");
                        item.SubItems.Add("待打印");
                        item.SubItems.Add("—");
                        _list.Items.Add(item);
                        _map[full] = item;
                        added++;
                    }
                    catch (Exception ex)
                    {
                        Log($"[跳过] {f}：{ex.Message}");
                        skipped++;
                    }
                }
            }
        }
        finally
        {
            _list.EndUpdate();
        }

        UpdateCounters();
        if (_sortColumn == 0) SortByFileName(_sortAscending);
        if (added > 0)
        {
            Log($"添加 {added} 个文件" + (skipped > 0 ? $"（跳过 {skipped} 个非支持格式）" : string.Empty));
            ShowToast($"已添加 {added} 个文件" + (skipped > 0 ? $"，跳过 {skipped} 个不支持的文件" : string.Empty));
        }
        else if (skipped > 0)
        {
            Log("[提示] 没找到支持的文件（docx/doc/xlsx/xls/pdf）。");
            ShowToast("没有找到支持的文件（docx / doc / xlsx / xls / pdf）");
        }
    }

    private void RemoveSelected()
    {
        if (_running || _batchRunning) { Log("打印中，先停止再改列表。"); return; }
        if (_list.SelectedItems.Count == 0) return;

        foreach (ListViewItem item in _list.SelectedItems.Cast<ListViewItem>().ToList())
        {
            var path = (string)item.Tag!;
            _map.Remove(path);
            _setRanges.Remove(path);
            _list.Items.Remove(item);
        }
        UpdateCounters();
    }

    private void ClearList()
    {
        if (_running || _batchRunning) { Log("打印中，先停止再清空列表。"); return; }
        if (_list.Items.Count == 0) return;

        var count = _list.Items.Count;
        _list.Items.Clear();
        _map.Clear();
        _setRanges.Clear();
        UpdateCounters();
        Log($"已清空列表（{count} 个文件）。");
        ShowToast($"已清空列表（{count} 个文件）");
    }

    /// <summary>
    /// 整份列表都成功打印完成（无失败、无取消、无队列超时告警）后自动清空列表；
    /// 期间有增删/只打印选中项的一部分时不动列表。逐文件完成日志已在此前由 OnJobUpdate 写入。
    /// </summary>
    private void AutoClearAfterFullSuccess(string[] printedPaths)
    {
        if (_running || _runHadWarnings || _runDone != _runTotal || _runTotal != printedPaths.Length) return;
        if (_list.Items.Count != printedPaths.Length) return;

        var current = _list.Items.Cast<ListViewItem>()
            .Select(i => (string)i.Tag!)
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToArray();
        var printed = printedPaths.OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToArray();
        if (!current.SequenceEqual(printed, StringComparer.OrdinalIgnoreCase)) return;

        var count = _list.Items.Count;
        _list.Items.Clear();
        _map.Clear();
        _setRanges.Clear();
        UpdateCounters();
        Log($"全部打印完成，已自动清空列表（{count} 个文件）；各文件完成记录见上方日志。");
        ShowToast($"全部完成，已自动清空列表（{count} 个文件）", success: true);
    }

    private void OpenLogDirectory()
    {
        try
        {
            var dir = Path.Combine(AppSettings.DataDir, "logs");
            Directory.CreateDirectory(dir);
            Process.Start(new ProcessStartInfo("explorer.exe", dir) { UseShellExecute = true });
        }
        catch (Exception ex) { Log("[错误] 打开日志目录失败：" + ex.Message); }
    }

    private void OpenUrl(string url)
    {
        try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
        catch (Exception ex) { Log("[错误] 打开链接失败：" + ex.Message); }
    }

    /// <summary>
    /// 检查更新。自动检查（manual=false）静默执行；手动检查（manual=true）显示状态并直接打开更新弹窗。
    /// 不再做 24 小时节流：启动后检查一次，运行期间每 30 分钟复查；失败不阻塞、不打断打印。
    /// </summary>
    private async Task CheckForUpdatesAsync(bool manual = false)
    {
        if (_updateChecking) return;
        if (!manual && _updateDialogOpen) return;
        if (!manual && !_cfg.AutoCheckUpdate) return;
        if (!manual && _pendingZip is not null && _pendingUpdate is not null) return;   // 已下载就绪，不重复下载

        _updateChecking = true;
        try
        {
            if (IsRunningFromTemp())
            {
                PostToUi(() => SetUpdateStatus("临时目录运行，更新已禁用", SystemColors.GrayText));
                if (manual)
                    PostToUi(() => Log("检测到程序运行在临时目录（多是从压缩包里直接双击），已禁用自动更新。解压到固定目录后再运行即可。"));
                return;
            }

            if (manual) PostToUi(() => SetUpdateStatus("正在检查更新…", SystemColors.GrayText));
            else await Task.Delay(TimeSpan.FromSeconds(3));

            _updateCheckFailed = false;
            // 更新状态、_cfg 和窗口控件都只在 UI 线程读写；这里的 await 必须回到 UI 上下文，不要改回 ConfigureAwait(false)。
            var result = await UpdateService.CheckAsync(CancellationToken.None);

            if (!result.Ok)
            {
                if (manual)
                {
                    PostToUi(() =>
                    {
                        _updateCheckFailed = true;
                        _lblUpdateStatus.Tag = null;
                        SetUpdateStatus("检查更新失败，点此重试", SystemColors.GrayText, clickable: true);
                    });
                }
                return;
            }

            var info = result.Info;
            if (info is null)
            {
                PostToUi(() =>
                {
                    if (_pendingUpdate is null && _pendingZip is null)
                    {
                        _lblUpdateStatus.Tag = null;
                        SetUpdateStatus($"已是最新版本 {AppInfo.VersionText}", SystemColors.GrayText, clickable: true);
                    }
                });
                return;
            }

            var skipped = !string.IsNullOrEmpty(_cfg.SkippedVersion) &&
                          info.Version.ToString() == _cfg.SkippedVersion;
            if (!manual && skipped)
            {
                _pendingUpdate = info;
                PostToUi(() =>
                {
                    _lblUpdateStatus.Tag = info;
                    SetUpdateStatus($"已跳过 {info.Tag}", SystemColors.GrayText, clickable: true);
                });
                return;
            }
            if (manual && skipped)
            {
                // 手动检查重新看到已跳过版本：清除跳过记录，避免“稍后”后自动检查又把它当跳过
                _cfg.SkippedVersion = string.Empty;
                PersistConfig();
            }

            var isNew = _pendingUpdate is null || _pendingUpdate.Tag != info.Tag;
            if (_pendingZip is not null && _pendingUpdate is not null && _pendingUpdate.Tag != info.Tag)
            {
                // 手动查到了更新版本，旧版待安装包作废
                var oldDir = Path.GetDirectoryName(_pendingZip);
                if (!string.IsNullOrEmpty(oldDir)) TryDeleteDir(oldDir);
                _pendingZip = null;
                _pendingZipFromGitee = false;
            }

            _pendingUpdate = info;
            PostToUi(() =>
            {
                _lblUpdateStatus.Tag = info;
                if (isNew || manual) Log($"发现新版本 {info.Tag}：{info.PageUrl}");
            });

            if (manual)
            {
                // 手动检查：立即展示更新说明与确认弹窗；下载/安装由弹窗负责
                PostToUi(OpenUpdateDialog);
                return;
            }

            if (!_cfg.AutoInstallUpdate || info.AssetUrl is null)
            {
                PostToUi(() => SetUpdateStatus($"发现新版本 {info.Tag}", UpdateAccent, clickable: true));
                return;
            }

            await DownloadUpdateAsync(info);
        }
        catch
        {
            if (manual)
            {
                PostToUi(() =>
                {
                    _updateCheckFailed = true;
                    _lblUpdateStatus.Tag = null;
                    SetUpdateStatus("检查更新失败，点此重试", SystemColors.GrayText, clickable: true);
                });
            }
        }
        finally
        {
            _updateChecking = false;
        }
    }

    /// <summary>后台自动下载并校验更新包；完成后底部提示“已就绪”，安装仍由用户在弹窗中确认。</summary>
    private async Task DownloadUpdateAsync(UpdateInfo info)
    {
        string? tempRoot = null;
        _updateDownloading = true;
        try
        {
            PostToUi(() => SetUpdateStatus($"正在下载 {info.Tag}… 0%", SystemColors.GrayText));

            tempRoot = UpdateInstaller.CreateTempRoot();
            Directory.CreateDirectory(tempRoot);
            var file = Path.Combine(tempRoot, "update.bin");

            // 兼容历史大包：>=20MB 给 15 分钟；现在框架依赖包约 300KB，3 分钟足够。
            var downloadTimeout = info.AssetSize >= 20L * 1024 * 1024
                ? TimeSpan.FromMinutes(15)
                : TimeSpan.FromMinutes(3);
            using var cts = new CancellationTokenSource(downloadTimeout);

            var progress = new Progress<long>(percent =>
            {
                PostToUi(() =>
                {
                    if (_pendingZip is null && _pendingUpdate is not null && _pendingUpdate.Tag == info.Tag)
                        SetUpdateStatus($"正在下载 {info.Tag}… {Math.Clamp((int)percent, 0, 100)}%", SystemColors.GrayText);
                });
            });

            var download = await UpdateService.DownloadUpdateAsync(info, file, progress, cts.Token);
            if (!IsCurrentUpdate(info))
            {
                // 下载期间用户已点“跳过此版本”
                TryDeleteDir(tempRoot);
                return;
            }
            if (!download.Ok)
            {
                TryDeleteDir(tempRoot);
                SetDownloadFailed(info, $"{info.Tag} 下载失败，点此重试", SystemColors.GrayText);
                return;
            }
            if (!download.UsedGitee)
                PostToUi(() => Log($"{info.Tag}：Gitee 镜像下载失败，已改用 GitHub 下载"));

            PostToUi(() => SetUpdateStatus($"正在校验 {info.Tag}…", SystemColors.GrayText));
            var sumsUrl = UpdateService.ChecksumUrlForSource(info, download.UsedGitee);
            var verification = await UpdateService.VerifyAsync(file, info.AssetName, sumsUrl, cts.Token);
            if (!IsCurrentUpdate(info))
            {
                TryDeleteDir(tempRoot);
                return;
            }
            if (!verification.Ok)
            {
                TryDeleteDir(tempRoot);
                SetDownloadFailed(info, $"{info.Tag} 校验未通过（{verification.Message}），点此重试", Color.Firebrick);
                return;
            }

            _pendingZip = file;
            _pendingZipFromGitee = download.UsedGitee;
            PostToUi(() =>
            {
                if (!IsCurrentUpdate(info))
                {
                    _pendingZip = null;
                    _pendingZipFromGitee = false;
                    TryDeleteDir(Path.GetDirectoryName(file)!);
                    return;
                }
                _lblUpdateStatus.Tag = info;
                SetUpdateStatus($"新版本 {info.Tag} 已就绪，点此查看", UpdateAccent, clickable: true);
            });
        }
        catch
        {
            if (tempRoot is not null) TryDeleteDir(tempRoot);
            SetDownloadFailed(info, $"{info.Tag} 下载失败，点此重试", SystemColors.GrayText);
        }
        finally
        {
            _updateDownloading = false;
        }
    }

    private bool IsCurrentUpdate(UpdateInfo info) =>
        _pendingUpdate is not null && _pendingUpdate.Tag == info.Tag;

    private void SetDownloadFailed(UpdateInfo info, string text, Color color)
    {
        PostToUi(() =>
        {
            if (!IsCurrentUpdate(info)) return;   // 已被跳过或替换
            _pendingZip = null;
            _pendingZipFromGitee = false;
            _lblUpdateStatus.Tag = info;
            SetUpdateStatus(text, color, clickable: true);
        });
    }

    private static void TryDeleteDir(string dir)
    {
        try { if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true); } catch { }
    }

    /// <summary>从压缩包直接运行时（%TEMP%\Rar$...），目录每次都变，绝不能在这里做自更新。</summary>
    private static bool IsRunningFromTemp()
    {
        try
        {
            var baseDir = Path.GetFullPath(AppContext.BaseDirectory).TrimEnd('\\');
            var temp = Path.GetFullPath(Path.GetTempPath()).TrimEnd('\\');
            return baseDir.Equals(temp, StringComparison.OrdinalIgnoreCase)
                   || baseDir.StartsWith(temp + "\\", StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    private void SetUpdateStatus(string text, Color color, bool clickable = false)
    {
        _lblUpdateStatus.Text = text;
        _lblUpdateStatus.ForeColor = color;
        _lblUpdateStatus.Cursor = clickable ? Cursors.Hand : Cursors.Default;
        _lblUpdateStatus.Visible = true;
        _updateTip?.SetToolTip(_lblUpdateStatus, text);   // 固定宽度下被省略号截断时仍可悬停看全文
    }

    private void ClearPendingUpdate(bool deleteTemp = false)
    {
        if (deleteTemp && _pendingZip is not null)
        {
            var dir = Path.GetDirectoryName(_pendingZip);
            if (!string.IsNullOrEmpty(dir)) TryDeleteDir(dir);
        }
        _pendingUpdate = null;
        _pendingZip = null;
        _pendingZipFromGitee = false;
        _updateCheckFailed = false;
        _lblUpdateStatus.Tag = null;
        _lblUpdateStatus.Cursor = Cursors.Default;
    }

    /// <summary>
    /// 更新弹窗入口：无论包是否已自动下载，都经过 UpdateForm 展示说明并由用户确认安装。
    /// 打印中也可以打开查看说明，只是安装按钮禁用。
    /// </summary>
    private void OpenUpdateDialog()
    {
        if (_updateDownloading) { Log("正在下载更新，请稍候…"); return; }
        if (_updateChecking && _pendingUpdate is null) { Log("正在检查更新，请稍候…"); return; }

        if (_updateCheckFailed && _lblUpdateStatus.Tag is null)
        {
            _ = CheckForUpdatesAsync(manual: true);
            return;
        }

        var info = _pendingUpdate ?? _lblUpdateStatus.Tag as UpdateInfo;
        if (info is null)
        {
            _ = CheckForUpdatesAsync(manual: true);
            return;
        }

        _pendingUpdate = info;
        _updateDialogOpen = true;
        UpdateForm? dlg = null;
        try
        {
            using (dlg = new UpdateForm(info, _pendingZip, _running || _batchRunning, _pendingZipFromGitee,
                       () => _running || _batchRunning))
            {
                dlg.ShowDialog(this);

                if (dlg.Skipped)
                {
                    _cfg.SkippedVersion = info.Version.ToString();
                    PersistConfig();
                    ClearPendingUpdate(deleteTemp: true);
                    SetUpdateStatus($"已跳过 {info.Tag}", SystemColors.GrayText, clickable: true);
                    Log($"已跳过版本 {info.Tag}。");
                    return;
                }

                if (dlg.Applied) return;
            }

            // 稍后/关闭/失败：以磁盘上是否还有已下载的包为准同步状态
            _pendingUpdate = info;
            _lblUpdateStatus.Tag = info;
            if (_pendingZip is not null && File.Exists(_pendingZip))
            {
                SetUpdateStatus($"新版本 {info.Tag} 已就绪，点此查看", UpdateAccent, clickable: true);
            }
            else
            {
                if (_pendingZip is not null)
                {
                    var dir = Path.GetDirectoryName(_pendingZip);
                    if (!string.IsNullOrEmpty(dir)) TryDeleteDir(dir);
                }
                _pendingZip = null;
                _pendingZipFromGitee = false;
                SetUpdateStatus($"发现新版本 {info.Tag}，点此查看", UpdateAccent, clickable: true);
            }
        }
        finally
        {
            _updateDialogOpen = false;
        }
    }

    /// <summary>
    /// 说明窗口：模式演示、按当前真实列表/设置的只读核对、常见问题。
    /// 空列表和成套模式也允许打开；"本次核对"的文件读取在窗口页签内后台执行，不阻塞主界面。
    /// </summary>
    private void OpenInstructions()
    {
        if (_running || _batchRunning || _openingInstructions) return;
        var paths = _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList();
        PrintPreviewInput? input = null;
        if (SelectedModeIndex != 3 && paths.Count > 0)
        {
            var template = SelectedModeIndex == 1 ? SelectedCoverTemplate : null;
            var tuning = ResolvePrinterTuning(Selected?.Name ?? _cfg.Printer);
            input = new PrintPreviewInput(
                SelectedModeIndex,
                CoverSourceIndex,
                (int)_numCoverCopies.Value,
                (int)_numContentCopies.Value,
                template?.Name,
                template?.Pattern,
                (int)_numPageCoverPages.Value,
                (int)_numPageCoverCopies.Value,
                (int)_numPageContentCopies.Value,
                (int)_numCopies.Value,
                (_txtPages.Text ?? string.Empty).Trim(),
                (int)_numInterval.Value,
                tuning.CoverPairWaitDrainEachStep,
                Math.Clamp(tuning.CoverPairStepIntervalMs, 0, 60000),
                _dualSwap,
                null);
        }
        _openingInstructions = true;
        try
        {
            using var dlg = new InstructionForm(SelectedModeIndex, paths, input);
            dlg.ShowDialog(this);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "打开说明失败：\r\n" + ex.Message, "说明", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            _openingInstructions = false;
        }
    }

    private void OpenSettings()
    {
        if (_running || _batchRunning) return;
        var detailsAvailable = Selected is not null && _lastSnapshot is not null &&
            string.Equals(_lastSnapshotPrinterName, Selected.Name, StringComparison.Ordinal);
        using var dlg = new SettingsForm(_cfg, Selected?.Name, OpenLogDirectory,
            owner => ShowDeviceDetails(owner), detailsAvailable);
        var result = dlg.ShowDialog(this);
        if (dlg.SettingsImported)
        {
            // The imported settings are already on disk. Until restart, never let the old in-memory _cfg overwrite them.
            _settingsImportedPendingRestart = true;
            Log("设置文件已导入：重启前不再写回设置文件；请关闭并重新启动程序后生效。");
            return;
        }
        if (result != DialogResult.OK) return;

        dlg.ApplyTuningTo(_cfg);
        _cfg.StatusRefreshSec = dlg.StatusRefreshSec;
        _cfg.UpdateCheckIntervalMin = dlg.UpdateCheckIntervalMin;
        _cfg.CoverSequenceTemplates = dlg.CoverSequenceTemplates;
        dlg.ExternalToolsSettings.ApplyTo(_cfg);
        NormalizeCoverSequenceState();
        _cfg.LogRetentionDays = dlg.LogRetentionDays;
        _cfg.AutoCheckUpdate = dlg.AutoCheckUpdate;
        _cfg.AutoInstallUpdate = dlg.AutoInstallUpdate;
        PersistConfig();
        ApplyTimerIntervals();
        CleanupOldLogs();
        RefreshCoverFileUi();
        if (dlg.PrinterProfileName.Length > 0)
            Log($"打印机专属配置：{dlg.PrinterProfileName} {(dlg.PrinterProfileEnabled ? "已启用/更新（开始打印时覆盖全局调度参数）" : "未启用，使用全局调度参数")}。");

        var autoDownload = _cfg.AutoCheckUpdate && _cfg.AutoInstallUpdate;
        Log($"设置已保存：队列超时 {_cfg.TimeoutSec}s，卡死判定 {_cfg.HangSeconds}s，" +
            $"顺序模板每步间隔 {_cfg.CoverPairStepIntervalMs}ms（每步等队列 {(_cfg.CoverPairWaitDrainEachStep ? "开" : "关")}），" +
            $"顺序模板 {_cfg.CoverSequenceTemplates.Count} 条（当前：{CoverSequenceDisplayName(SelectedCoverTemplate)}），" +
            $"日志保留 {(_cfg.LogRetentionDays == 0 ? "永久" : _cfg.LogRetentionDays + " 天")}，" +
            $"检查更新 {(_cfg.AutoCheckUpdate ? "开" : "关")}，自动下载 {(autoDownload ? "开" : "关")}。");
        var externalSettings = ExternalToolSettings.From(_cfg);
        var wordProbe = ExternalTools.ProbeWord(externalSettings);
        var sheetProbe = ExternalTools.ProbeSpreadsheet(externalSettings);
        var pdfProbe = ExternalTools.ProbePdf(externalSettings);
        Log($"外部工具：Word {(wordProbe.Available ? wordProbe.Effective : wordProbe.Effective + "（不可用）")}，表格 {(sheetProbe.Available ? sheetProbe.Effective : sheetProbe.Effective + "（不可用）")}，PDF {(pdfProbe.Available ? pdfProbe.Effective : pdfProbe.Effective + "（不可用）")}。");
        Log($"高级调度：队列空窗宽限 {_cfg.QueueGraceMs}ms，队列轮询 {_cfg.QueuePollMs}ms，状态刷新 {_cfg.StatusRefreshSec}s，更新检查 {_cfg.UpdateCheckIntervalMin}min。");
    }

    private void ApplyTimerIntervals()
    {
        if (_updateTimer is not null)
            _updateTimer.Interval = Math.Clamp(_cfg.UpdateCheckIntervalMin, 5, 1440) * 60 * 1000;
        if (_statusTimer is not null)
            _statusTimer.Interval = Math.Clamp(_cfg.StatusRefreshSec, 3, 3600) * 1000;
    }

    /// <summary>开始打印时取该打印机的专属配置档；没有配置档则用全局调度参数。</summary>
    private PrinterProfile ResolvePrinterTuning(string printerName) => _cfg.ResolveTuning(printerName);

    /// <summary>
    /// 清空当前打印机的整个队列（含别人提交的作业），不做二次确认。
    /// 用 PRINTER_CONTROL_PURGE 一次清掉，比逐条 SetJob 干净。
    /// </summary>
    private void PurgeQueue()
    {
        var printer = Selected;
        if (printer is null) { Log("没有选中打印机。"); return; }

        var removed = Spooler.PurgeJobs(printer.Name, out var error);

        if (removed > 0) Log($"已清空「{printer.Name}」队列，取消 {removed} 个作业。");
        if (error is not null) Log($"[错误] 清空「{printer.Name}」队列：{error}");
        if (removed == 0 && error is null) Log($"「{printer.Name}」队列本来就是空的。");
    }

    private void OpenSelectedFile()
    {
        if (_list.SelectedItems.Count == 0) return;
        if (_list.SelectedItems[0].Tag is string path) OpenFile(path);
    }

    /// <summary>用系统默认程序打开文档（通常是 WPS），不打印。</summary>
    private void OpenFile(string path)
    {
        try
        {
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
            Log($"打开文档：{Path.GetFileName(path)}");
        }
        catch (Exception ex)
        {
            Log($"[错误] 打开文档失败：{ex.Message}");
            MessageBox.Show(this, "无法打开该文档：\r\n" + ex.Message, "打开失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void OpenContainingFolder()
    {
        if (_list.SelectedItems.Count == 0) return;
        var path = (string)_list.SelectedItems[0].Tag!;
        try { Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{path}\"") { UseShellExecute = true }); }
        catch (Exception ex) { Log("[错误] 打开文件夹失败：" + ex.Message); }
    }

    // ------------------------------------------------------------------ 状态

    private void SetProgressText(string text, string? tooltip = null)
    {
        _lblProgress.Text = text;
        _progressTip?.SetToolTip(_lblProgress, string.IsNullOrEmpty(tooltip) ? text : tooltip);
    }

    private void UpdateCounters()
    {
        if (!_running)
        {
            _bar.Value = 0;
            _bar.Maximum = Math.Max(1, _list.Items.Count);
        }

        var hasItems = _list.Items.Count > 0;
        SetProgressText($"{_list.Items.Count} 个文件");
        _lblEmpty.Visible = !hasItems;

        // 空列表时开始/清空点不动；添加始终可用（打印中由 SetRunningUi 禁用）
        if (!_running)
        {
            _btnStart.Enabled = SelectedModeIndex == 3 || hasItems;
            _btnClear.Enabled = hasItems;
            _btnAdd.Enabled = true;
        }
        RefreshCoverFileUi();
    }

    private void SetRunningUi(bool running)
    {
        _running = running;
        var locked = running || _batchRunning;
        _btnStart.Enabled = !locked && (SelectedModeIndex == 3 || _list.Items.Count > 0);
        _btnStop.Enabled = running || (_batchRunning && SelectedModeIndex == 3 && !_batchAwaitingDecision);
        _btnAdd.Enabled = !locked;
        _btnClear.Enabled = !locked;
        _btnHelp.Enabled = !locked;
        _btnPurge.Enabled = !locked;
        _cboPrinter.Enabled = !locked;
        _numCopies.Enabled = !locked;
        _numInterval.Enabled = !locked;
        _txtPages.Enabled = !locked;
        _rbModeDaily.Enabled = !locked;
        _rbModeCover.Enabled = !locked;
        _rbModePage.Enabled = !locked;
        _rbModeSet.Enabled = !locked;
        _numCoverCopies.Enabled = !locked;
        _numContentCopies.Enabled = !locked;
        _numPageCoverPages.Enabled = !locked;
        _numPageCoverCopies.Enabled = !locked;
        _numPageContentCopies.Enabled = !locked;
        _cboCoverSource.Enabled = !locked;
        _btnRefresh.Enabled = !locked;
        RefreshCoverFileUi();

        if (running)
        {
            // 打印期间不做 PJL 探测（9100 是打印通道），只显示“本机打印中”；结束后刷新真实状态
            _statusCts?.Cancel();
            _statusSeq++;
            SetDeviceStatus("打印中", Color.FromArgb(0, 80, 170), "本机正在批量打印；打印结束后会自动刷新设备状态。");
            SetStatusPlaceholders("本机正在批量打印；打印结束后再刷新耗材/纸盒/告警。");
        }
    }

    // ------------------------------------------------------------------ 打印

    private sealed record RemainderPrintRequest(IReadOnlyList<ListViewItem> Items, CoverPairPlan? DualPlan,
        CoverPairPlan? SameDocPlan, string Description, CoverFilePair? FilePair = null);

    private sealed record SetPrintItemContext(int SetNumber, int SetCount, int ItemNumber, int ItemCount,
        string Pages, string Scope, int GroupNumber = 0, int GroupCount = 0, string GroupName = "")
    {
        public string LogPrefix => GroupNumber > 0
            ? $"[第{GroupNumber}/{GroupCount}组·第{SetNumber}/{SetCount}套·第{ItemNumber}/{ItemCount}项] "
            : $"[第{SetNumber}/{SetCount}套·第{ItemNumber}/{ItemCount}项] ";
        public string CompletionNote => GroupNumber > 0
            ? $"第 {GroupNumber}/{GroupCount} 组（{GroupName}） · 第 {SetNumber}/{SetCount} 套 · 第 {ItemNumber}/{ItemCount} 项 · {Scope}"
            : $"第 {SetNumber}/{SetCount} 套 · 第 {ItemNumber}/{ItemCount} 项 · {Scope}";
    }

    /// <summary>只对顺序模板路径：根据引擎报告的已送出份数，计算从首个未完成步骤开始的剩余计划。</summary>
    private static RemainderPrintRequest? BuildRemainderRequest(PrintSummary summary, IReadOnlyList<ListViewItem> runItems,
        CoverPairJob? pair, CoverPairPlan? sameDocPlan)
    {
        if (summary.PartialCoverSent is not int coverSent || summary.PartialContentSent is not int contentSent)
            return null;
        if (pair is not null)
        {
            var remainder = CoverSequenceParser.RemoveSentPrefix(pair.Plan, coverSent, contentSent, out _);
            if (remainder is null || remainder.Steps.Count == 0) return null;
            var picked = runItems.Where(i => i.Index == pair.CoverIndex || i.Index == pair.ContentIndex)
                .OrderBy(i => i.Index).ToList();
            if (picked.Count != 2) return null;
            var description = $"还差 封皮 {remainder.CoverCopies} 份、内容 {remainder.ContentCopies} 份：{CoverSequenceParser.DescribeSteps(remainder.Steps)}";
            return new RemainderPrintRequest(picked, remainder, null, description,
                new CoverFilePair(pair.CoverPath, pair.ContentPath, "补打剩余"));
        }
        if (sameDocPlan is not null && summary.PartialTaskIndex is int index)
        {
            var remainder = CoverSequenceParser.RemoveSentPrefix(sameDocPlan, coverSent, contentSent, out _);
            if (remainder is null || remainder.Steps.Count == 0) return null;
            var picked = runItems.Where(i => i.Index == index).ToList();
            if (picked.Count != 1) return null;
            var description = $"还差 封皮 {remainder.CoverCopies} 份、内容 {remainder.ContentCopies} 份：{CoverSequenceParser.DescribeSteps(remainder.Steps)}";
            return new RemainderPrintRequest(picked, null, remainder, description);
        }
        return null;
    }

    private bool ConfirmPrinterForRun(PrinterEntry printer, int effectiveTimeoutSec)
    {
        if (printer.IsOffline &&
            MessageBox.Show(this, $"打印机「{printer.Name}」当前显示为离线，作业会堆在队列里。\r\n仍然继续？",
                "打印机离线", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return false;
        if (printer.NeedsInteraction &&
            MessageBox.Show(this, $"「{printer.Name}」会弹另存为对话框，批量打印会一直等（每份最多 {effectiveTimeoutSec}s）。\r\n" +
                            "建议改用真实打印机或 priPrinter 这类虚拟打印机。\r\n仍然继续？",
                "需要交互的打印机", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return false;
        return true;
    }

    private Task WaitForUiIdleAsync()
    {
        var tcs = new TaskCompletionSource<object?>(TaskCreationOptions.RunContinuationsAsynchronously);
        if (!IsHandleCreated || IsDisposed)
        {
            tcs.TrySetResult(null);
            return tcs.Task;
        }
        try { BeginInvoke(new Action(() => tcs.TrySetResult(null))); }
        catch (InvalidOperationException) { tcs.TrySetResult(null); }
        return tcs.Task;
    }

    private void OpenSetBatchWorkbench(bool preferFolder,
        IReadOnlyList<string>? initialFolders = null, IReadOnlyList<string>? initialFiles = null)
    {
        if (_running || _batchRunning) return;
        if (SelectedModeIndex != 3)
        {
            Log("请先切换到「成套打印」，再打开成套清单。");
            return;
        }
        var dropped = (initialFolders?.Count ?? 0) + (initialFiles?.Count ?? 0) > 0;
        var paths = dropped
            ? new List<string>()
            : _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList();
        var ranges = paths.Select(GetSetRange).ToList();
        string? initialFolder = null;
        if (paths.Count > 0)
        {
            var dir = Path.GetDirectoryName(paths[0]);
            if (!string.IsNullOrEmpty(dir))
            {
                var parent = Path.GetDirectoryName(dir);
                if (!string.IsNullOrEmpty(parent)) initialFolder = parent;
            }
        }
        using var dlg = new SetBatchForm(paths, ranges, (int)_numCopies.Value, initialFolder, preferFolder,
            store: null, initialFolders: initialFolders, initialFiles: initialFiles);
        if (dlg.ShowDialog(this) != DialogResult.OK || dlg.Plan is null) return;
        var plan = dlg.Plan;
        var board = new SetBatchProgressForm(plan);
        WireBatchBoard(board);
        board.Show(this);
        _ = StartSetBatchAsync(plan, board);
    }

    private void WireBatchBoard(SetBatchProgressForm board)
    {
        board.StopRequested += (_, _) =>
        {
            if (_batchRunning && !_batchAwaitingDecision) _btnStop.PerformClick();
        };
        board.ContinueRequested += async (_, _) =>
        {
            if (!_batchRunning || !_batchAwaitingDecision || _running) return;
            if (_setBatchPendingPlan is not { Groups.Count: > 0 } pending) return;
            try
            {
                await ContinueSetBatchAsync(pending, board);
            }
            catch (Exception ex)
            {
                Log("[错误] 继续未开始的组失败：" + ex.Message);
                if (_batchRunning) FinalizeSetBatchStopped();
                if (!board.IsDisposed)
                    board.ShowDecision(_setBatchSucceeded, _setBatchFailed, 0);
            }
        };
        board.FinishRequested += (_, _) =>
        {
            if (_batchRunning && _batchAwaitingDecision) FinalizeSetBatchStopped();
        };
    }

    /// <summary>
    /// 成套打印：按确认后的组顺序逐组执行（单套当前清单也是 1 组）。
    /// 每组内部复用 RunSetPlanCoreAsync 的逐套逐项串行语义；任一组失败/告警/停止后不自动开始后续组。
    /// </summary>
    private async Task StartSetBatchAsync(SetBatchPlan plan, SetBatchProgressForm board)
    {
        if (_running || _batchRunning)
        {
            board.Close();
            return;
        }
        if (SelectedModeIndex != 3)
        {
            MessageBox.Show(this, "成套打印需要在「成套打印」模式下使用。", "成套打印", MessageBoxButtons.OK, MessageBoxIcon.Information);
            board.Close();
            return;
        }
        var printer = Selected;
        if (printer is null)
        {
            MessageBox.Show(this, "没有选中打印机。", "提示");
            board.Close();
            return;
        }
        var tuning = ResolvePrinterTuning(printer.Name);
        var effectiveTimeoutSec = Math.Clamp(tuning.TimeoutSec, 10, 3600);
        if (!ConfirmPrinterForRun(printer, effectiveTimeoutSec))
        {
            board.Close();
            return;
        }
        _batchRunning = true;
        _batchAwaitingDecision = false;
        _setBatchBoard = board;
        _setBatchOriginalPlan = plan;
        _setBatchPendingPlan = null;
        _setBatchSucceeded = 0;
        _setBatchFailed = 0;
        _setBatchNotStarted = 0;
        _setBatchOriginalCopies = (int)_numCopies.Value;
        _lastRunAllOk = false;
        SetRunningUi(false);
        board.PrepareRun();
        Log($"开始成套打印：{plan.TotalGroups} 组，逐组按确认的套数/项序打印 → {printer.Name}");
        await RunSetBatchRoundAsync(plan, board);
    }

    private static int FindOriginalGroupIndex(SetBatchPlan original, SetBatchGroup group)
    {
        for (var i = 0; i < original.Groups.Count; i++)
            if (ReferenceEquals(original.Groups[i], group)) return i;
        for (var i = 0; i < original.Groups.Count; i++)
            if (ReferenceEquals(original.Groups[i].Plan, group.Plan) &&
                string.Equals(original.Groups[i].Name, group.Name, StringComparison.Ordinal)) return i;
        return -1;
    }

    private async Task RunSetBatchRoundAsync(SetBatchPlan roundPlan, SetBatchProgressForm board)
    {
        var original = _setBatchOriginalPlan ?? roundPlan;
        var state = new SetBatchRunState(roundPlan);
        try
        {
            while (state.TryBeginNextGroup(out var index, out var group))
            {
                var originalIndex = FindOriginalGroupIndex(original, group);
                if (originalIndex < 0) originalIndex = index;
                board.BeginGroup(originalIndex);
                LoadSetGroupIntoList(group);
                _numCopies.Value = Math.Clamp(group.Plan.Copies, 1, SetPrintPlanBuilder.MaxCopies);
                _activeBoard = board;
                _activeBoardGroupIndex = originalIndex;
                bool ok;
                try { ok = await RunSetPlanCoreAsync(group.Plan, originalIndex + 1, original.Groups.Count, group.Name); }
                catch (Exception ex)
                {
                    ok = false;
                    Log($"[错误] 第 {originalIndex + 1}/{original.Groups.Count} 组「{group.Name}」执行异常：{ex.Message}");
                }
                finally
                {
                    _activeBoard = null;
                    _activeBoardGroupIndex = -1;
                }
                state.CompleteCurrent(ok);
                board.CompleteGroup(originalIndex, ok);
                if (ok)
                {
                    _setBatchSucceeded++;
                    Log($"[成套] 第 {originalIndex + 1}/{original.Groups.Count} 组「{group.Name}」完成（{group.Plan.Items.Count} 项 × {group.Plan.Copies} 套）。");
                    continue;
                }
                _setBatchFailed++;
                Log($"[成套] 第 {originalIndex + 1}/{original.Groups.Count} 组「{group.Name}」失败或已停止，后续组不再自动开始。");
                break;
            }
        }
        catch (Exception ex)
        {
            Log("[错误] 成套打印批次中断：" + ex.Message);
        }
        var continuation = state.CreateContinuationPlan();
        board.MarkRemainingNotStarted();
        var total = original.Groups.Count;
        if (_setBatchFailed == 0 && continuation.Groups.Count == 0 && _setBatchSucceeded >= total)
        {
            _setBatchPendingPlan = null;
            _setBatchNotStarted = 0;
            _batchAwaitingDecision = false;
            board.ShowAllSucceeded(total);
            FinalizeSetBatchSuccess(total);
            return;
        }
        _setBatchPendingPlan = continuation.Groups.Count > 0 ? continuation : null;
        _setBatchNotStarted = continuation.Groups.Count;
        _batchAwaitingDecision = continuation.Groups.Count > 0;
        board.ShowDecision(_setBatchSucceeded, _setBatchFailed, continuation.Groups.Count);
        if (_batchAwaitingDecision)
        {
            _setStopRequested = false;
            SetRunningUi(false);
            if (board.WindowState == FormWindowState.Minimized) board.WindowState = FormWindowState.Normal;
            board.Activate();
            board.BringToFront();
            var names = string.Join("、", continuation.Groups.Take(4).Select(g => g.Name));
            if (continuation.Groups.Count > 4) names += " 等";
            SetProgressText($"成套已停在当前组：成功 {_setBatchSucceeded}/{total} 组，失败/停止 {_setBatchFailed} 组，{continuation.Groups.Count} 组未开始（{names}）");
            Log($"[成套] 已停在当前组：成功 {_setBatchSucceeded}/{total} 组，失败/停止 {_setBatchFailed} 组，还有 {continuation.Groups.Count} 组未开始（{names}）；等待在进度窗口选择“只继续未开始的组”或“结束”。");
        }
        else
        {
            FinalizeSetBatchStopped();
        }
    }

    private async Task ContinueSetBatchAsync(SetBatchPlan continuation, SetBatchProgressForm board)
    {
        if (!_batchRunning || !_batchAwaitingDecision || _running) return;
        _batchAwaitingDecision = false;
        _setBatchPendingPlan = null;
        _setBatchNotStarted = 0;
        board.BeginContinuation(continuation.Groups.Count);
        SetRunningUi(false);
        Log($"[成套] 用户选择继续尚未开始的 {continuation.Groups.Count} 组（已完成/失败组不重打）。");
        await RunSetBatchRoundAsync(continuation, board);
    }

    private void FinalizeSetBatchSuccess(int total)
    {
        _setStopRequested = false;
        _batchRunning = false;
        _batchAwaitingDecision = false;
        _setBatchPendingPlan = null;
        _setBatchBoard = null;
        _numCopies.Value = Math.Clamp(_setBatchOriginalCopies, 1, SetPrintPlanBuilder.MaxCopies);
        SetRunningUi(false);
        if (_list.Items.Count == 0) UpdateCounters();
        _ = RefreshSelectedStatusAsync(showProgress: false);
        _lastRunAllOk = true;
        SetProgressText($"成套完成：{total}/{total} 组");
        Log($"[成套] 全部完成：{total}/{total} 组。");
    }

    private void FinalizeSetBatchStopped()
    {
        if (!_batchRunning) return;
        var total = _setBatchOriginalPlan?.Groups.Count ?? 0;
        _setStopRequested = false;
        _batchRunning = false;
        _batchAwaitingDecision = false;
        _setBatchPendingPlan = null;
        _setBatchBoard = null;
        _numCopies.Value = Math.Clamp(_setBatchOriginalCopies, 1, SetPrintPlanBuilder.MaxCopies);
        SetRunningUi(false);
        if (_list.Items.Count == 0) UpdateCounters();
        _ = RefreshSelectedStatusAsync(showProgress: false);
        _lastRunAllOk = false;
        var tail = _setBatchNotStarted > 0 ? $"，未开始 {_setBatchNotStarted} 组" : string.Empty;
        SetProgressText($"成套中断：成功 {_setBatchSucceeded}/{total} 组，失败/停止 {_setBatchFailed} 组{tail}");
        Log($"[成套] 结束：成功 {_setBatchSucceeded}/{total} 组，失败/停止 {_setBatchFailed} 组，未开始 {_setBatchNotStarted} 组。");
    }

    /// <summary>成套：把当前组映射到主列表，沿用现有单集执行与进度/日志展示。</summary>
    private void LoadSetGroupIntoList(SetBatchGroup group)
    {
        _list.BeginUpdate();
        try
        {
            _list.Items.Clear();
            _map.Clear();
            _setRanges.Clear();
            foreach (var planItem in group.Plan.Items)
            {
                var item = new ListViewItem(Path.GetFileName(planItem.Path))
                {
                    Tag = planItem.Path,
                    ToolTipText = planItem.Path,
                };
                item.SubItems.Add("—");
                item.SubItems.Add("待打印");
                item.SubItems.Add("—");
                _list.Items.Add(item);
                _map[planItem.Path] = item;
                if (planItem.Pages.Length > 0) _setRanges[planItem.Path] = planItem.Pages;
            }
        }
        finally
        {
            _list.EndUpdate();
        }
        UpdateCounters();
        SetRunningUi(false);
        RefreshCoverFileUi();
        Log($"[成套] 当前组「{group.Name}」：{group.Plan.Copies} 套 × {group.Plan.Items.Count} 项；顺序：{DescribeSetOrder(group.Plan)}");
    }
    /// <summary>
    /// 执行单组成套计划：列表顺序就是一套内顺序，每项用各自范围，整套重复 N 套。
    /// 逐项复用现有单任务串行引擎（每次完成后才送下一项）；任一项失败/停止即不再送后续项和后续套。
    /// 调用方负责持有 _batchRunning 锁；本方法假设主列表已是该计划对应的文件行。
    /// </summary>
    private async Task<bool> RunSetPlanCoreAsync(SetPrintPlan plan, int groupNumber = 0, int groupCount = 0, string groupName = "")
    {
        _lastRunAllOk = false;
        var printer = Selected;
        if (printer is null) { Log("[错误] 没有选中打印机。"); return false; }
        var copies = plan.Copies;
        var paths = plan.Items.Select(i => i.Path).ToArray();
        if (_list.Items.Count != paths.Length)
        {
            Log($"[错误] 成套计划与当前列表数量不一致（计划 {paths.Length} 项，列表 {_list.Items.Count} 项）。");
            return false;
        }
        for (var i = 0; i < paths.Length; i++)
        {
            if (!string.Equals((string)_list.Items[i].Tag!, paths[i], StringComparison.OrdinalIgnoreCase))
            {
                Log("[错误] 成套计划与当前列表内容不一致。");
                return false;
            }
        }
        var groupTag = groupNumber > 0 ? $"第 {groupNumber}/{groupCount} 组「{groupName}」· " : string.Empty;
        _counted.Clear();
        _runRule = null;
        _runCoverPair = null;
        _runCoverPageSequence = null;
        _runDailyNote = string.Empty;
        _runHadWarnings = false;
        _runTotal = plan.TotalOccurrences;
        _runDone = 0;
        _runSucceeded = 0;
        _runSetLabel = string.Empty;
        _runSetNote = string.Empty;
        _setStopRequested = false;
        _bar.Maximum = Math.Max(1, _runTotal);
        _bar.Value = 0;
        SetProgressText(groupNumber > 0
            ? $"0 / {_runTotal} · 第 {groupNumber}/{groupCount} 组：{groupName} · {copies} 套 × {plan.Items.Count} 项"
            : $"0 / {_runTotal} · 成套打印：{copies} 套 × {plan.Items.Count} 项");
        for (var i = 0; i < _list.Items.Count; i++)
        {
            var item = _list.Items[i];
            item.SubItems[1].Text = "—";
            item.SubItems[2].Text = "待打印";
            item.SubItems[3].Text = "—";
            item.ForeColor = SystemColors.ControlText;
            item.ToolTipText = paths[i] + "\r\n成套范围：" + plan.Items[i].Scope;
        }
        Log($"{groupTag}开始成套打印：{copies} 套 × {plan.Items.Count} 项 → {printer.Name}；每套顺序：{DescribeSetOrder(plan)}（逐项打印并等本机队列清空；人工装订）");

        var allOk = true;
        var stopRequested = false;
        try
        {
            for (var set = 1; set <= copies && allOk; set++)
            {
                for (var i = 0; i < _list.Items.Count; i++)
                {
                    var item = _list.Items[i];
                    var planItem = plan.Items[i];
                    if (_activeBoard is not null && _activeBoardGroupIndex >= 0)
                    {
                        var boardGroupNo = _setBatchOriginalPlan is not null ? _activeBoardGroupIndex + 1 : groupNumber;
                        var boardGroupCount = _setBatchOriginalPlan?.Groups.Count ?? groupCount;
                        _activeBoard.UpdateItem(_activeBoardGroupIndex, boardGroupNo, boardGroupCount,
                            set, copies, i + 1, plan.Items.Count, Path.GetFileName(planItem.Path), planItem.Scope, planItem.Path);
                    }
                    var context = new SetPrintItemContext(set, copies, i + 1, plan.Items.Count, planItem.Pages, planItem.Scope,
                        groupNumber, groupCount, groupName);
                    _runSetLabel = context.LogPrefix;
                    _runSetNote = context.CompletionNote;
                    await StartPrintingAsync(new[] { item }, setContext: context);
                    await WaitForUiIdleAsync();
                    if (_setStopRequested)
                    {
                        stopRequested = true;
                        allOk = false;
                        break;
                    }
                    if (!_lastRunAllOk)
                    {
                        allOk = false;
                        break;
                    }
                }
            }
            if (allOk && _runDone != _runTotal) allOk = false;
        }
        catch (Exception ex)
        {
            allOk = false;
            Log($"[错误] {(groupNumber > 0 ? $"第 {groupNumber}/{groupCount} 组「{groupName}」" : string.Empty)}成套打印中断：{ex.Message}");
        }
        finally
        {
            _runSetLabel = string.Empty;
            _runSetNote = string.Empty;
            _setStopRequested = false;
            SetRunningUi(false);
            _ = RefreshSelectedStatusAsync(showProgress: false);
        }

        _lastRunAllOk = allOk;
        if (allOk)
        {
            // 每项完成后已等 UI 队列处理完进度回调，这里同步清空，避免解锁后抢点开始造成重打。
            AutoClearAfterSetPrintSuccess(paths, copies);
        }
        else
        {
            var prefix = groupNumber > 0 ? $"第 {groupNumber}/{groupCount} 组「{groupName}」：" : string.Empty;
            if (stopRequested)
            {
                if (_runSucceeded >= _runTotal)
                    Log($"{prefix}已请求停止成套打印：全部 {_runTotal} 项均已成功送出，但停止请求发生在结束前，列表保留；请核对打印机/队列后手动处理。");
                else
                    Log($"{prefix}已请求停止成套打印：成功 {_runSucceeded}/{_runTotal} 项，其余项未送、部分送出或告警（终态 {_runDone}/{_runTotal}），后续项/套未送，列表保留；已送出或在队列中的作业仍会打印，请核对后手动补打，不要直接整批重试。");
            }
            else
                Log($"{prefix}成套打印已中断：成功 {_runSucceeded}/{_runTotal} 项，其余项失败、跳过、告警或未送（终态 {_runDone}/{_runTotal}），列表保留。已送出的项可能已出纸，请先核对再手动补打，不要直接整批重试以免重复。");
            _bar.Value = Math.Min(_runTotal, _runDone);
            SetProgressText($"{_runDone} / {_runTotal}（成套中断）");
        }
        return allOk;
    }

    private void AutoClearAfterSetPrintSuccess(string[] printedPaths, int sets)
    {
        if (_running || _runHadWarnings || _runDone != _runTotal) return;
        if (_list.Items.Count != printedPaths.Length) return;
        var current = _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList();
        if (!current.SequenceEqual(printedPaths, StringComparer.OrdinalIgnoreCase)) return;
        var count = _list.Items.Count;
        _list.Items.Clear();
        _map.Clear();
        _setRanges.Clear();
        UpdateCounters();
        Log($"成套打印全部完成，已自动清空列表（{count} 个文件，{sets} 套，共 {_runTotal} 项）；逐项完成记录见上方日志。");
        ShowToast($"成套打印完成，已自动清空列表（{count} 个文件，{sets} 套）", success: true);
    }

    private async Task StartPrintingAsync(IReadOnlyList<ListViewItem>? subset,
        CoverPairPlan? overridePairPlan = null, CoverPairPlan? overrideSameDocPlan = null,
        CoverFilePair? overrideFilePair = null, SetPrintItemContext? setContext = null)
    {
        if (_running) return;
        if (_batchRunning && overrideFilePair is null && setContext is null) return;
        if (setContext is null && SelectedModeIndex == 3)
        {
            OpenSetBatchWorkbench(preferFolder: false);
            return;
        }
        _lastRunAllOk = false;
        var isRemainder = overridePairPlan is not null || overrideSameDocPlan is not null;

        var items = subset is { Count: > 0 }
            ? subset.ToList()
            : _list.Items.Cast<ListViewItem>().ToList();
        if (items.Count == 0) { MessageBox.Show(this, "列表是空的，先把文件拖进来。", "提示"); return; }

        var printer = Selected;
        if (printer is null) { MessageBox.Show(this, "没有选中打印机。", "提示"); return; }
        if (overrideFilePair is null && overridePairPlan is null && overrideSameDocPlan is null &&
            items.Count > 2 && SelectedModeIndex == 1 && CoverSourceIndex == 1)
        {
            await StartBatchCoverPairAsync(items);
            return;
        }

        PrintRule? rule = null;
        CoverPairJob? coverPairJob = null;
        CoverPairPlan? coverPageSequencePlan = null;
        CoverSequenceTemplate? coverSequenceTemplate = null;
        var mode = setContext is null ? SelectedModeIndex : 0;
        var pagesText = setContext is not null
            ? SetPrintPlanBuilder.NormalizeRange(setContext.Pages)
            : mode == 0 ? (_txtPages.Text ?? string.Empty).Trim() : string.Empty;
        var intervalSec = setContext is null && mode == 0 ? (int)_numInterval.Value : 0;
        var copies = setContext is null ? (int)_numCopies.Value : 1;
        var hasSpreadsheet = items.Any(i => PrintFileKinds.TryGetKind((string)i.Tag!, out var kind) && kind == PrintFileKind.Spreadsheet);
        var allSpreadsheets = items.All(i => PrintFileKinds.TryGetKind((string)i.Tag!, out var kind) && kind == PrintFileKind.Spreadsheet);
        if (mode != 0 && items.Any(i => !PrintFileKinds.IsWord((string)i.Tag!)))
        {
            MessageBox.Show(this, "封面/内容分打和封皮按页分打目前只支持 docx 文档。\r\n表格（xlsx/xls）和 PDF 请切换到「日常打印」。",
                "打印方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (mode == 0 && PrintPlanBuilder.ParsePageRanges(pagesText, 0, out var pageError, allSpreadsheets ? "工作表" : "页") is null)
        {
            MessageBox.Show(this, pageError, "页范围", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (mode == 1)
        {
            var cover = (int)_numCoverCopies.Value;
            var content = (int)_numContentCopies.Value;
            var sequenceTemplate = SelectedCoverTemplate;
            if (sequenceTemplate is null && cover < content)
            {
                MessageBox.Show(this, $"封皮份数（{cover}）不能小于内容份数（{content}）。", "打印方案",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (CoverSourceIndex == 1)
            {
                if (items.Count != 2)
                {
                    MessageBox.Show(this,
                        $"「封面/内容分打」选择「两个文件」时，需要 1 对（2 个）或成对的多个 Word 文档（当前 {items.Count} 个，不能是奇数/单个）。\r\n多对会按文件名自动配对；请检查列表或分批打印。",
                        "打印方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                var firstPath = (string)items[0].Tag!;
                var secondPath = (string)items[1].Tag!;
                var pair = overrideFilePair ?? CoverFilePairer.Pair(firstPath, secondPath, _dualSwap);
                if (pair is null)
                {
                    MessageBox.Show(this, "无法把这两个文件配成「封皮 + 内容」，请使用两个不同的 Word 文档。",
                        "打印方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                CoverPairPlan? pairPlan;
                if (overridePairPlan is not null)
                {
                    pairPlan = overridePairPlan;
                    coverSequenceTemplate = sequenceTemplate;
                }
                else if (sequenceTemplate is not null)
                {
                    coverSequenceTemplate = sequenceTemplate;
                    pairPlan = CoverSequenceParser.Parse(sequenceTemplate.Pattern, out var patternError);
                    if (pairPlan is null)
                    {
                        MessageBox.Show(this, $"顺序模板「{CoverSequenceDisplayName(sequenceTemplate)}」无效：{patternError}",
                            "打印方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }
                else
                {
                    pairPlan = CoverPairPlanBuilder.Build(cover, content, out var pairPlanError);
                    if (pairPlan is null)
                    {
                        MessageBox.Show(this, pairPlanError ?? "双文件分套参数无效。", "打印方案",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }
                var coverItem = items.FirstOrDefault(i => string.Equals((string)i.Tag!, pair.CoverPath, StringComparison.OrdinalIgnoreCase));
                var contentItem = items.FirstOrDefault(i => string.Equals((string)i.Tag!, pair.ContentPath, StringComparison.OrdinalIgnoreCase));
                if (coverItem is null || contentItem is null)
                {
                    MessageBox.Show(this, "封皮/内容文件配对失败，请重新添加这两个文件。", "打印方案",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                coverPairJob = new CoverPairJob(coverItem.Index, pair.CoverPath, contentItem.Index, pair.ContentPath, pairPlan);
            }
            else
            {
                if (overrideSameDocPlan is not null)
                {
                    coverSequenceTemplate = sequenceTemplate;
                    coverPageSequencePlan = overrideSameDocPlan;
                }
                else if (sequenceTemplate is not null)
                {
                    coverSequenceTemplate = sequenceTemplate;
                    coverPageSequencePlan = CoverSequenceParser.Parse(sequenceTemplate.Pattern, out var sequenceError);
                    if (coverPageSequencePlan is null)
                    {
                        MessageBox.Show(this, $"顺序模板「{CoverSequenceDisplayName(sequenceTemplate)}」无效：{sequenceError}",
                            "打印方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }
                else
                {
                    rule = PrintRule.Cover(cover, content);
                }
            }
        }
        else if (mode == 2)
        {
            rule = PrintRule.PageGrouped(
                (int)_numPageCoverPages.Value,
                (int)_numPageCoverCopies.Value,
                (int)_numPageContentCopies.Value);
        }

        var hasPdf = items.Any(i => PrintFileKinds.TryGetKind((string)i.Tag!, out var k) && k == PrintFileKind.Pdf);
        var pdfEditorPath = PdfXChangeCli.FindEditorPath(_cfg.ExternalPdfEditorPath);
        if (hasPdf && pdfEditorPath is null)
        {
            MessageBox.Show(this, "没有找到 PDF-XChange Editor，无法打印 PDF。\r\n请在「设置 → 外部工具」中检查或填写 PDF-XChange 路径。",
                "缺少 PDF 工具", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var spreadsheetProgId = ExternalTools.ResolveSpreadsheetProgId(_cfg.ExternalSpreadsheetProgId);
        if (hasSpreadsheet && Type.GetTypeFromProgID(spreadsheetProgId) is null)
        {
            MessageBox.Show(this, $"没有找到 {ExternalTools.SpreadsheetDisplayName(spreadsheetProgId)}（{spreadsheetProgId}），无法打印 xlsx/xls 表格。\r\n请在「设置 → 外部工具」中检查。",
                "缺少表格组件", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var printerTuning = ResolvePrinterTuning(printer.Name);
        var effectiveTimeoutSec = Math.Clamp(printerTuning.TimeoutSec, 10, 3600);
        var effectiveHangSec = Math.Clamp(printerTuning.HangSeconds, 10, 3600);
        var effectiveStepIntervalMs = Math.Clamp(printerTuning.CoverPairStepIntervalMs, 0, 60000);
        var effectiveWaitDrain = printerTuning.CoverPairWaitDrainEachStep;
        var effectiveQueueGraceMs = Math.Clamp(printerTuning.QueueGraceMs, 0, 30000);
        var effectiveQueuePollMs = Math.Clamp(printerTuning.QueuePollMs, 50, 5000);

        // 成套打印由外层在开始前确认一次；内部每项重用同一打印机，不再重复弹两次确认框。
        if (setContext is null && !ConfirmPrinterForRun(printer, effectiveTimeoutSec))
            return;

        foreach (var item in items)
        {
            item.SubItems[1].Text = "—";
            item.SubItems[2].Text = "待打印";
            item.SubItems[3].Text = "—";
            item.ToolTipText = setContext is not null
                ? (string)item.Tag! + "\r\n成套范围：" + setContext.Scope
                : (string)item.Tag!;
            item.ForeColor = SystemColors.ControlText;
        }

        var tasks = items.Select(i => new PrintTask(i.Index, (string)i.Tag!, rule)).ToList();
        var opt = new PrintOptions(printer.Name, printer.Port, copies, pagesText,
            effectiveTimeoutSec, effectiveHangSec, intervalSec,
            effectiveStepIntervalMs, effectiveWaitDrain,
            effectiveQueueGraceMs, effectiveQueuePollMs,
            _cfg.ExternalWordProgId, _cfg.ExternalWordProcessName,
            _cfg.ExternalSpreadsheetProgId, _cfg.ExternalSpreadsheetProcessName,
            _cfg.ExternalPdfEditorPath);

        _counted.Clear();
        _runRule = rule;
        _runCoverPair = coverPairJob;
        _runCoverPageSequence = coverPageSequencePlan;
        var rangeLabel = hasSpreadsheet ? "页/表范围" : "页范围";
        if (setContext is null)
        {
            _runTotal = tasks.Count;
            _runDone = 0;
            _runSucceeded = 0;
            _runHadWarnings = false;
            _runSetLabel = string.Empty;
            _runSetNote = string.Empty;
            _runDailyNote = rule is null && coverPairJob is null && coverPageSequencePlan is null && (pagesText.Length > 0 || intervalSec > 0)
                ? string.Join("，", new[]
                {
                    $"共 {copies} 份",
                    pagesText.Length > 0 ? $"{rangeLabel} {pagesText}" : null,
                    intervalSec > 0 ? $"间隔 {intervalSec} 秒/份" : null,
                }.Where(x => x is not null))
                : string.Empty;
            _bar.Maximum = Math.Max(1, _runTotal);
            _bar.Value = 0;
            SetProgressText($"0 / {_runTotal}");
        }
        else
        {
            _runDailyNote = string.Empty;
            _runSetLabel = setContext.LogPrefix;
            _runSetNote = setContext.CompletionNote;
        }

        _cts = new CancellationTokenSource();
        SetRunningUi(true);
        // 去掉列表的选中态和虚线焦点框，并让焦点落到"停止"上，打印时界面更干净
        _list.SelectedItems.Clear();
        if (setContext is null) _btnStop.Focus();
        if (setContext is not null)
            Log($"{(setContext.GroupNumber > 0 ? $"第 {setContext.GroupNumber}/{setContext.GroupCount} 组「{setContext.GroupName}」· " : string.Empty)}" +
                $"成套第 {setContext.SetNumber}/{setContext.SetCount} 套 · 第 {setContext.ItemNumber}/{setContext.ItemCount} 项：{Path.GetFileName(tasks[0].Path)}（{setContext.Scope}）→ {printer.Name}");
        else if (rule is { Mode: PrintMode.PageGroupedCover })
            Log($"开始打印 {tasks.Count} 份 → {printer.Name}（封皮按页分打：前 {rule.CoverPages} 页封皮，每页 {rule.CoverCopies} 份，内容 {rule.ContentCopies} 份）");
        else if (rule is { SplitCover: true })
            Log($"开始打印 {tasks.Count} 份 → {printer.Name}（封面/内容：封皮 {rule.CoverCopies} 份、内容 {rule.ContentCopies} 份）");
        else if (coverPairJob is not null)
        {
            var plan = coverPairJob.Plan;
            var coverName = Path.GetFileName(coverPairJob.CoverPath);
            var contentName = Path.GetFileName(coverPairJob.ContentPath);
            var order = coverSequenceTemplate is not null
                ? $"顺序模板「{CoverSequenceDisplayName(coverSequenceTemplate)}」：{CoverSequenceParser.DescribeSteps(plan.Steps)}"
                : isRemainder
                    ? $"补打剩余步骤：{CoverSequenceParser.DescribeSteps(plan.Steps)}"
                : plan.ExtraCoverCopies > 0
                    ? $"先补 {plan.ExtraCoverCopies} 张封皮，再（封皮 → 内容）×{plan.ContentCopies}"
                    : $"（封皮 → 内容）×{plan.ContentCopies}";
            Log($"开始打印 1 组（2 个文件）→ {printer.Name}（封面/内容双文件：{coverName}（封皮）×{plan.CoverCopies}、{contentName}（内容）×{plan.ContentCopies}；{order}；" +
                $"{(effectiveWaitDrain ? "每步等队列清空" : "不等队列")}，步间隔 {effectiveStepIntervalMs}ms）");
        }
        else if (coverPageSequencePlan is not null)
        {
            var plan = coverPageSequencePlan;
            Log($"开始打印 {tasks.Count} 个文件 → {printer.Name}（封面/内容同文档：顺序模板「{CoverSequenceDisplayName(coverSequenceTemplate)}」：{CoverSequenceParser.DescribeSteps(plan.Steps)}；皮=第 1 页、内=第 2 页起；" +
                $"{(effectiveWaitDrain ? "每步等队列清空" : "不等队列")}，步间隔 {effectiveStepIntervalMs}ms）");
        }
        else
        {
            var extras = new List<string>();
            if (intervalSec > 0) extras.Add($"间隔 {intervalSec} 秒/份");
            if (pagesText.Length > 0) extras.Add($"{rangeLabel} {pagesText}");
            Log($"开始打印 {tasks.Count} 个文件 → {printer.Name}（份数 {copies}" +
                (extras.Count > 0 ? "，" + string.Join("，", extras) : string.Empty) + "）");
        }

        var progress = new Progress<JobUpdate>(OnJobUpdate);
        RemainderPrintRequest? reprint = null;
        var thisRunAllOk = false;
        try
        {
            _engineTask = PrintEngine.RunAsync(tasks, opt, progress, _cts.Token, coverPairJob, coverPageSequencePlan);
            var summary = await _engineTask;

            Log($"[完成] 成功 {summary.Ok}，失败 {summary.Failed}，跳过 {summary.Skipped}，用时 {summary.Elapsed.TotalSeconds:F1}s");
            thisRunAllOk = summary.Ok == tasks.Count && summary.Failed == 0 && summary.Skipped == 0 && !_runHadWarnings;
            if (summary.Failed > 0)
            {
                var remainder = BuildRemainderRequest(summary, items, coverPairJob, coverPageSequencePlan);
                if (remainder is not null)
                {
                    Log($"可补打剩余：{remainder.Description}");
                    if (MessageBox.Show(this,
                            $"有 {summary.Failed} 份失败，详情见日志。\r\n\r\n已送出的部分不会重打；可只补打未送出的剩余份数：\r\n{remainder.Description}\r\n\r\n现在补打剩余吗？",
                            "补打剩余", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                            MessageBoxDefaultButton.Button1) == DialogResult.Yes)
                        reprint = remainder;
                }
                else if (setContext is null)
                {
                    MessageBox.Show(this, $"有 {summary.Failed} 份失败，详情见日志。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            else if (setContext is null && summary.Ok == tasks.Count && summary.Failed == 0 && summary.Skipped == 0)
            {
                // 等本轮所有进度回调（逐文件完成日志）处理完，再自动清空；只清“整份列表都成功打印完”的情况。
                var printedPaths = tasks.Select(t => t.Path).ToArray();
                BeginInvoke(new Action(() => AutoClearAfterFullSuccess(printedPaths)));
            }
        }
        catch (Exception ex)
        {
            Log("[错误] " + ex.Message);
            if (setContext is null) MessageBox.Show(this, ex.Message, "打印失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _engineTask = null;
            _cts?.Dispose();
            _cts = null;
            SetRunningUi(false);
            _ = RefreshSelectedStatusAsync(showProgress: false);
            // 跑完后保留进度条和 x / y，别一结束就清空，用户还得知道刚刚打了多少
            var hasItems = _list.Items.Count > 0;
            var locked = _running || _batchRunning;
            _btnStart.Enabled = (SelectedModeIndex == 3 || hasItems) && !locked;
            _btnClear.Enabled = hasItems && !locked;
            _btnHelp.Enabled = !locked;
            if (_runTotal > 0)
            {
                _bar.Maximum = Math.Max(1, _runTotal);
                _bar.Value = Math.Min(_runTotal, _runDone);
                SetProgressText($"{_runDone} / {_runTotal}" + (setContext is null ? string.Empty : "（成套）"));
            }
        }
        if (reprint is not null)
        {
            Log($"开始补打剩余：{reprint.Description}");
            await StartPrintingAsync(reprint.Items, reprint.DualPlan, reprint.SameDocPlan, reprint.FilePair);
        }
        else
        {
            _lastRunAllOk = thisRunAllOk;
        }
    }

    private void PrintSelectedOnly()
    {
        if (_running || _batchRunning) return;
        if (_list.SelectedItems.Count == 0) { Log("先选中要打印的行（Ctrl/Shift 可多选）。"); return; }
        _ = StartPrintingAsync(_list.SelectedItems.Cast<ListViewItem>().ToList());
    }

    /// <summary>双文件模式下列表超过 2 个且为偶数时，先自动配成多对，再逐对复用单对打印流程。</summary>
    private async Task StartBatchCoverPairAsync(IReadOnlyList<ListViewItem> allItems)
    {
        var items = allItems.ToList();
        var paths = items.Select(i => (string)i.Tag!).ToList();
        var pairs = CoverFilePairer.PairMany(paths, swapped: false, out var error);
        if (pairs is null || pairs.Count == 0)
        {
            MessageBox.Show(this, error ?? "无法自动配对封皮和内容。", "批量配对", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var sample = string.Join("；", pairs.Take(5).Select(p => $"{Path.GetFileName(p.CoverPath)} + {Path.GetFileName(p.ContentPath)}"));
        var more = pairs.Count > 5 ? $" …（共 {pairs.Count} 对）" : string.Empty;
        if (MessageBox.Show(this,
                $"已按文件名自动配成 {pairs.Count} 对（每对按顺序打印）：\r\n{sample}{more}\r\n\r\n使用当前模式、份数/顺序模板与打印机开始批量打印吗？",
                "批量配对", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1) != DialogResult.Yes)
            return;
        Log($"批量配对：{pairs.Count} 对 → {string.Join("；", pairs.Select(p => $"{Path.GetFileName(p.CoverPath)} + {Path.GetFileName(p.ContentPath)}"))}");
        _batchRunning = true;
        SetRunningUi(false); // 批量期间持续锁定界面（每对结束的 SetRunningUi(false) 也会因 _batchRunning 保持锁定）
        var failedAt = -1;
        try
        {
            for (var pi = 0; pi < pairs.Count; pi++)
            {
                var pair = pairs[pi];
                var coverItem = items.FirstOrDefault(i => string.Equals((string)i.Tag!, pair.CoverPath, StringComparison.OrdinalIgnoreCase));
                var contentItem = items.FirstOrDefault(i => string.Equals((string)i.Tag!, pair.ContentPath, StringComparison.OrdinalIgnoreCase));
                if (coverItem is null || contentItem is null)
                {
                    MessageBox.Show(this, $"第 {pi + 1} 对的封皮/内容文件不在列表中，批量打印停止。", "批量配对",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    failedAt = pi;
                    break;
                }
                Log($"批量第 {pi + 1}/{pairs.Count} 对：{Path.GetFileName(pair.CoverPath)}（封皮） + {Path.GetFileName(pair.ContentPath)}（内容）");
                await StartPrintingAsync(new[] { coverItem, contentItem }, overrideFilePair: pair);
                if (!_lastRunAllOk)
                {
                    failedAt = pi;
                    break;
                }
            }
        }
        finally
        {
            _batchRunning = false;
            SetRunningUi(false);
            _ = RefreshSelectedStatusAsync(showProgress: false);
        }

        if (failedAt >= 0)
        {
            Log($"批量配对已停止：第 {failedAt + 1}/{pairs.Count} 对未完整成功，后续对未送；列表保留可用「补打剩余」或检查后重试。");
            return;
        }
        var current = _list.Items.Cast<ListViewItem>().Select(i => (string)i.Tag!).ToList();
        if (current.Count == paths.Count && current.SequenceEqual(paths, StringComparer.OrdinalIgnoreCase))
        {
            var count = current.Count;
            _list.Items.Clear();
            _map.Clear();
            _setRanges.Clear();
            UpdateCounters();
            Log($"批量 {pairs.Count} 对全部打印完成，已自动清空列表（{count} 个文件）。");
        }
        else
        {
            Log("批量配对全部完成，但打印期间列表有变动，未自动清空。");
        }
    }

    private static string ShortName(string name, int max = 12) =>
        name.Length <= max ? name : name[..(max - 1)] + "…";

    private void OnJobUpdate(JobUpdate u)
    {
        if (u.Index < 0 || u.Index >= _list.Items.Count) return;
        var item = _list.Items[u.Index];
        var path = (string)item.Tag!;
        var logText = u.Message;
        var isSpreadsheetFile = PrintFileKinds.TryGetKind(path, out var rowKind) && rowKind == PrintFileKind.Spreadsheet;

        // 表格不计物理打印页：页数列显示工作表数（如 "2 表"）；Word/PDF 仍显示页数。
        if (u.PageCount > 0) item.SubItems[1].Text = isSpreadsheetFile ? $"{u.PageCount} 表" : u.PageCount.ToString();
        if (u.Elapsed > TimeSpan.Zero) item.SubItems[3].Text = $"{u.Elapsed.TotalSeconds:F1}s";
        if (u.State == JobState.Printing)
        {
            var progressTip = _runSetNote.Length > 0
                ? $"{_runSetNote}\r\n{path}"
                : path;
            SetProgressText($"{Math.Min(_runTotal, _runDone + 1)} / {_runTotal} · 正在打印：{Path.GetFileName(path)}", progressTip);
        }

        switch (u.State)
        {
            case JobState.Printing:
                item.SubItems[2].Text = string.IsNullOrEmpty(u.Message) ? "打印中…" : u.Message;
                item.ForeColor = SystemColors.ControlText;
                break;

            case JobState.Done:
                // 状态列只放短词，异常提示挪到 tooltip + 日志，列宽才压得窄
                item.SubItems[2].Text = "完成";
                item.ForeColor = string.IsNullOrEmpty(u.Message) ? SystemColors.ControlText : Color.FromArgb(180, 95, 0);
                if (!string.IsNullOrEmpty(u.Message)) _runHadWarnings = true;
                var planNote = DualCoverPlanNote(u.Index, u.PageCount) ?? CoverTemplatePlanNote(u.PageCount) ?? CoverPlanNote(u.PageCount);
                if (planNote is null && _runSetNote.Length > 0) planNote = _runSetNote;
                if (planNote is null && _runRule is null && _runCoverPair is null && _runCoverPageSequence is null && _runDailyNote.Length > 0)
                    planNote = _runDailyNote;
                if (planNote is not null)
                {
                    item.ToolTipText = path + "\r\n" + planNote +
                                       (string.IsNullOrEmpty(u.Message) ? string.Empty : "\r\n⚠ " + u.Message);
                    logText = "完成（" + planNote + "）" + (string.IsNullOrEmpty(u.Message) ? string.Empty : "；" + u.Message);
                }
                else if (!string.IsNullOrEmpty(u.Message))
                {
                    item.ToolTipText = path + "\r\n⚠ " + u.Message;
                    logText = "完成；" + u.Message;
                }
                else
                {
                    // 没有页范围/间隔等附加说明的普通日常打印也必须逐文件记入日志，清空列表后仍可追溯。
                    logText = u.PageCount > 0
                        ? (isSpreadsheetFile ? $"完成（{u.PageCount} 个工作表）" : $"完成（{u.PageCount} 页）")
                        : "完成";
                }
                break;

            case JobState.Failed:
                item.SubItems[2].Text = "失败";
                item.ForeColor = Color.Firebrick;
                if (!string.IsNullOrEmpty(u.Message))
                    item.ToolTipText = path + "\r\n✗ " + u.Message;
                break;

            case JobState.Skipped:
                item.SubItems[2].Text = "已取消";
                item.ForeColor = SystemColors.GrayText;
                break;
        }

        if (!string.IsNullOrEmpty(logText) && u.State != JobState.Printing)
        {
            var logOrigin = _runSetLabel.Length > 0 ? _runSetLabel : $"[{u.Index + 1}] ";
            Log($"{logOrigin}{Path.GetFileName(path)}：{logText}");
        }

        if ((u.State is JobState.Done or JobState.Failed or JobState.Skipped) && _counted.Add(u.Index))
        {
            _runDone++;
            if (u.State == JobState.Done && string.IsNullOrEmpty(u.Message)) _runSucceeded++;
            _bar.Value = Math.Min(_bar.Maximum, _runDone);
            SetProgressText($"{_runDone} / {_runTotal}");
        }

        if (u.State != JobState.Pending) _list.EnsureVisible(u.Index);
    }

    /// <summary>封面模式下完成时的出纸页数说明（封皮 P + 内容 N×(L-1)）。</summary>
    private string? CoverPlanNote(int pageCount)
    {
        if (_runRule is not { SplitCover: true } || pageCount <= 0) return null;

        if (_runRule is { Mode: PrintMode.PageGroupedCover })
        {
            var coverPages = _runRule.CoverPages;
            if (pageCount <= coverPages) return null;
            var contentPages = pageCount - coverPages;
            var physical = _runRule.CoverCopies * coverPages + _runRule.ContentCopies * contentPages;
            return $"封皮 {_runRule.CoverCopies}×{coverPages} + 内容 {_runRule.ContentCopies}×{contentPages} = {physical} 页";
        }

        var oldContentPages = pageCount - 1;
        var oldPhysical = _runRule.CoverCopies + _runRule.ContentCopies * oldContentPages;
        return $"封皮 {_runRule.CoverCopies} + 内容 {_runRule.ContentCopies}×{oldContentPages} = {oldPhysical} 页";
    }

    /// <summary>双文件封面/内容分打：每行按自己的角色/份数/页数记录实际出纸张数。</summary>
    private string? DualCoverPlanNote(int index, int pageCount)
    {
        if (_runCoverPair is not { } pair || pageCount <= 0) return null;
        if (index == pair.CoverIndex)
            return $"封皮 {pair.Plan.CoverCopies} 份 × {pageCount} 页 = {pair.Plan.CoverCopies * pageCount} 页";
        if (index == pair.ContentIndex)
            return $"内容 {pair.Plan.ContentCopies} 份 × {pageCount} 页 = {pair.Plan.ContentCopies * pageCount} 页";
        return null;
    }

    /// <summary>同一文档 + 顺序模板：皮 = 第1页一份，内 = 第2页到末页一份。</summary>
    private string? CoverTemplatePlanNote(int pageCount)
    {
        if (_runCoverPageSequence is not { } plan || pageCount <= 1) return null;
        var contentPages = pageCount - 1;
        var physical = plan.CoverCopies + plan.ContentCopies * contentPages;
        return $"封皮 {plan.CoverCopies}×1 + 内容 {plan.ContentCopies}×{contentPages} = {physical} 页";
    }

    // ------------------------------------------------------------------ 窗口

    private void RestoreWindow()
    {
        // 按 96 DPI 逻辑像素保存/恢复尺寸（AutoScaleMode.Dpi 会先把窗体按当前 DPI 放大）。
        var wanted = new Size(Sc(Math.Clamp(_cfg.Width, 200, 10000)), Sc(Math.Clamp(_cfg.Height, 150, 10000)));
        Screen? matched = null;
        if (_cfg.X != int.MinValue && _cfg.Y != int.MinValue)
        {
            var bounds = new Rectangle(_cfg.X, _cfg.Y, wanted.Width, wanted.Height);
            matched = Screen.AllScreens.FirstOrDefault(s => s.WorkingArea.IntersectsWith(bounds));
        }
        var screen = matched ?? Screen.PrimaryScreen;
        if (screen is null) return;
        var work = screen.WorkingArea;
        var width = Math.Clamp(wanted.Width, Math.Min(MinimumSize.Width, work.Width), work.Width);
        var height = Math.Clamp(wanted.Height, Math.Min(MinimumSize.Height, work.Height), work.Height);
        var x = matched is null ? work.Left + Math.Max(0, (work.Width - width) / 2) : Math.Clamp(_cfg.X, work.Left, work.Right - width);
        var y = matched is null ? work.Top + Math.Max(0, (work.Height - height) / 2) : Math.Clamp(_cfg.Y, work.Top, work.Bottom - height);
        StartPosition = FormStartPosition.Manual;
        Location = new Point(x, y);
        Size = new Size(width, height);
        if (_cfg.Maximized) WindowState = FormWindowState.Maximized;
    }

    private int SplitterBarHeight => Sc(6);
    private int LogMinHeight => Sc(86);
    private int ListMinHeight => Sc(60);

    /// <summary>恢复保存的日志区高度；0/负数按可用高度的一半。窗口太小时先不动，等尺寸恢复再夹取。</summary>
    private void ApplySavedLogHeight()
    {
        if (IsDisposed || _splitGrid.IsDisposed || _splitGrid.Height <= 0) return;
        ApplyLogHeight(_cfg.LogHeight > 0 ? Sc(_cfg.LogHeight) : 0);
    }

    /// <summary>窗口尺寸变化时重新夹取当前日志高度，保证列表/日志都不低于最小高度。</summary>
    private void NormalizeLogHeight() => ApplyLogHeight(_logHeight);

    private void ApplyLogHeight(int wanted)
    {
        if (IsDisposed || _splitGrid.IsDisposed || _splitGrid.Height <= 0) return;
        var available = _splitGrid.Height - SplitterBarHeight;
        if (!SplitLayoutMath.TryClampLogHeight(available, wanted, LogMinHeight, ListMinHeight, out var height)) return;
        _logHeight = height;
        if ((int)_splitGrid.RowStyles[2].Height != height) _splitGrid.RowStyles[2].Height = height;
    }

    private void EndSplitDrag()
    {
        _draggingSplit = false;
        if (_splitBar.Capture) _splitBar.Capture = false;
    }

    private async void OnFormClosing(object? sender, FormClosingEventArgs e)
    {
        if (_allowClose) { SaveSettings(); return; }
        if (_closeInProgress) { e.Cancel = true; return; }

        if (_batchRunning)
        {
            if (_batchAwaitingDecision && _setBatchBoard is { IsDisposed: false } board)
            {
                if (board.WindowState == FormWindowState.Minimized) board.WindowState = FormWindowState.Normal;
                board.Activate();
                MessageBox.Show(this, "成套打印正在等待你的选择：请在“成套打印 · 进度”窗口点「只继续未开始的组」或「结束并保留当前组」。",
                    "成套打印", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show(this, "正在批量/成套打印，请先点「停止」或等当前步骤结束后再关闭。", "正在打印",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            e.Cancel = true;
            return;
        }

        if (_running)
        {
            if (MessageBox.Show(this, $"正在打印（{_runDone}/{_runTotal}）。退出会中断后面的文件，当前这份仍会送出。\r\n确定退出？",
                    "还在打印", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                e.Cancel = true;
                return;
            }

            _closeInProgress = true;
            e.Cancel = true;
            _cts?.Cancel();
            Log("正在收尾…");

            var engine = _engineTask;
            try
            {
                if (engine is not null)
                {
                    var completed = await Task.WhenAny(engine, Task.Delay(10_000));
                    if (completed != engine)
                    {
                        Log("[提示] 打印线程 10 秒内没有结束，直接退出（WPS 可能仍有弹窗未处理）。");
                    }
                }
            }
            catch { }
            _allowClose = true;
            Close();
            return;
        }

        SaveSettings();
    }

    private void SaveSettings()
    {
        if (_settingsImportedPendingRestart) return;
        _cfg.Printer = Selected?.Name ?? _cfg.Printer;
        _cfg.PrintMode = SelectedModeIndex;
        _cfg.Copies = (int)_numCopies.Value;
        _cfg.DailyIntervalSec = (int)_numInterval.Value;
        _cfg.DailyPages = (_txtPages.Text ?? string.Empty).Trim();
        _cfg.CoverCopies = (int)_numCoverCopies.Value;
        _cfg.ContentCopies = (int)_numContentCopies.Value;
        _cfg.CoverSource = CoverSourceIndex;
        _cfg.PageCoverPages = (int)_numPageCoverPages.Value;
        _cfg.PageCoverCopies = (int)_numPageCoverCopies.Value;
        _cfg.PageContentCopies = (int)_numPageContentCopies.Value;
        if (WindowState != FormWindowState.Minimized)
            _cfg.Maximized = WindowState == FormWindowState.Maximized;

        if (WindowState == FormWindowState.Normal)
        {
            // 以 96 DPI 逻辑像素保存；150% 时窗口物理像素是逻辑值的 1.5 倍，下次启动再由 DPI 自动缩放恢复。
            _cfg.Width = Math.Max(1, (int)Math.Round(Width * 96.0 / DeviceDpi));
            _cfg.Height = Math.Max(1, (int)Math.Round(Height * 96.0 / DeviceDpi));
            _cfg.X = Location.X;
            _cfg.Y = Location.Y;
        }

        // 只写夹取过的合法高度；窗口被压得极小时保留上一次的合法值，绝不写负数。
        if (SplitLayoutMath.TryClampLogHeight(_splitGrid.Height - SplitterBarHeight, _logHeight,
                LogMinHeight, ListMinHeight, out var saveLogHeight))
            _cfg.LogHeight = Math.Max(1, (int)Math.Round(saveLogHeight * 96.0 / DeviceDpi));
        else if (_logHeight > 0)
            _cfg.LogHeight = Math.Max(1, (int)Math.Round(_logHeight * 96.0 / DeviceDpi));

        PersistConfig();
    }

    private void PersistConfig()
    {
        if (_settingsImportedPendingRestart) return;
        _cfg.Save();
        var error = AppSettings.LastSaveError;
        if (error is null)
        {
            _lastConfigSaveError = null;
            return;
        }
        if (string.Equals(_lastConfigSaveError, error, StringComparison.Ordinal)) return;
        _lastConfigSaveError = error;
        Log("[警告] 设置保存失败（目录只读或被占用？）：" + error);
    }

    /// <summary>底部居中短暂提示（非模态、不抢焦点）；只用于已完成的反馈，不替代错误详情/日志。</summary>
    private void ShowToast(string message, bool success = false)
    {
        if (!IsHandleCreated || IsDisposed) return;
        if (_toast is null)
        {
            _toast = new Label
            {
                AutoSize = false,
                Visible = false,
                TextAlign = ContentAlignment.MiddleCenter,
                UseMnemonic = false,
                Font = new Font(Font.FontFamily, Font.SizeInPoints + 0.5f, FontStyle.Bold),
            };
            Controls.Add(_toast);
        }
        if (_toastTimer is null)
        {
            _toastTimer = new System.Windows.Forms.Timer { Interval = 2800 };
            _toastTimer.Tick += (_, _) =>
            {
                _toastTimer?.Stop();
                if (_toast is not null) _toast.Visible = false;
            };
        }
        _toastTimer.Stop();
        _toast.Text = message;
        _toast.ForeColor = Color.White;
        _toast.BackColor = success ? UiTheme.Success : Color.FromArgb(30, 41, 59);
        var padX = Sc(16);
        var padY = Sc(9);
        var maxWidth = Math.Max(Sc(160), ClientSize.Width - Sc(80));
        var textSize = TextRenderer.MeasureText(message, _toast.Font,
            new Size(Math.Max(Sc(80), maxWidth - padX * 2), int.MaxValue),
            TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
        var width = Math.Min(maxWidth, textSize.Width + padX * 2);
        var height = Math.Max(Sc(36), textSize.Height + padY * 2);
        var x = Math.Max(Sc(8), (ClientSize.Width - width) / 2);
        var y = Math.Max(Sc(8), ClientSize.Height - Sc(80) - height);
        _toast.Bounds = new Rectangle(x, y, width, height);
        _toast.Region?.Dispose();
        _toast.Region = new Region(UiTheme.RoundRect(new Rectangle(0, 0, width, height), Sc(7)));
        _toast.Visible = true;
        _toast.BringToFront();
        _toastTimer.Start();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _toastTimer?.Stop();
            _toastTimer?.Dispose();
            _toastTimer = null;
            _cts?.Dispose();
            _cts = null;
            _updateTimer?.Stop();
            _updateTimer?.Dispose();
            _updateTip?.Dispose();
            _updateTip = null;
            _statusTimer?.Stop();
            _statusTimer?.Dispose();
            _statusCts?.Cancel();
            _statusCts?.Dispose();
            _statusCts = null;
            _deviceTip?.Dispose();
            _deviceTip = null;
            _modeHintTip?.Dispose();
            _modeHintTip = null;
            _progressTip?.Dispose();
            _progressTip = null;
            _coverSeqMenu?.Dispose();
            _coverSeqMenu = null!;
            _contextMenu?.Dispose();
            _contextMenu = null;
        }
        base.Dispose(disposing);
    }

    // ------------------------------------------------------------------ 日志

    /// <summary>日志按天一个文件，只保留最近 30 天。</summary>
    private void CleanupOldLogs()
    {
        try
        {
            if (_cfg.LogRetentionDays <= 0) return;

            var dir = Path.Combine(AppSettings.DataDir, "logs");
            if (!Directory.Exists(dir)) return;

            var cutoff = DateTime.Now.AddDays(-_cfg.LogRetentionDays);
            foreach (var file in Directory.EnumerateFiles(dir, "*.log"))
            {
                try { if (File.GetLastWriteTime(file) < cutoff) File.Delete(file); } catch { }
            }
        }
        catch { }
    }

    private void Log(string message)
    {
        var line = $"{DateTime.Now:HH:mm:ss}  {message}";

        if (_log.TextLength > 400_000) _log.Clear();      // 防长时间运行后界面变卡
        _log.AppendText(line + Environment.NewLine);
        _log.SelectionStart = _log.TextLength;
        _log.ScrollToCaret();

        LogFileWriter.Enqueue(line);
    }
}
