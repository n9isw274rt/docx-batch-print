using System.Diagnostics;
using System.Runtime.InteropServices;

namespace DocxPrint;

public sealed class MainForm : Form
{
    private readonly AppSettings _cfg;
    private readonly string[] _startupPaths;
    private readonly Dictionary<string, ListViewItem> _map = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<int> _counted = new();

    private ComboBox _cboPrinter = null!;
    private NumericUpDown _numCopies = null!;
    private Label _lblCopies = null!;
    private Panel _copiesSpacer = null!;
    private ComboBox _cboMode = null!;
    private TableLayoutPanel _coverRow = null!;
    private NumericUpDown _numCoverCopies = null!;
    private NumericUpDown _numContentCopies = null!;
    private TableLayoutPanel _pageCoverRow = null!;
    private NumericUpDown _numPageCoverPages = null!;
    private NumericUpDown _numPageCoverCopies = null!;
    private NumericUpDown _numPageContentCopies = null!;
    private Label _lblPageCoverHint = null!;
    private PrintRule? _runRule;
    private ListView _list = null!;
    private Label _lblEmpty = null!;
    private SplitContainer _split = null!;
    private Button _btnStart = null!;
    private Button _btnStop = null!;
    private Button _btnClear = null!;
    private ProgressBar _bar = null!;
    private Label _lblProgress = null!;
    private Button _btnAbout = null!;
    private Button _btnSettings = null!;
    private Button _btnLogDir = null!;
    private Label _lblUpdateStatus = null!;
    private Button _btnPurge = null!;
    private Button _btnRefresh = null!;
    private RichTextBox _log = null!;
    private Label _logHeader = null!;

    private List<PrinterEntry> _printers = new();
    private UpdateInfo? _pendingUpdate;
    private string? _pendingZip;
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
    private ToolTip? _deviceTip;
    private System.Windows.Forms.Timer _statusTimer = null!;
    private CancellationTokenSource? _statusCts;
    private int _statusSeq;
    private bool _allowClose;
    private int _runTotal;
    private int _runDone;

    public MainForm(string[] startupPaths)
    {
        _startupPaths = startupPaths;
        _cfg = AppSettings.Load();

        BuildUi();
        RestoreWindow();
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)!; } catch { }

        _updateTimer = new System.Windows.Forms.Timer { Interval = 30 * 60 * 1000 };
        _updateTimer.Tick += (_, _) => { if (!_running) _ = CheckForUpdatesAsync(); };
        _statusTimer = new System.Windows.Forms.Timer { Interval = 10 * 1000 };
        _statusTimer.Tick += (_, _) => { if (!_running) _ = RefreshSelectedStatusAsync(showProgress: false); };

        Shown += (_, _) => BeginInvoke(new Action(() =>
        {
            CleanupOldLogs();
            Log($"程序启动，首屏 {Program.StartupClock.ElapsedMilliseconds} ms，日志目录 " + Path.Combine(AppSettings.DataDir, "logs"));
            Log($"打印模式：{_cboMode.Text}。");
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
        MinimumSize = new Size(Sc(880), Sc(300));
        Size = new Size(_cfg.Width, _cfg.Height);
        KeyPreview = true;
        AllowDrop = true;
        BackColor = SystemColors.Control;

        // ---------- 顶部：第一排（打印机/模式/份数 + 操作按钮），下面两排是两种封面模式的参数行 ----------
        var top = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 3,
            Padding = new Padding(6, 6, 6, 4),
            Margin = new Padding(0),
        };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // 左列内部再用一个表格：只有打印机下拉是"百分比"，窗口变窄时它先收缩，其余控件不换行
        var leftGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 8,
            RowCount = 1,
            Margin = new Padding(0),
        };
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 打印机
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f)); // 下拉（吃掉剩余）
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 设备状态
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 刷新
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 打印模式
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 份数
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 数字
        leftGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));      // 日常份数占位（封面模式撑住宽度）
        leftGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // 第一排所有控件都以行高中线为基准垂直居中：标签/下拉/数字框/按钮不靠上下 Margin 硬凑，
        // 而是交给 TableLayoutPanel 按 Anchor（只锚左右、不锚上下）自动居中，换字体或缩放后也在同一条中线上。
        var lblPrinter = NewLabel("打印机");
        lblPrinter.Anchor = AnchorStyles.Left;
        lblPrinter.Margin = new Padding(0, 0, 6, 0);

        _cboPrinter = new ComboBox
        {
            Anchor = AnchorStyles.Left | AnchorStyles.Right,
            DropDownStyle = ComboBoxStyle.DropDownList,
            MinimumSize = new Size(Sc(130), 0),
            Margin = new Padding(0, 0, 10, 0),
        };
        _cboPrinter.SelectedIndexChanged += (_, _) =>
        {
            ShowPrinterHint();
            _ = RefreshSelectedStatusAsync();
        };

        // 设备状态：固定在「刷新」左边、固定宽度右对齐（文字变化不会挤动刷新/模式等控件）；
        // 超长省略，悬停看完整信息；点击可重新探测。内容来自后台状态 + TCP/IP 打印机的 PJL 查询。
        _lblDeviceStatus = new Label
        {
            Anchor = AnchorStyles.Right,
            AutoSize = false,
            Width = Sc(90),
            Height = Sc(24),
            TextAlign = ContentAlignment.MiddleRight,
            AutoEllipsis = true,
            Text = "设备：—",
            ForeColor = SystemColors.GrayText,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 6, 0),
            AccessibleName = "打印机状态",
        };
        _lblDeviceStatus.Click += (_, _) => _ = RefreshSelectedStatusAsync();
        _deviceTip = new ToolTip();
        _deviceTip.SetToolTip(_lblDeviceStatus, "正在获取打印机状态…");

        _btnRefresh = NewButton("刷新");
        _btnRefresh.Anchor = AnchorStyles.Left;
        _btnRefresh.Margin = new Padding(0, 0, 14, 0);
        _btnRefresh.Click += (_, _) => { if (!_running) LoadPrinters(); };

        _cboMode = new ComboBox
        {
            Anchor = AnchorStyles.Left,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = Sc(140),
            Margin = new Padding(0, 0, 12, 0),
            AccessibleName = "打印模式",
        };
        _cboMode.Items.AddRange(new object[] { "日常打印", "封面/内容分打", "封皮按页分打" });
        // 记住上次选择的打印模式；首次运行或配置损坏时回到日常打印
        _cboMode.SelectedIndex = Math.Clamp(_cfg.PrintMode, 0, 2);

        _lblCopies = NewLabel("份数");
        _lblCopies.Anchor = AnchorStyles.Left;
        _lblCopies.Margin = new Padding(0, 0, 6, 0);

        _numCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(56),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.Copies, 1, 999),
            Margin = new Padding(0),
        };
        _numCopies.MouseWheel += OnCopiesWheel;

        // 封面模式会隐藏「份数」；用一个等宽占位撑住这一格，打印机下拉才不会变宽，
        // 模式下拉/刷新按钮的位置也就不会在切换模式时跳动。
        var copiesWidth = _lblCopies.PreferredSize.Width + _lblCopies.Margin.Horizontal
                          + _numCopies.Width + _numCopies.Margin.Horizontal;
        _copiesSpacer = new Panel
        {
            Width = copiesWidth,
            Height = 1,
            Margin = new Padding(0),
            Visible = false,
        };

        leftGrid.Controls.Add(lblPrinter, 0, 0);
        leftGrid.Controls.Add(_cboPrinter, 1, 0);
        leftGrid.Controls.Add(_lblDeviceStatus, 2, 0);
        leftGrid.Controls.Add(_btnRefresh, 3, 0);
        leftGrid.Controls.Add(_cboMode, 4, 0);
        leftGrid.Controls.Add(_lblCopies, 5, 0);
        leftGrid.Controls.Add(_numCopies, 6, 0);
        leftGrid.Controls.Add(_copiesSpacer, 7, 0);

        var rightFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = new Padding(10, 0, 0, 0),
            Anchor = AnchorStyles.Right,
        };

        _btnStart = NewButton("开始打印");
        _btnStart.Click += async (_, _) => await StartPrintingAsync(null);

        _btnStop = NewButton("停止", enabled: false);
        _btnStop.Click += (_, _) =>
        {
            _cts?.Cancel();
            _btnStop.Enabled = false;
            Log("已请求停止：当前这份送完后不再送新的。");
        };

        _btnClear = NewButton("清空列表");
        _btnClear.Click += (_, _) => ClearList();


        rightFlow.Controls.Add(_btnStart);
        rightFlow.Controls.Add(_btnStop);
        rightFlow.Controls.Add(_btnClear);

        top.Controls.Add(leftGrid, 0, 0);
        top.Controls.Add(rightFlow, 1, 0);

        // 封面/内容分打参数行：只在勾选模式后显示，日常模式下整行隐藏（窗口高度不变）
        _numCoverCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(64),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.CoverCopies, 1, 999),
            Margin = new Padding(0, 0, 6, 0),
        };
        _numCoverCopies.MouseWheel += OnCopiesWheel;

        _numContentCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(64),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.ContentCopies, 1, 999),
            Margin = new Padding(0, 0, 6, 0),
        };
        _numContentCopies.MouseWheel += OnCopiesWheel;

        _coverRow = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 7,
            RowCount = 1,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 0, 0),
            Visible = false,
        };
        for (var i = 0; i < 7; i++) _coverRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _coverRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var lblCover = NewLabel("封皮");
        lblCover.Anchor = AnchorStyles.Left;
        lblCover.Margin = new Padding(0, 0, 6, 0);

        var lblCoverUnit = NewLabel("份");
        lblCoverUnit.Anchor = AnchorStyles.Left;
        lblCoverUnit.Margin = new Padding(0, 0, 14, 0);

        var lblContent = NewLabel("内容");
        lblContent.Anchor = AnchorStyles.Left;
        lblContent.Margin = new Padding(0, 0, 6, 0);

        var lblContentUnit = NewLabel("份");
        lblContentUnit.Anchor = AnchorStyles.Left;
        lblContentUnit.Margin = new Padding(0, 0, 6, 0);

        var lblCoverHint = new Label
        {
            Text = "第 1 页按封皮，其余按内容；请使用单面打印",
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(12, 0, 0, 0),
        };

        _coverRow.Controls.Add(lblCover, 0, 0);
        _coverRow.Controls.Add(_numCoverCopies, 1, 0);
        _coverRow.Controls.Add(lblCoverUnit, 2, 0);
        _coverRow.Controls.Add(lblContent, 3, 0);
        _coverRow.Controls.Add(_numContentCopies, 4, 0);
        _coverRow.Controls.Add(lblContentUnit, 5, 0);
        _coverRow.Controls.Add(lblCoverHint, 6, 0);
        top.Controls.Add(_coverRow, 0, 1);
        top.SetColumnSpan(_coverRow, 2);

        // 新“封皮按页分打”参数行：前 K 页封皮，每页各打 P 份（按页分组），其余内容打 N 份
        _numPageCoverPages = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(64),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.PageCoverPages, 1, 999),
            Margin = new Padding(0, 0, 6, 0),
        };
        _numPageCoverPages.MouseWheel += OnCopiesWheel;
        _numPageCoverPages.ValueChanged += (_, _) => UpdatePageCoverHint();

        _numPageCoverCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(64),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.PageCoverCopies, 1, 999),
            Margin = new Padding(0, 0, 6, 0),
        };
        _numPageCoverCopies.MouseWheel += OnCopiesWheel;

        _numPageContentCopies = new NumericUpDown
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(64),
            Minimum = 1,
            Maximum = 999,
            Increment = 1,
            Value = Math.Clamp(_cfg.PageContentCopies, 1, 999),
            Margin = new Padding(0, 0, 6, 0),
        };
        _numPageContentCopies.MouseWheel += OnCopiesWheel;

        _pageCoverRow = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 10,
            RowCount = 1,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 0, 0),
            Visible = false,
        };
        for (var i = 0; i < 10; i++) _pageCoverRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _pageCoverRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var lblPageCoverPages = NewLabel("封皮页数");
        lblPageCoverPages.Anchor = AnchorStyles.Left;
        lblPageCoverPages.Margin = new Padding(0, 0, 6, 0);

        var lblPageUnit = NewLabel("页");
        lblPageUnit.Anchor = AnchorStyles.Left;
        lblPageUnit.Margin = new Padding(0, 0, 14, 0);

        var lblPageCoverCopies = NewLabel("封皮每页");
        lblPageCoverCopies.Anchor = AnchorStyles.Left;
        lblPageCoverCopies.Margin = new Padding(0, 0, 6, 0);

        var lblPageCoverUnit = NewLabel("份");
        lblPageCoverUnit.Anchor = AnchorStyles.Left;
        lblPageCoverUnit.Margin = new Padding(0, 0, 14, 0);

        var lblPageContent = NewLabel("内容");
        lblPageContent.Anchor = AnchorStyles.Left;
        lblPageContent.Margin = new Padding(0, 0, 6, 0);

        var lblPageContentUnit = NewLabel("份");
        lblPageContentUnit.Anchor = AnchorStyles.Left;
        lblPageContentUnit.Margin = new Padding(0, 0, 6, 0);

        _lblPageCoverHint = new Label
        {
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(12, 0, 0, 0),
        };

        _pageCoverRow.Controls.Add(lblPageCoverPages, 0, 0);
        _pageCoverRow.Controls.Add(_numPageCoverPages, 1, 0);
        _pageCoverRow.Controls.Add(lblPageUnit, 2, 0);
        _pageCoverRow.Controls.Add(lblPageCoverCopies, 3, 0);
        _pageCoverRow.Controls.Add(_numPageCoverCopies, 4, 0);
        _pageCoverRow.Controls.Add(lblPageCoverUnit, 5, 0);
        _pageCoverRow.Controls.Add(lblPageContent, 6, 0);
        _pageCoverRow.Controls.Add(_numPageContentCopies, 7, 0);
        _pageCoverRow.Controls.Add(lblPageContentUnit, 8, 0);
        _pageCoverRow.Controls.Add(_lblPageCoverHint, 9, 0);
        top.Controls.Add(_pageCoverRow, 0, 2);
        top.SetColumnSpan(_pageCoverRow, 2);

        _cboMode.SelectedIndexChanged += (_, _) =>
        {
            ApplyModeUi(log: true);
            // 切换即保存：即使随后异常退出/被杀，下次启动仍能沿用该模式；模式参数在关闭时统一保存
            _cfg.PrintMode = _cboMode.SelectedIndex;
            _cfg.Save();
        };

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
        _list.Columns.Add("页数", 64, HorizontalAlignment.Right);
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
        _list.DragEnter += OnDragEnter;
        _list.DragLeave += (_, _) => ResetDropHighlight();
        _list.DragDrop += OnDragDrop;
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
        _lblEmpty = new Label
        {
            Text = "把 docx 文件 / 文件夹拖到这里\r\n\r\n（也可以双击这里选择文件）",
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.Gray,
            BackColor = Color.White,
            AllowDrop = true,
        };
        _lblEmpty.DoubleClick += (_, _) => AddFilesDialog();
        _lblEmpty.DragEnter += OnDragEnter;
        _lblEmpty.DragLeave += (_, _) => ResetDropHighlight();
        _lblEmpty.DragDrop += OnDragDrop;

        var listHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(6, 6, 6, 0), BackColor = SystemColors.Control };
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
            Font = new Font("Consolas", 9F),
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
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
        };
        logPanel.Controls.Add(_log);
        logPanel.Controls.Add(_logHeader);

        var logHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(6, 0, 6, 6), BackColor = SystemColors.Control };
        logHost.Controls.Add(logPanel);

        _split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Horizontal,
            SplitterWidth = Sc(6),
            Panel1MinSize = Sc(60),
            Panel2MinSize = Sc(86),
            BackColor = Color.FromArgb(0xE1, 0xE5, 0xEA),   // 分隔条看得见，才知道能拖
        };
        _split.Panel1.Controls.Add(listHost);
        _split.Panel1.BackColor = SystemColors.Control;
        _split.Panel2.Controls.Add(logHost);
        _split.Panel2.BackColor = SystemColors.Control;

        // ---------- 底部：左边进度，右下角两个操作按钮（经典对话框习惯） ----------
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

        // 进度条/文件数也用两列表格：和按钮行共用同一条垂直中线
        var bottomLeft = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Anchor = AnchorStyles.Left,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        bottomLeft.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottomLeft.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottomLeft.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        _bar = new ProgressBar
        {
            Anchor = AnchorStyles.Left,
            Width = Sc(200),
            Height = Sc(14),
            Margin = new Padding(0, 0, 8, 0),
        };
        _lblProgress = new Label
        {
            Anchor = AnchorStyles.Left,
            AutoSize = true,
            Text = "0 个文件",
            Margin = new Padding(0),
        };

        bottomLeft.Controls.Add(_bar, 0, 0);
        bottomLeft.Controls.Add(_lblProgress, 1, 0);

        // 更新状态 / 关于 / 设置 / 日志目录 / 清空打印队列：同一条垂直中线。
        // 更新状态固定在「关于」左边并预留固定宽度：文字变化时只在自己的区域里省略/提示，
        // 不会推动「关于」及其它按钮（否则 关于 会随“正在下载/已就绪”长短来回跳）。
        var bottomRight = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Anchor = AnchorStyles.Right,
            ColumnCount = 5,
            RowCount = 1,
            Margin = new Padding(8, 0, 0, 0),
        };
        for (var i = 0; i < 5; i++) bottomRight.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottomRight.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // 始终可见，兼作手动“检查更新”的入口；固定宽度保证右侧按钮不跳动
        _lblUpdateStatus = new Label
        {
            Anchor = AnchorStyles.Left,
            AutoSize = false,
            Width = Sc(220),
            Height = Sc(24),
            TextAlign = ContentAlignment.MiddleRight,
            AutoEllipsis = true,
            Text = "检查更新",
            ForeColor = UpdateAccent,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 8, 0),
        };
        _lblUpdateStatus.Click += (_, _) => OpenUpdateDialog();
        _updateTip = new ToolTip();
        _updateTip.SetToolTip(_lblUpdateStatus, "检查更新");

        _btnAbout = NewButton("关于");
        _btnAbout.Click += (_, _) =>
        {
            using var dlg = new AboutForm();
            dlg.ShowDialog(this);
            if (dlg.CheckUpdateRequested) OpenUpdateDialog();
        };

        var skipMenu = new ContextMenuStrip();
        skipMenu.Items.Add("检查更新", null, (_, _) => { _ = CheckForUpdatesAsync(manual: true); });
        skipMenu.Items.Add(new ToolStripSeparator());
        skipMenu.Items.Add("跳过此版本", null, (_, _) =>
        {
            if (_lblUpdateStatus.Tag is not UpdateInfo info) return;
            _cfg.SkippedVersion = info.Version.ToString();
            _cfg.Save();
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

        _btnSettings = NewButton("设置");
        _btnSettings.Click += (_, _) => OpenSettings();

        _btnLogDir = NewButton("日志目录");
        _btnLogDir.Click += (_, _) => OpenLogDirectory();

        _btnPurge = NewButton("清空打印队列");
        _btnPurge.Click += (_, _) => PurgeQueue();
        _btnPurge.Margin = new Padding(0);

        bottomRight.Controls.Add(_lblUpdateStatus, 0, 0);
        bottomRight.Controls.Add(_btnAbout, 1, 0);
        bottomRight.Controls.Add(_btnSettings, 2, 0);
        bottomRight.Controls.Add(_btnLogDir, 3, 0);
        bottomRight.Controls.Add(_btnPurge, 4, 0);

        bottom.Controls.Add(bottomLeft, 0, 0);
        bottom.Controls.Add(bottomRight, 1, 0);

        // 先加 Fill，再加 Top/Bottom：WinForms 按反向 z-order 停靠，Fill 最后取剩余空间
        Controls.Add(_split);
        Controls.Add(bottom);
        Controls.Add(top);

        BuildContextMenu();

        UpdatePageCoverHint();
        ApplyModeUi(log: false);
        UpdateCounters();
        FormClosing += OnFormClosing;
        KeyDown += OnShortcut;

        ResumeLayout(true);
    }

    /// <summary>切换日常/封面模式时，只切换顶部参数区，不清空列表、不改状态。</summary>
    private void ApplyModeUi(bool log)
    {
        var mode = _cboMode.SelectedIndex;
        var daily = mode <= 0;
        var oldCover = mode == 1;
        var pageCover = mode == 2;

        _lblCopies.Visible = daily;
        _numCopies.Visible = daily;
        _copiesSpacer.Visible = !daily;
        _coverRow.Visible = oldCover;
        _pageCoverRow.Visible = pageCover;

        if (!log || _log is null) return;
        if (oldCover)
            Log($"切换为封面/内容分打：封皮 {(int)_numCoverCopies.Value} 份、内容 {(int)_numContentCopies.Value} 份。");
        else if (pageCover)
            Log($"切换为封皮按页分打：前 {(int)_numPageCoverPages.Value} 页封皮，每页 {(int)_numPageCoverCopies.Value} 份，内容 {(int)_numPageContentCopies.Value} 份。");
        else
            Log("切换为日常打印。");
    }

    private void UpdatePageCoverHint()
    {
        if (_lblPageCoverHint is null) return;
        _lblPageCoverHint.Text =
            $"前 {(int)_numPageCoverPages.Value} 页为封皮，每页按页分组；其余为内容；请使用单面打印";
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

        var pages = Math.Max(Sc(38), new[] { "页数", "9999" }.Max(Measure));
        var status = Math.Max(Sc(58), new[] { "状态", "待打印", "打印中…", "完成", "失败", "已取消" }.Max(Measure));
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
        menu.Items.Add("打印选中(&P)", null, (_, _) => PrintSelectedOnly());
        menu.Items.Add("移除选中(&R)", null, (_, _) => RemoveSelected());
        menu.Items.Add("打开文档(&D)", null, (_, _) => OpenSelectedFile());
        menu.Items.Add("打开所在文件夹(&O)", null, (_, _) => OpenContainingFolder());
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("添加文件(&A)…", null, (_, _) => AddFilesDialog());
        menu.Items.Add("清空列表(&C)", null, (_, _) => ClearList());
        menu.Opening += (_, _) =>
        {
            var hasSelection = _list.SelectedItems.Count > 0;
            foreach (ToolStripItem item in menu.Items)
            {
                if (item is ToolStripSeparator) continue;
                var text = item.Text ?? string.Empty;
                if (text.StartsWith("添加") || text.StartsWith("清空")) item.Enabled = !_running;
                else item.Enabled = !_running && hasSelection;
            }
        };
        _list.ContextMenuStrip = menu;
    }

    private void OnShortcut(object? sender, KeyEventArgs e)
    {
        if (e.Control && e.KeyCode == Keys.O) { AddFilesDialog(); e.Handled = true; }
        else if (e.Control && e.KeyCode == Keys.Enter) { _btnStart.PerformClick(); e.Handled = true; }
        else if (e.KeyCode == Keys.F5) { if (!_running) LoadPrinters(); e.Handled = true; }
    }

    // ------------------------------------------------------------------ 打印机

    private void LoadPrinters()
    {
        var printers = Spooler.ListPrinters();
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

        // 端口/在线状态要问驱动，网络打印机会慢几百毫秒 —— 放后台，绝不阻塞 UI
        Task.Run(() =>
        {
            foreach (var p in printers)
            {
                try { p.RefreshDetails(); } catch { }
            }
            PostToUi(RefreshPrinterLabels);
        });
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
                if (seq == _statusSeq) SetDeviceStatus("—", SystemColors.GrayText, "未选择打印机。");
            });
            return;
        }

        if (_running)
        {
            PostToUi(() =>
            {
                if (seq == _statusSeq) SetDeviceStatus("打印中", Color.FromArgb(0, 80, 170), "本机正在批量打印；打印结束后会自动刷新设备状态。");
            });
            return;
        }

        if (showProgress)
        {
            PostToUi(() =>
            {
                if (seq == _statusSeq) SetDeviceStatus("检测中…", SystemColors.GrayText, $"正在探测「{printer.Name}」…");
            });
        }

        try
        {
            var snapshot = await PrinterStatusProbe.ProbeAsync(printer, cts.Token).ConfigureAwait(false);
            if (cts.IsCancellationRequested) return;
            PostToUi(() =>
            {
                if (seq != _statusSeq || Selected?.Name != printer.Name) return;
                SetDeviceStatus(snapshot.ShortText, StatusColor(snapshot.ShortText), snapshot.Tooltip);
            });
        }
        catch (OperationCanceledException) { }
        catch
        {
            PostToUi(() =>
            {
                if (seq == _statusSeq && Selected?.Name == printer.Name)
                    SetDeviceStatus("未知", SystemColors.GrayText, $"设备状态探测失败：{printer.Name}");
            });
        }
    }

    private void SetDeviceStatus(string shortText, Color color, string tooltip)
    {
        _lblDeviceStatus.Text = $"设备：{shortText}";
        _lblDeviceStatus.ForeColor = color;
        _deviceTip?.SetToolTip(_lblDeviceStatus, tooltip + "\r\n点击可重新探测");
    }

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
        // 列表内部拖动行：只接受移动
        if (e.Data?.GetDataPresent(RowDragFormat) == true)
        {
            e.Effect = _running ? DragDropEffects.None : DragDropEffects.Move;
            return;
        }

        var ok = e.Data?.GetDataPresent(DataFormats.FileDrop) == true && !_running;
        e.Effect = ok ? DragDropEffects.Copy : DragDropEffects.None;
        if (!ok) return;

        var highlight = Color.FromArgb(226, 240, 255);
        _list.BackColor = highlight;
        if (_lblEmpty.Visible) _lblEmpty.BackColor = highlight;
    }

    private void ResetDropHighlight()
    {
        _list.BackColor = Color.White;
        _lblEmpty.BackColor = Color.White;
    }

    private void OnDragDrop(object? sender, DragEventArgs e)
    {
        ResetDropHighlight();

        if (e.Data?.GetDataPresent(RowDragFormat) == true)
        {
            if (!_running) ReorderFromDrop(e);
            return;
        }

        if (_running) { Log("打印中，先停止再添加文件。"); return; }
        if (e.Data?.GetData(DataFormats.FileDrop) is not string[] paths) return;
        AddPaths(paths);
    }

    private void OnItemDrag(object? sender, ItemDragEventArgs e)
    {
        if (_running) return;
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
        Log("已调整顺序。");
    }

    private int _sortColumn = -1;
    private bool _sortAscending = true;

    /// <summary>点击列标题排序：再点一次切换升序/降序（目前只对「文件名」列生效）。</summary>
    private void OnColumnClick(object? sender, ColumnClickEventArgs e)
    {
        if (_running) { Log("打印中，不能排序。"); return; }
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
    }
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    private static extern int StrCmpLogicalW(string x, string y);

    private void AddFilesDialog()
    {
        if (_running) { Log("打印中，先停止再添加文件。"); return; }
        using var dlg = new OpenFileDialog
        {
            Multiselect = true,
            Filter = "Word 文档 (*.docx;*.doc)|*.docx;*.doc|所有文件 (*.*)|*.*",
            Title = "选择要打印的文档",
        };
        if (dlg.ShowDialog(this) == DialogResult.OK) AddPaths(dlg.FileNames);
    }

    private void AddPaths(IEnumerable<string> paths)
    {
        var added = 0;
        var skipped = 0;

        _list.BeginUpdate();
        try
        {
            foreach (var p in paths)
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
                        var ext = Path.GetExtension(f);
                        if (!ext.Equals(".docx", StringComparison.OrdinalIgnoreCase) &&
                            !ext.Equals(".doc", StringComparison.OrdinalIgnoreCase)) { skipped++; continue; }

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
        if (added > 0) Log($"添加 {added} 个文件" + (skipped > 0 ? $"（跳过 {skipped} 个非 docx）" : string.Empty));
        else if (skipped > 0) Log("[提示] 没找到 docx/doc 文件。");
    }

    private void RemoveSelected()
    {
        if (_running) { Log("打印中，先停止再改列表。"); return; }
        if (_list.SelectedItems.Count == 0) return;

        foreach (ListViewItem item in _list.SelectedItems.Cast<ListViewItem>().ToList())
        {
            _map.Remove((string)item.Tag!);
            _list.Items.Remove(item);
        }
        UpdateCounters();
    }

    private void ClearList()
    {
        if (_running) { Log("打印中，先停止再清空列表。"); return; }
        if (_list.Items.Count == 0) return;

        var count = _list.Items.Count;
        _list.Items.Clear();
        _map.Clear();
        UpdateCounters();
        Log($"已清空列表（{count} 个文件）。");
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
            else await Task.Delay(TimeSpan.FromSeconds(3)).ConfigureAwait(true);

            _updateCheckFailed = false;
            var result = await UpdateService.CheckAsync(CancellationToken.None).ConfigureAwait(false);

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
                _cfg.Save();
            }

            var isNew = _pendingUpdate is null || _pendingUpdate.Tag != info.Tag;
            if (_pendingZip is not null && _pendingUpdate is not null && _pendingUpdate.Tag != info.Tag)
            {
                // 手动查到了更新版本，旧版待安装包作废
                var oldDir = Path.GetDirectoryName(_pendingZip);
                if (!string.IsNullOrEmpty(oldDir)) TryDeleteDir(oldDir);
                _pendingZip = null;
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

            await DownloadUpdateAsync(info).ConfigureAwait(false);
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

            var ok = await UpdateService.DownloadAsync(info.AssetUrl!, file, progress, cts.Token).ConfigureAwait(false);
            if (!IsCurrentUpdate(info))
            {
                // 下载期间用户已点“跳过此版本”
                TryDeleteDir(tempRoot);
                return;
            }
            if (!ok)
            {
                TryDeleteDir(tempRoot);
                SetDownloadFailed(info, $"{info.Tag} 下载失败，点此重试", SystemColors.GrayText);
                return;
            }

            PostToUi(() => SetUpdateStatus($"正在校验 {info.Tag}…", SystemColors.GrayText));
            var verified = await UpdateService.VerifyAsync(file, info.AssetName, info.SumsUrl, cts.Token)
                .ConfigureAwait(false);
            if (!IsCurrentUpdate(info))
            {
                TryDeleteDir(tempRoot);
                return;
            }
            if (verified == false)
            {
                TryDeleteDir(tempRoot);
                SetDownloadFailed(info, $"{info.Tag} 校验失败，点此重试", Color.Firebrick);
                return;
            }

            _pendingZip = file;
            PostToUi(() =>
            {
                if (!IsCurrentUpdate(info))
                {
                    _pendingZip = null;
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
            using (dlg = new UpdateForm(info, _pendingZip, _running))
            {
                dlg.ShowDialog(this);

                if (dlg.Skipped)
                {
                    _cfg.SkippedVersion = info.Version.ToString();
                    _cfg.Save();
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
                SetUpdateStatus($"发现新版本 {info.Tag}，点此查看", UpdateAccent, clickable: true);
            }
        }
        finally
        {
            _updateDialogOpen = false;
        }
    }

    private void OpenSettings()
    {
        using var dlg = new SettingsForm(_cfg);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        _cfg.TimeoutSec = dlg.TimeoutSec;
        _cfg.HangSeconds = dlg.HangSeconds;
        _cfg.LogRetentionDays = dlg.LogRetentionDays;
        _cfg.AutoCheckUpdate = dlg.AutoCheckUpdate;
        _cfg.AutoInstallUpdate = dlg.AutoInstallUpdate;
        _cfg.Save();
        CleanupOldLogs();

        var autoDownload = _cfg.AutoCheckUpdate && _cfg.AutoInstallUpdate;
        Log($"设置已保存：队列超时 {_cfg.TimeoutSec}s，卡死判定 {_cfg.HangSeconds}s，" +
            $"日志保留 {(_cfg.LogRetentionDays == 0 ? "永久" : _cfg.LogRetentionDays + " 天")}，" +
            $"检查更新 {(_cfg.AutoCheckUpdate ? "开" : "关")}，自动下载 {(autoDownload ? "开" : "关")}。");
    }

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
            MessageBox.Show("无法打开该文档：\r\n" + ex.Message, "打开失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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

    private void UpdateCounters()
    {
        if (!_running)
        {
            _bar.Value = 0;
            _bar.Maximum = Math.Max(1, _list.Items.Count);
        }

        var hasItems = _list.Items.Count > 0;
        _lblProgress.Text = $"{_list.Items.Count} 个文件";
        _lblEmpty.Visible = !hasItems;

        // 空列表时这几个按钮点不动才对
        if (!_running)
        {
            _btnStart.Enabled = hasItems;
            _btnClear.Enabled = hasItems;
        }
    }

    private void SetRunningUi(bool running)
    {
        _running = running;
        _btnStart.Enabled = !running;
        _btnStop.Enabled = running;
        _btnClear.Enabled = !running;
        _cboPrinter.Enabled = !running;
        _numCopies.Enabled = !running;
        _cboMode.Enabled = !running;
        _numCoverCopies.Enabled = !running;
        _numContentCopies.Enabled = !running;
        _numPageCoverPages.Enabled = !running;
        _numPageCoverCopies.Enabled = !running;
        _numPageContentCopies.Enabled = !running;
        _btnRefresh.Enabled = !running;
        _btnPurge.Enabled = !running;

        if (running)
        {
            // 打印期间不做 PJL 探测（9100 是打印通道），只显示“本机打印中”；结束后刷新真实状态
            _statusCts?.Cancel();
            _statusSeq++;
            SetDeviceStatus("打印中", Color.FromArgb(0, 80, 170), "本机正在批量打印；打印结束后会自动刷新设备状态。");
        }
    }

    // ------------------------------------------------------------------ 打印

    private async Task StartPrintingAsync(IReadOnlyList<ListViewItem>? subset)
    {
        if (_running) return;

        var items = subset is { Count: > 0 }
            ? subset.ToList()
            : _list.Items.Cast<ListViewItem>().ToList();
        if (items.Count == 0) { MessageBox.Show("列表是空的，先把 docx 拖进来。", "提示"); return; }

        var printer = Selected;
        if (printer is null) { MessageBox.Show("没有选中打印机。", "提示"); return; }

        PrintRule? rule = null;
        var mode = _cboMode.SelectedIndex;
        if (mode == 1)
        {
            var cover = (int)_numCoverCopies.Value;
            var content = (int)_numContentCopies.Value;
            if (cover < content)
            {
                MessageBox.Show($"封皮份数（{cover}）不能小于内容份数（{content}）。", "打印方案",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            rule = PrintRule.Cover(cover, content);
        }
        else if (mode == 2)
        {
            rule = PrintRule.PageGrouped(
                (int)_numPageCoverPages.Value,
                (int)_numPageCoverCopies.Value,
                (int)_numPageContentCopies.Value);
        }

        if (printer.IsOffline &&
            MessageBox.Show($"打印机「{printer.Name}」当前显示为离线，作业会堆在队列里。\r\n仍然继续？",
                "打印机离线", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;

        if (printer.NeedsInteraction &&
            MessageBox.Show($"「{printer.Name}」会弹另存为对话框，批量打印会一直等（每份最多 {_cfg.TimeoutSec}s）。\r\n" +
                            "建议改用真实打印机或 priPrinter 这类虚拟打印机。\r\n仍然继续？",
                "需要交互的打印机", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;

        foreach (var item in items)
        {
            item.SubItems[1].Text = "—";
            item.SubItems[2].Text = "待打印";
            item.SubItems[3].Text = "—";
            item.ToolTipText = (string)item.Tag!;
            item.ForeColor = SystemColors.ControlText;
        }

        var tasks = items.Select(i => new PrintTask(i.Index, (string)i.Tag!, rule)).ToList();
        var opt = new PrintOptions(printer.Name, printer.Port, (int)_numCopies.Value, string.Empty, _cfg.TimeoutSec, _cfg.HangSeconds);

        _counted.Clear();
        _runTotal = tasks.Count;
        _runDone = 0;
        _runRule = rule;
        _bar.Maximum = Math.Max(1, _runTotal);
        _bar.Value = 0;
        _lblProgress.Text = $"0 / {_runTotal}";

        _cts = new CancellationTokenSource();
        SetRunningUi(true);
        // 去掉列表的选中态和虚线焦点框，并让焦点落到"停止"上，打印时界面更干净
        _list.SelectedItems.Clear();
        _btnStop.Focus();
        if (rule is { Mode: PrintMode.PageGroupedCover })
            Log($"开始打印 {tasks.Count} 份 → {printer.Name}（封皮按页分打：前 {rule.CoverPages} 页封皮，每页 {rule.CoverCopies} 份，内容 {rule.ContentCopies} 份）");
        else if (rule is { SplitCover: true })
            Log($"开始打印 {tasks.Count} 份 → {printer.Name}（封面/内容：封皮 {rule.CoverCopies} 份、内容 {rule.ContentCopies} 份）");
        else
            Log($"开始打印 {tasks.Count} 份 → {printer.Name}（份数 {(int)_numCopies.Value}）");

        var progress = new Progress<JobUpdate>(OnJobUpdate);
        try
        {
            _engineTask = PrintEngine.RunAsync(tasks, opt, progress, _cts.Token);
            var summary = await _engineTask;

            Log($"[完成] 成功 {summary.Ok}，失败 {summary.Failed}，跳过 {summary.Skipped}，用时 {summary.Elapsed.TotalSeconds:F1}s");
            if (summary.Failed > 0)
                MessageBox.Show($"有 {summary.Failed} 份失败，详情见日志。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            Log("[错误] " + ex.Message);
            MessageBox.Show(ex.Message, "打印失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
            _btnStart.Enabled = hasItems;
            _btnClear.Enabled = hasItems;
            if (_runTotal > 0)
            {
                _bar.Maximum = Math.Max(1, _runTotal);
                _bar.Value = Math.Min(_runTotal, _runDone);
                _lblProgress.Text = $"{_runDone} / {_runTotal}";
            }
        }
    }

    private void PrintSelectedOnly()
    {
        if (_running) return;
        if (_list.SelectedItems.Count == 0) { Log("先选中要打印的行（Ctrl/Shift 可多选）。"); return; }
        _ = StartPrintingAsync(_list.SelectedItems.Cast<ListViewItem>().ToList());
    }

    private void OnJobUpdate(JobUpdate u)
    {
        if (u.Index < 0 || u.Index >= _list.Items.Count) return;
        var item = _list.Items[u.Index];
        var path = (string)item.Tag!;
        var logText = u.Message;

        if (u.PageCount > 0) item.SubItems[1].Text = u.PageCount.ToString();
        if (u.Elapsed > TimeSpan.Zero) item.SubItems[3].Text = $"{u.Elapsed.TotalSeconds:F1}s";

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
                var planNote = CoverPlanNote(u.PageCount);
                if (planNote is not null)
                {
                    item.ToolTipText = path + "\r\n" + planNote +
                                       (string.IsNullOrEmpty(u.Message) ? string.Empty : "\r\n⚠ " + u.Message);
                    logText = "完成（" + planNote + "）" + (string.IsNullOrEmpty(u.Message) ? string.Empty : "；" + u.Message);
                }
                else if (!string.IsNullOrEmpty(u.Message))
                {
                    item.ToolTipText = path + "\r\n⚠ " + u.Message;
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
            Log($"[{u.Index + 1}] {Path.GetFileName(path)}：{logText}");

        if ((u.State is JobState.Done or JobState.Failed or JobState.Skipped) && _counted.Add(u.Index))
        {
            _runDone++;
            _bar.Value = Math.Min(_bar.Maximum, _runDone);
            _lblProgress.Text = $"{_runDone} / {_runTotal}";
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

    // ------------------------------------------------------------------ 窗口

    private void RestoreWindow()
    {
        if (_cfg.X != int.MinValue && _cfg.Y != int.MinValue)
        {
            var bounds = new Rectangle(_cfg.X, _cfg.Y, _cfg.Width, _cfg.Height);
            if (Screen.AllScreens.Any(s => s.WorkingArea.IntersectsWith(bounds)))
            {
                Location = new Point(_cfg.X, _cfg.Y);
                Size = new Size(Math.Max(MinimumSize.Width, _cfg.Width), Math.Max(MinimumSize.Height, _cfg.Height));
            }
            else
            {
                StartPosition = FormStartPosition.CenterScreen;
            }
        }
        else
        {
            StartPosition = FormStartPosition.CenterScreen;
        }

        if (_cfg.Maximized) WindowState = FormWindowState.Maximized;

        // SplitterDistance 必须等尺寸确定后再设，否则会抛异常
        Load += (_, _) =>
        {
            // 日志标题行与列表原生表头等高（主题/DPI 不同时以实际表头为准）
            var headerHeight = GetListHeaderHeight();
            if (_logHeader.Height != headerHeight) _logHeader.Height = headerHeight;
            LayoutColumns();
            var max = _split.Height - _split.Panel2MinSize - _split.SplitterWidth;
            if (max > _split.Panel1MinSize)
            {
                var wanted = _cfg.LogHeight > 0
                    ? _split.Height - _cfg.LogHeight - _split.SplitterWidth
                    : _split.Height / 2;
                _split.SplitterDistance = Math.Clamp(wanted, _split.Panel1MinSize, max);
            }
        };
    }

    private async void OnFormClosing(object? sender, FormClosingEventArgs e)
    {
        if (_allowClose) { SaveSettings(); return; }

        if (_running)
        {
            if (MessageBox.Show($"正在打印（{_runDone}/{_runTotal}）。退出会中断后面的文件，当前这份仍会送出。\r\n确定退出？",
                    "还在打印", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                e.Cancel = true;
                return;
            }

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
        _cfg.Printer = Selected?.Name ?? _cfg.Printer;
        _cfg.PrintMode = _cboMode.SelectedIndex;
        _cfg.Copies = (int)_numCopies.Value;
        _cfg.CoverCopies = (int)_numCoverCopies.Value;
        _cfg.ContentCopies = (int)_numContentCopies.Value;
        _cfg.PageCoverPages = (int)_numPageCoverPages.Value;
        _cfg.PageCoverCopies = (int)_numPageCoverCopies.Value;
        _cfg.PageContentCopies = (int)_numPageContentCopies.Value;
        if (WindowState != FormWindowState.Minimized)
            _cfg.Maximized = WindowState == FormWindowState.Maximized;

        if (WindowState == FormWindowState.Normal)
        {
            _cfg.Width = Width;
            _cfg.Height = Height;
            _cfg.X = Location.X;
            _cfg.Y = Location.Y;
        }

        if (!_split.Panel2Collapsed && _split.Height > 0)
            _cfg.LogHeight = _split.Height - _split.SplitterDistance - _split.SplitterWidth;

        _cfg.Save();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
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

        try
        {
            var dir = Path.Combine(AppSettings.DataDir, "logs");
            Directory.CreateDirectory(dir);
            File.AppendAllText(Path.Combine(dir, $"{DateTime.Now:yyyyMMdd}.log"), line + Environment.NewLine);
        }
        catch { /* 日志写不进去不影响打印 */ }
    }
}

























