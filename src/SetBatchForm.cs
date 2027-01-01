using System.Text;

namespace DocxPrint;

public enum SetBatchSource
{
    CurrentList,
    Folder,
    Custom,
}

/// <summary>
/// 成套打印工作台（清单与开始）：来源可以是主窗口“当前列表”（单套）或“按文件夹生成”（批量多组）。
/// 流程是清单优先：若没有选过方案，选文件夹后直接按自动规则生成草稿，用户核对后再决定是否保存为方案。
/// 一组只显示一张文件清单（打勾=打印，未勾选灰显排下方）；打印在 SetBatchProgressForm 进度看板中进行。
/// </summary>
public sealed class SetBatchForm : Form
{
    private static readonly Color GreenText = Color.FromArgb(0, 110, 60);
    private static readonly Color AmberText = Color.FromArgb(146, 64, 14);
    private static readonly Color RedText = Color.Firebrick;
    private static readonly Color BorderSoft = Color.FromArgb(0xC2, 0xC9, 0xD2);
    private static readonly Color ToggleCheckedBack = Color.FromArgb(226, 240, 255);
    private static readonly Color ToggleCheckedBorder = Color.FromArgb(0, 84, 166);
    private static readonly Color ToggleCheckedText = Color.FromArgb(0, 60, 120);
    private static readonly Color GridHeaderBack = Color.FromArgb(0xF3, 0xF5, 0xF7);
    private static readonly Color RowSelectBack = Color.FromArgb(226, 240, 255);

    private readonly SetSchemeStore _store;
    private readonly IReadOnlyList<string> _currentPaths;
    private readonly IReadOnlyList<string> _currentRanges;
    private readonly IReadOnlyList<string> _initialFolders;
    private readonly IReadOnlyList<string> _initialFiles;
    private readonly ToolTip _tip = new();
    private ContextMenuStrip? _schemeMenu;
    private readonly Dictionary<string, bool> _fileExistsCache = new(StringComparer.OrdinalIgnoreCase);
    private string? _groupTooltipPath;

    private readonly RadioButton _rbCurrentList;
    private readonly RadioButton _rbFolder;
    private readonly Label _lblFolder;
    private readonly Label _lblRoot;
    private readonly Button _btnBrowse;
    private readonly Button _btnScheme;
    private readonly Label _lblCopiesAll;
    private readonly NumericUpDown _numCopiesAll;
    private readonly Label _lblCopiesAllUnit;
    private readonly Label _lblGroupCopies;
    private readonly NumericUpDown _numCopiesGroup;
    private readonly Label _lblSourceNotice;
    private readonly Label _lblGroupsHeader;
    private readonly ListBox _groupList;
    private readonly Label _lblGroupHint;
    private readonly Label _lblGroupTitle;
    private readonly Label _lblAttention;
    private readonly DataGridView _gridItems;
    private readonly Button _btnItemUp;
    private readonly Button _btnItemDown;
    private readonly Button _btnApplyRangeKind;
    private readonly Button _btnIgnorePending;
    private readonly Button _btnAddFolder;
    private readonly Button _btnNewGroup;
    private readonly Button _btnGroupUp;
    private readonly Button _btnGroupDown;
    private readonly Button _btnDeleteGroup;
    private readonly Button _btnAddFiles;
    private readonly Button _btnDeleteItem;
    private readonly Label _lblItemHint;
    private readonly Label _lblSummary;
    private readonly Button _btnStart;
    private readonly Panel _emptyPanel;
    private readonly Label _lblEmptyTitle;
    private readonly Label _lblEmptyBody;

    private List<SetScheme> _library = new();
    private SetScheme _activeScheme = SetBatchPlanner.CreateAutoScheme();
    private string? _activeSchemeName;
    private string _folderRoot;
    private SetBatchSource _source;
    private SetBatchDraft? _draft;
    private string? _scanError;
    private string? _loadWarning;
    private int _selectedGroupIndex = -1;
    private bool _initializing = true;
    private bool _updatingGroups;
    private bool _updatingItems;
    private bool _updatingCopies;
    private bool _checkedChangePending;
    private bool _draftDirty;
    private bool _allowClose;

    public SetBatchPlan? Plan { get; private set; }
    public SetBatchSource Source => _source;

    public SetBatchForm(
        IReadOnlyList<string>? currentPaths = null,
        IReadOnlyList<string>? currentRanges = null,
        int currentCopies = 1,
        string? initialFolder = null,
        bool preferFolder = false,
        SetSchemeStore? store = null,
        IReadOnlyList<string>? initialFolders = null,
        IReadOnlyList<string>? initialFiles = null)
    {
        _store = store ?? new SetSchemeStore();
        _currentPaths = currentPaths?.ToList() ?? new List<string>();
        _currentRanges = currentRanges?.ToList() ?? new List<string>();
        _folderRoot = initialFolder ?? string.Empty;
        var dropped = (initialFolders?.Count ?? 0) + (initialFiles?.Count ?? 0) > 0;
        _source = dropped ? SetBatchSource.Custom
            : preferFolder || _currentPaths.Count == 0 ? SetBatchSource.Folder
            : SetBatchSource.CurrentList;

        Text = "成套打印 · 清单";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimizeBox = false;
        MaximizeBox = true;
        ShowInTaskbar = false;
        UiFormFit.Configure(this, new Size(1040, 640), new Size(900, 560));
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        Button FitButton(string text, int minWidth = 0)
        {
            var width = Math.Max(minWidth, TextRenderer.MeasureText(text, Font).Width + 24);
            return new Button
            {
                Text = text,
                AutoSize = false,
                Size = new Size(width, 28),
                Margin = new Padding(0, 0, 6, 0),
                TextAlign = ContentAlignment.MiddleCenter,
            };
        }
        _initialFolders = initialFolders?.ToList() ?? new List<string>();
        _initialFiles = initialFiles?.ToList() ?? new List<string>();

        // ---------- 顶部：来源 / 方案 / 文件夹 / 套数 ----------
        var sourceFontWidth = Font;
        RadioButton SourceToggle(string text) => new()
        {
            Text = text,
            Appearance = Appearance.Button,
            FlatStyle = FlatStyle.Flat,
            AutoSize = false,
            Height = 28,
            Width = TextRenderer.MeasureText(text, sourceFontWidth).Width + 28,
            TextAlign = ContentAlignment.MiddleCenter,
            Margin = new Padding(0, 0, 6, 0),
            FlatAppearance = { BorderSize = 1 },
            Cursor = Cursors.Hand,
        };
        _rbCurrentList = SourceToggle($"当前列表（{_currentPaths.Count}）");
        _rbFolder = SourceToggle("按文件夹生成");
        _rbCurrentList.Checked = _source == SetBatchSource.CurrentList;
        _rbFolder.Checked = _source == SetBatchSource.Folder;
        _rbCurrentList.CheckedChanged += (_, _) => { ApplySourceToggleLook(); OnSourceChanged(); };
        _rbFolder.CheckedChanged += (_, _) => { ApplySourceToggleLook(); OnSourceChanged(); };
        var sourceFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0),
        };
        sourceFlow.Controls.Add(_rbCurrentList);
        sourceFlow.Controls.Add(_rbFolder);

        var lblScheme = new Label
        {
            Text = "方案",
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 5, 4, 0),
        };
        _btnScheme = new Button
        {
            Text = SetBatchPlanner.DefaultSchemeName + " ▾",
            AutoSize = false,
            Width = 176,
            Height = 28,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(8, 0, 6, 0),
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.White,
            Margin = new Padding(0),
            FlatAppearance =
            {
                BorderSize = 1,
                BorderColor = BorderSoft,
                MouseOverBackColor = Color.FromArgb(0xF0, 0xF3, 0xF7),
                MouseDownBackColor = Color.FromArgb(0xE2, 0xE8, 0xF0),
            },
            AccessibleName = "成套规则方案菜单",
        };
        _btnScheme.Click += (_, _) => ShowSchemeMenu();
        var schemeFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        schemeFlow.Controls.Add(lblScheme);
        schemeFlow.Controls.Add(_btnScheme);
        var headerRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 8),
        };
        headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        headerRow.Controls.Add(sourceFlow, 0, 0);
        headerRow.Controls.Add(schemeFlow, 2, 0);

        _lblFolder = new Label
        {
            Text = "文件夹",
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 5, 6, 0),
        };
        _lblRoot = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 28,
            AutoEllipsis = true,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White,
            Padding = new Padding(8, 0, 8, 0),
            TextAlign = ContentAlignment.MiddleLeft,
            Margin = new Padding(0),
            Text = "（未选择）",
        };
        _btnBrowse = FitButton("选择文件夹…", 100);
        _btnBrowse.Margin = new Padding(8, 0, 14, 0);
        _btnBrowse.Click += (_, _) => BrowseRoot();
        var folderGroup = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0),
        };
        folderGroup.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        folderGroup.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        folderGroup.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        folderGroup.Controls.Add(_lblFolder, 0, 0);
        folderGroup.Controls.Add(_lblRoot, 1, 0);
        folderGroup.Controls.Add(_btnBrowse, 2, 0);

        _lblCopiesAll = new Label
        {
            Text = "套数",
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 5, 4, 0),
        };
        _numCopiesAll = new NumericUpDown
        {
            Minimum = 1,
            Maximum = SetPrintPlanBuilder.MaxCopies,
            Value = Math.Clamp(currentCopies, 1, SetPrintPlanBuilder.MaxCopies),
            Width = 64,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 2, 4, 0),
            AccessibleName = "套数（应用到全部组）",
        };
        _numCopiesAll.ValueChanged += (_, _) => OnAllCopiesChanged();
        _lblCopiesAllUnit = new Label { Text = "套", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 5, 0, 0) };
        _numCopiesGroup = new NumericUpDown
        {
            Minimum = 1,
            Maximum = SetPrintPlanBuilder.MaxCopies,
            Value = 1,
            Width = 64,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 2, 0, 0),
            AccessibleName = "当前组套数",
        };
        _numCopiesGroup.ValueChanged += (_, _) => OnGroupCopiesChanged();
        _lblSourceNotice = new Label
        {
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            ForeColor = AmberText,
            Margin = new Padding(0, 4, 0, 0),
            Visible = false,
        };
        var copiesFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(12, 0, 0, 0),
        };
        copiesFlow.Controls.Add(_lblCopiesAll);
        copiesFlow.Controls.Add(_numCopiesAll);
        copiesFlow.Controls.Add(_lblCopiesAllUnit);
        var contextRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        contextRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        contextRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        contextRow.Controls.Add(folderGroup, 0, 0);
        contextRow.Controls.Add(copiesFlow, 1, 0);

        var top = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 3,
            Margin = new Padding(0, 0, 0, 8),
        };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.Controls.Add(headerRow, 0, 0);
        top.Controls.Add(contextRow, 0, 1);
        top.Controls.Add(_lblSourceNotice, 0, 2);

        // ---------- 左侧：套组列表（两行卡片：名称 + 状态摘要） ----------
        _lblGroupsHeader = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 24,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(0x2B, 0x36, 0x44),
            Text = "套组（0）",
            Margin = new Padding(0, 0, 0, 6),
        };
        _groupList = new ListBox
        {
            Dock = DockStyle.Fill,
            DrawMode = DrawMode.OwnerDrawFixed,
            ItemHeight = 52,
            IntegralHeight = false,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White,
            Margin = new Padding(0),
            AccessibleName = "套组列表",
        };
        _groupList.DrawItem += DrawGroupRow;
        _groupList.SelectedIndexChanged += (_, _) => OnGroupSelectionChanged();
        _lblGroupHint = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleCenter,
            BackColor = Color.White,
            ForeColor = SystemColors.GrayText,
            Visible = false,
            Text = "还没有套组",
        };
        var groupHost = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
        };
        groupHost.Controls.Add(_groupList);
        groupHost.Controls.Add(_lblGroupHint);
        _lblGroupHint.BringToFront();
        _groupList.MouseMove += (_, e) =>
        {
            var index = _groupList.IndexFromPoint(e.Location);
            var tip = index >= 0 && index < _groupList.Items.Count && _groupList.Items[index] is GroupRow row
                ? row.Directory
                : null;
            if (string.Equals(tip, _groupTooltipPath, StringComparison.Ordinal)) return;
            _groupTooltipPath = tip;
            _tip.SetToolTip(_groupList, tip);
        };
        _groupList.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Delete) { e.Handled = true; DeleteSelectedGroup(); }
        };
        _btnAddFolder = FitButton("添加文件夹…", 102);
        _btnAddFolder.Click += (_, _) => AddFolderDialog();
        _btnNewGroup = FitButton("新建空组", 84);
        _btnNewGroup.Margin = new Padding(0);
        _btnNewGroup.Click += (_, _) => AddEmptyGroup();
        _btnGroupUp = FitButton("上移", 58);
        _btnGroupUp.Click += (_, _) => MoveGroup(-1);
        _btnGroupDown = FitButton("下移", 58);
        _btnGroupDown.Click += (_, _) => MoveGroup(1);
        _btnDeleteGroup = FitButton("删除本组", 82);
        _btnDeleteGroup.Margin = new Padding(0);
        _btnDeleteGroup.Click += (_, _) => DeleteSelectedGroup();
        var groupButtonsTop = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 8, 0, 0),
        };
        groupButtonsTop.Controls.Add(_btnAddFolder);
        groupButtonsTop.Controls.Add(_btnNewGroup);
        var groupButtonsBottom = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 6, 0, 0),
        };
        groupButtonsBottom.Controls.Add(_btnGroupUp);
        groupButtonsBottom.Controls.Add(_btnGroupDown);
        groupButtonsBottom.Controls.Add(_btnDeleteGroup);
        var groupButtons = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0),
        };
        groupButtons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        groupButtons.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        groupButtons.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        groupButtons.Controls.Add(groupButtonsTop, 0, 0);
        groupButtons.Controls.Add(groupButtonsBottom, 0, 1);
        var left = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Margin = new Padding(0, 0, 12, 0),
        };
        left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.Controls.Add(_lblGroupsHeader, 0, 0);
        left.Controls.Add(groupHost, 0, 1);
        left.Controls.Add(groupButtons, 0, 2);

        // ---------- 右侧：当前组的唯一一张文件清单 ----------
        _lblGroupTitle = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 28,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(0x2B, 0x36, 0x44),
            Text = "还没有清单",
            Margin = new Padding(0, 0, 8, 0),
        };
        _lblGroupCopies = new Label
        {
            Text = "本组套数",
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 4, 0),
        };
        var groupHeader = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 6),
        };
        groupHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        groupHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        groupHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        groupHeader.Controls.Add(_lblGroupTitle, 0, 0);
        groupHeader.Controls.Add(_lblGroupCopies, 1, 0);
        groupHeader.Controls.Add(_numCopiesGroup, 2, 0);

        _lblAttention = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 46,
            TextAlign = ContentAlignment.MiddleLeft,
            BackColor = Color.FromArgb(253, 240, 239),
            ForeColor = RedText,
            Padding = new Padding(10, 4, 10, 4),
            Margin = new Padding(0, 0, 0, 6),
            Visible = false,
        };

        _gridItems = new BufferedDataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            ColumnHeadersHeight = 32,
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single,
            GridColor = Color.FromArgb(0xE6, 0xE9, 0xED),
            ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = GridHeaderBack,
                ForeColor = Color.FromArgb(0x3A, 0x45, 0x52),
                SelectionBackColor = GridHeaderBack,
                SelectionForeColor = Color.FromArgb(0x3A, 0x45, 0x52),
                WrapMode = DataGridViewTriState.False,
                Padding = new Padding(4, 0, 4, 0),
            },
            DefaultCellStyle = new DataGridViewCellStyle
            {
                SelectionBackColor = RowSelectBack,
                SelectionForeColor = Color.FromArgb(0x1F, 0x29, 0x33),
                Padding = new Padding(6, 0, 6, 0),
            },
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None,
            RowTemplate = { Height = 40, MinimumHeight = 26 },
            Margin = new Padding(0),
            AccessibleName = "当前组的全部文件",
        };
        _gridItems.Columns.Add(new DataGridViewCheckBoxColumn
        {
            Name = "include",
            HeaderText = "打印",
            FillWeight = 8,
            MinimumWidth = 56,
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "order",
            HeaderText = "顺序",
            ReadOnly = true,
            FillWeight = 8,
            MinimumWidth = 56,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter },
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "file",
            HeaderText = "文件（打勾的按顺序打印）",
            ReadOnly = true,
            FillWeight = 56,
            MinimumWidth = 220,
            DefaultCellStyle = new DataGridViewCellStyle { WrapMode = DataGridViewTriState.True },
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "kind",
            HeaderText = "类型",
            ReadOnly = true,
            FillWeight = 10,
            MinimumWidth = 56,
        });
        var rangeColumn = new DataGridViewTextBoxColumn
        {
            Name = "range",
            HeaderText = "范围（点击修改）",
            FillWeight = 22,
            MinimumWidth = 120,
        };
        rangeColumn.ToolTipText = "Word/PDF：打印页，如 1,3,5-7；留空=全部页。\r\nExcel：工作表序号，如 1=只打第 1 张表；留空=全部工作表。\r\n留空或填“全部”均可表示全部。";
        _gridItems.Columns.Add(rangeColumn);
        _gridItems.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_gridItems.IsCurrentCellDirty) _gridItems.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _gridItems.CellValueChanged += (_, e) => OnItemCellValueChanged(e.RowIndex, e.ColumnIndex);
        _gridItems.CellEndEdit += (_, e) => OnItemCellEndEdit(e.RowIndex, e.ColumnIndex);
        _gridItems.CellFormatting += OnItemCellFormatting;
        _gridItems.SelectionChanged += (_, _) => UpdateItemButtons();
        _gridItems.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Delete && !_gridItems.IsCurrentCellInEditMode)
            {
                e.Handled = true;
                DeleteSelectedItem();
            }
        };
        _gridItems.DataError += (_, e) => e.ThrowException = false;

        _emptyPanel = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            Margin = new Padding(0),
            Visible = false,
            AccessibleName = "空清单提示",
        };
        _lblEmptyTitle = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 30,
            TextAlign = ContentAlignment.MiddleCenter,
            Font = new Font(Font.FontFamily, Font.Size + 2.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(0x2B, 0x36, 0x44),
            Margin = new Padding(0, 0, 0, 6),
            Text = "还没有清单",
        };
        _lblEmptyBody = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 62,
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.FromArgb(0x5A, 0x65, 0x72),
            Margin = new Padding(0),
        };
        var emptyLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            BackColor = Color.White,
            Padding = new Padding(30, 20, 30, 20),
        };
        emptyLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 38f));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        emptyLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 62f));
        emptyLayout.Controls.Add(_lblEmptyTitle, 0, 1);
        emptyLayout.Controls.Add(_lblEmptyBody, 0, 2);
        _emptyPanel.Controls.Add(emptyLayout);

        _btnAddFiles = FitButton("添加文件…", 94);
        _btnAddFiles.Click += (_, _) => AddFilesDialog();
        _btnDeleteItem = FitButton("移除所选", 84);
        _btnDeleteItem.Click += (_, _) => DeleteSelectedItem();
        _btnItemUp = FitButton("上移", 58);
        _btnItemUp.Click += (_, _) => MoveItem(-1);
        _btnItemDown = FitButton("下移", 58);
        _btnItemDown.Click += (_, _) => MoveItem(1);
        _btnApplyRangeKind = FitButton("将本项范围应用到全部同类", 180);
        _btnApplyRangeKind.Margin = new Padding(0);
        _btnApplyRangeKind.Click += (_, _) => ApplySelectedRangeToKind();
        _btnIgnorePending = FitButton("全部不打印待选择项", 160);
        _btnIgnorePending.Click += (_, _) => IgnorePendingCandidates();
        _btnIgnorePending.Visible = false;
        var itemButtons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = true,
            Margin = new Padding(0, 8, 0, 4),
        };
        itemButtons.Controls.Add(_btnAddFiles);
        itemButtons.Controls.Add(_btnDeleteItem);
        itemButtons.Controls.Add(_btnItemUp);
        itemButtons.Controls.Add(_btnItemDown);
        itemButtons.Controls.Add(_btnApplyRangeKind);
        itemButtons.Controls.Add(_btnIgnorePending);

        _lblItemHint = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 20,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Text = "打勾=打印；未勾选灰显不打印。可把文件夹拖进窗口添加套组、把文件拖进当前组；Delete 移除选中文件（不动磁盘）。",
            Margin = new Padding(0, 0, 0, 0),
        };

        var contentHost = new Panel
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
        };
        contentHost.Controls.Add(_gridItems);
        contentHost.Controls.Add(_emptyPanel);

        var right = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 5,
            Margin = new Padding(0),
        };
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.Controls.Add(groupHeader, 0, 0);
        right.Controls.Add(_lblAttention, 0, 1);
        right.Controls.Add(contentHost, 0, 2);
        right.Controls.Add(itemButtons, 0, 3);
        right.Controls.Add(_lblItemHint, 0, 4);

        var main = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 6),
        };
        main.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34f));
        main.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 66f));
        main.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        main.Controls.Add(left, 0, 0);
        main.Controls.Add(right, 1, 0);

        // ---------- 底部：汇总 + 取消 / 开始 ----------
        _lblSummary = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 42,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Text = "选择文件夹后自动生成清单。",
            Margin = new Padding(0, 0, 12, 0),
        };
        var btnCancel = FitButton("取消", 88);
        btnCancel.Height = 32;
        btnCancel.DialogResult = DialogResult.Cancel;
        btnCancel.Margin = new Padding(0, 0, 8, 0);
        _btnStart = new Button
        {
            Text = "开始打印",
            // 固定尺寸：每次勾选只改按钮文字，不能因 AutoSize 触发底部/整窗反复重排。
            AutoSize = false,
            Size = new Size(220, 32),
            MinimumSize = new Size(220, 32),
            TextAlign = ContentAlignment.MiddleCenter,
            Enabled = false,
            Margin = new Padding(0),
        };
        _btnStart.Font = new Font(_btnStart.Font, FontStyle.Bold);
        _btnStart.Click += (_, _) => ConfirmAndClose();
        var bottomButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        bottomButtons.Controls.Add(btnCancel);
        bottomButtons.Controls.Add(_btnStart);
        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottom.Controls.Add(_lblSummary, 0, 0);
        bottom.Controls.Add(bottomButtons, 1, 0);
        var bottomSep = new Panel
        {
            Dock = DockStyle.Fill,
            Height = 1,
            BackColor = Color.FromArgb(0xDD, 0xE2, 0xE8),
            Margin = new Padding(0, 0, 0, 10),
        };

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(14, 12, 14, 12),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(top, 0, 0);
        root.Controls.Add(main, 0, 1);
        root.Controls.Add(bottomSep, 0, 2);
        root.Controls.Add(bottom, 0, 3);
        Controls.Add(root);
        CancelButton = btnCancel;

        LoadLibrary();
        _initializing = false;
        ApplySourceUi();
        if (_source == SetBatchSource.Custom)
        {
            _draft = CreateEmptyDraft();
            ImportInitialPaths();
        }
        else
        {
            RebuildDraft();
        }
        _tip.SetToolTip(_groupList, "可把文件夹/文件拖到此窗口：文件夹各自成为新套组，文件加入当前组。\r\n选中套组后按 Delete 或点“删除本组”可从本次清单移除（不删除磁盘文件）。");
        _tip.SetToolTip(_lblItemHint, "可以把文件夹或文件拖到本窗口任意位置：\r\n· 文件夹 → 每个文件夹各自成为一个新套组（自动按当前规则生成文件清单）\r\n· 文件 → 加入当前选中的套组；若还没有套组则新建“拖入文件”套组\r\nDelete 移除选中文件（仅从本次清单移除，不删除磁盘文件）。");
        Shown += (_, _) =>
        {
            if (!string.IsNullOrEmpty(_loadWarning))
                MessageBox.Show(this, _loadWarning, "方案库提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        };
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        UpdateGroupItemHeight();
        UpdateItemRowHeight();
        try { DragAcceptFiles(Handle, true); } catch { }
    }

    private const int WM_DROPFILES = 0x0233;
    [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern void DragAcceptFiles(IntPtr hWnd, bool fAccept);
    [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern uint DragQueryFile(IntPtr hDrop, uint iFile, StringBuilder? lpszFile, uint cch);
    [System.Runtime.InteropServices.DllImport("shell32.dll")]
    private static extern void DragFinish(IntPtr hDrop);

    protected override void WndProc(ref Message m)
    {
        if (m.Msg == WM_DROPFILES)
        {
            var paths = new List<string>();
            try
            {
                var hDrop = m.WParam;
                var count = DragQueryFile(hDrop, 0xFFFFFFFF, null, 0);
                for (uint i = 0; i < count; i++)
                {
                    var len = DragQueryFile(hDrop, i, null, 0);
                    var sb = new StringBuilder((int)len + 1);
                    if (DragQueryFile(hDrop, i, sb, (uint)sb.Capacity) > 0) paths.Add(sb.ToString());
                }
                DragFinish(hDrop);
            }
            catch { }
            if (paths.Count > 0) BeginInvoke(new Action(() =>
            {
                if (!IsDisposed) ImportPaths(paths, userInitiated: true);
            }));
            m.Result = IntPtr.Zero;
            return;
        }
        base.WndProc(ref m);
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        base.OnFormClosing(e);
        if (e.Cancel || _allowClose) return;
        if (_draftDirty && _draft is { Groups.Count: > 0 } &&
            MessageBox.Show(this, "放弃当前清单的修改（手动添加/删除的套组和文件、勾选、范围、套数等）吗？",
                "成套打印 · 清单", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            e.Cancel = true;
    }

    protected override void OnDpiChanged(DpiChangedEventArgs e)
    {
        base.OnDpiChanged(e);
        UpdateGroupItemHeight();
        UpdateItemRowHeight();
    }

    private void UpdateGroupItemHeight()
    {
        var h = Math.Max(52, (int)Math.Ceiling(Font.GetHeight() * 2.6));
        if (_groupList.ItemHeight != h) _groupList.ItemHeight = h;
    }

    private void UpdateItemRowHeight()
    {
        var h = Math.Max(40, (int)Math.Ceiling(Font.GetHeight() * 2.6));
        if (_gridItems.RowTemplate.Height != h) _gridItems.RowTemplate.Height = h;
        foreach (DataGridViewRow row in _gridItems.Rows)
            if (row.Height != h) row.Height = h;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _tip.Dispose();
            _schemeMenu?.Dispose();
        }
        base.Dispose(disposing);
    }

    // ------------------------------------------------------------------ 方案库

    private void LoadLibrary()
    {
        var loaded = _store.LoadLibrary();
        _library = loaded.Schemes.ToList();
        _loadWarning = loaded.Warning;
        _activeScheme = SetBatchPlanner.CreateAutoScheme();
        _activeSchemeName = null;
    }

    private void UpdateSchemeButton()
    {
        var name = _activeSchemeName ?? SetBatchPlanner.DefaultSchemeName;
        _btnScheme.Text = $"{name} ▾";
        _tip.SetToolTip(_btnScheme, _activeSchemeName is null
            ? "当前使用内置默认规则「华锦签证」：Word（默认排除 *j114*）→ PDF（全部文件、全部页）→ Excel（默认工作表 1）。\r\n点击可保存为可复用方案、编辑高级规则、重新生成文件夹套组或导入/导出方案。"
            : $"当前方案：{_activeSchemeName}\r\n{SetBatchDisplay.GroupingText(_activeScheme.Grouping)} · 默认 {_activeScheme.DefaultCopies} 套 · {_activeScheme.Slots.Count} 个项位。\r\n点击可切换方案、另存/编辑规则、重新生成文件夹套组或导入/导出。");
    }

    /// <summary>来源切换按钮与主窗口模式按钮同款：选中蓝边浅蓝底，未选中灰边。</summary>
    private void ApplySourceToggleLook()
    {
        foreach (var rb in new[] { _rbCurrentList, _rbFolder })
        {
            rb.BackColor = rb.Checked ? ToggleCheckedBack : SystemColors.Control;
            rb.ForeColor = rb.Checked ? ToggleCheckedText : SystemColors.ControlText;
            rb.FlatAppearance.BorderColor = rb.Checked ? ToggleCheckedBorder : BorderSoft;
            rb.FlatAppearance.CheckedBackColor = rb.BackColor;
            rb.FlatAppearance.MouseOverBackColor = rb.Checked
                ? Color.FromArgb(214, 232, 251)
                : Color.FromArgb(240, 243, 247);
            rb.FlatAppearance.MouseDownBackColor = Color.FromArgb(203, 223, 247);
        }
    }

    /// <summary>只有多组来源且当前有选中套组时才显示「本组套数」。</summary>
    private void UpdateGroupCopiesVisibility()
    {
        var multiGroup = _source is SetBatchSource.Folder or SetBatchSource.Custom || (_draft?.Groups.Count ?? 0) > 1;
        var visible = multiGroup && SelectedGroup is not null;
        _lblGroupCopies.Visible = visible;
        _numCopiesGroup.Visible = visible;
    }

    private void ShowSchemeMenu()
    {
        _schemeMenu?.Dispose();
        var menu = new ContextMenuStrip { ShowItemToolTips = true };
        _schemeMenu = menu;
        var auto = new ToolStripMenuItem($"{SetBatchPlanner.DefaultSchemeName}（默认规则：Word→PDF→Excel 表1；PDF全部）")
        {
            Checked = _activeSchemeName is null,
            ToolTipText = "内置默认规则：Word 排除 *j114*；PDF 全部文件全部页；Excel 只打第 1 张工作表。可在“保存当前为方案…”里另存并修改规则。",
        };
        auto.Click += (_, _) => PostMenuAction(() => SelectScheme(null));
        menu.Items.Add(auto);
        if (_library.Count > 0)
        {
            menu.Items.Add(new ToolStripSeparator());
            foreach (var scheme in _library)
            {
                var item = new ToolStripMenuItem(scheme.Name)
                {
                    Checked = string.Equals(scheme.Name, _activeSchemeName, StringComparison.OrdinalIgnoreCase),
                    ToolTipText = $"{SetBatchDisplay.GroupingText(scheme.Grouping)} · 默认 {scheme.DefaultCopies} 套 · {scheme.Slots.Count} 个项位",
                };
                var picked = scheme;
                item.Click += (_, _) => PostMenuAction(() => SelectScheme(picked));
                menu.Items.Add(item);
            }
        }
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("保存当前为方案…（可编辑规则）", null, (_, _) => PostMenuAction(SaveAsNewScheme));
        var edit = new ToolStripMenuItem("编辑当前方案规则…") { Enabled = _activeSchemeName is not null };
        edit.Click += (_, _) => PostMenuAction(EditActiveScheme);
        menu.Items.Add(edit);
        var reapply = new ToolStripMenuItem("按当前方案重新生成文件夹套组…")
        {
            Enabled = _draft is not null && _draft.Groups.Any(g => !string.IsNullOrEmpty(g.Directory)),
        };
        reapply.Click += (_, _) => PostMenuAction(ReapplySchemeToFolderGroups);
        menu.Items.Add(reapply);
        var delete = new ToolStripMenuItem("删除当前方案…") { Enabled = _activeSchemeName is not null };
        delete.Click += (_, _) => PostMenuAction(DeleteActiveScheme);
        menu.Items.Add(delete);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("导入方案文件…", null, (_, _) => PostMenuAction(ImportScheme));
        menu.Items.Add("导出当前方案文件…", null, (_, _) => PostMenuAction(ExportCurrentScheme));
        menu.Show(_btnScheme, new Point(0, _btnScheme.Height));
    }

    /// <summary>菜单项 Click 返回、菜单关闭后再弹模态窗/MessageBox，避免嵌套菜单模态循环占用鼠标。</summary>
    private void PostMenuAction(Action action)
    {
        try { BeginInvoke(action); }
        catch (InvalidOperationException) { }
    }

    private void SelectScheme(SetScheme? scheme)
    {
        if (scheme is null ? _activeSchemeName is null : string.Equals(scheme.Name, _activeSchemeName, StringComparison.OrdinalIgnoreCase))
            return;
        var folderScanned = _source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot);
        if (folderScanned && !ConfirmDiscardDraft("切换方案"))
            return;
        if (scheme is null)
        {
            _activeSchemeName = null;
            _activeScheme = SetBatchPlanner.CreateAutoScheme();
        }
        else
        {
            _activeSchemeName = scheme.Name;
            _activeScheme = scheme;
            if (_source == SetBatchSource.Folder)
            {
                _updatingCopies = true;
                _numCopiesAll.Value = Math.Clamp(scheme.DefaultCopies, 1, SetPrintPlanBuilder.MaxCopies);
                _updatingCopies = false;
            }
        }
        UpdateSchemeButton();
        if (folderScanned)
        {
            RebuildDraft();
        }
        else
        {
            _lblItemHint.Text = $"已切换方案为「{_activeSchemeName ?? SetBatchPlanner.DefaultSchemeName}」：现有清单不变；之后新增的文件夹/文件按新方案生成，需要重扫已有文件夹套组请点方案菜单里的“按当前方案重新生成文件夹套组…”。";
            _lblItemHint.ForeColor = GreenText;
        }
    }

    private void SaveAsNewScheme()
    {
        var suggested = _activeSchemeName is null
            ? SetBatchPlanner.DefaultSchemeName + " 副本"
            : _activeSchemeName + " 副本";
        suggested = SetSchemeStore.MakeUniqueName(suggested,
            _library.Select(s => s.Name).Append(SetBatchPlanner.DefaultSchemeName));
        var seed = _activeScheme with
        {
            Name = suggested,
            DefaultCopies = (int)_numCopiesAll.Value,
        };
        using var dlg = new SetSchemeForm(seed);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var saved = SaveSchemeEntry(dlg.Scheme, originalName: null);
        if (saved is null) return;
        _activeSchemeName = saved.Name;
        _activeScheme = saved;
        _updatingCopies = true;
        _numCopiesAll.Value = Math.Clamp(saved.DefaultCopies, 1, SetPrintPlanBuilder.MaxCopies);
        _updatingCopies = false;
        UpdateSchemeButton();
        if (_source != SetBatchSource.Folder || string.IsNullOrEmpty(_folderRoot))
        {
            _lblItemHint.Text = $"已保存方案「{saved.Name}」。当前清单保持不变；需要按新方案重扫现有文件夹套组时，请用方案菜单里的“按当前方案重新生成文件夹套组…”。";
            _lblItemHint.ForeColor = GreenText;
        }
    }

    private void EditActiveScheme()
    {
        if (_activeSchemeName is null) return;
        var folderScanned = _source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot);
        if (folderScanned && !ConfirmDiscardDraft("修改方案规则"))
            return;
        using var dlg = new SetSchemeForm(_activeScheme with { DefaultCopies = (int)_numCopiesAll.Value });
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var original = _activeSchemeName;
        var saved = SaveSchemeEntry(dlg.Scheme, original);
        if (saved is null) return;
        _activeSchemeName = saved.Name;
        _activeScheme = saved;
        _updatingCopies = true;
        _numCopiesAll.Value = Math.Clamp(saved.DefaultCopies, 1, SetPrintPlanBuilder.MaxCopies);
        _updatingCopies = false;
        UpdateSchemeButton();
        if (_source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot)) RebuildDraft();
    }

    private SetScheme? SaveSchemeEntry(SetScheme edited, string? originalName)
    {
        if (!SetBatchPlanner.ValidateScheme(edited, out var error))
        {
            MessageBox.Show(this, error ?? "方案无效。", "方案规则", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return null;
        }
        edited = SetBatchPlanner.NormalizeScheme(edited);
        if (string.Equals(edited.Name, SetBatchPlanner.DefaultSchemeName, StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this,
                $"「{SetBatchPlanner.DefaultSchemeName}」是内置默认规则名称，请换一个名称（例如“{SetBatchPlanner.DefaultSchemeName} 副本”）。",
                "方案规则", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return null;
        }
        var existingIndex = _library.FindIndex(s => string.Equals(s.Name, edited.Name, StringComparison.OrdinalIgnoreCase));
        var originalIndex = originalName is null
            ? -1
            : _library.FindIndex(s => string.Equals(s.Name, originalName, StringComparison.OrdinalIgnoreCase));
        if (existingIndex >= 0 && existingIndex != originalIndex &&
            MessageBox.Show(this, $"方案库中已存在同名方案「{edited.Name}」。是否替换它？", "方案重名",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return null;
        var list = _library.ToList();
        if (originalIndex >= 0)
        {
            if (string.Equals(list[originalIndex].Name, edited.Name, StringComparison.OrdinalIgnoreCase))
            {
                list[originalIndex] = edited;
            }
            else
            {
                list.RemoveAt(originalIndex);
                var target = list.FindIndex(s => string.Equals(s.Name, edited.Name, StringComparison.OrdinalIgnoreCase));
                if (target >= 0) list[target] = edited;
                else list.Insert(Math.Min(originalIndex, list.Count), edited);
            }
        }
        else
        {
            var target = list.FindIndex(s => string.Equals(s.Name, edited.Name, StringComparison.OrdinalIgnoreCase));
            if (target >= 0) list[target] = edited;
            else list.Add(edited);
        }
        try { _store.SaveLibrary(list); }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "保存方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return null;
        }
        _library = list;
        return edited;
    }

    private void DeleteActiveScheme()
    {
        if (_activeSchemeName is null) return;
        var index = _library.FindIndex(s => string.Equals(s.Name, _activeSchemeName, StringComparison.OrdinalIgnoreCase));
        if (index < 0) return;
        if (_source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot) && !ConfirmDiscardDraft("删除方案"))
            return;
        if (MessageBox.Show(this, $"确定删除方案「{_activeSchemeName}」吗？", "删除方案",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;
        var list = _library.ToList();
        list.RemoveAt(index);
        try { _store.SaveLibrary(list); }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "删除方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        _library = list;
        _activeSchemeName = null;
        _activeScheme = SetBatchPlanner.CreateAutoScheme();
        UpdateSchemeButton();
        if (_source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot)) RebuildDraft();
    }

    private void ImportScheme()
    {
        using var dlg = new OpenFileDialog
        {
            Title = "导入成套方案",
            Filter = "成套方案 (*.set-scheme.json)|*.set-scheme.json|JSON 文件 (*.json)|*.json|所有文件 (*.*)|*.*",
            CheckFileExists = true,
            Multiselect = false,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        SetScheme imported;
        try { imported = _store.Import(dlg.FileName); }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "导入方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (_source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot) && !ConfirmDiscardDraft("导入方案"))
            return;
        if (string.Equals(imported.Name, SetBatchPlanner.DefaultSchemeName, StringComparison.OrdinalIgnoreCase))
        {
            imported = imported with
            {
                Name = SetSchemeStore.MakeUniqueName(
                    imported.Name + " 导入",
                    _library.Select(s => s.Name).Append(SetBatchPlanner.DefaultSchemeName)),
            };
        }
        var existing = _library.FindIndex(s => string.Equals(s.Name, imported.Name, StringComparison.OrdinalIgnoreCase));
        if (existing >= 0)
        {
            var answer = MessageBox.Show(this,
                $"方案库中已有同名方案「{imported.Name}」。\r\n\r\n“是” = 替换已有方案\r\n“否” = 另存为副本（自动改名）\r\n“取消” = 不导入",
                "导入方案", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer == DialogResult.Cancel) return;
            if (answer == DialogResult.No)
                imported = imported with { Name = SetSchemeStore.MakeUniqueName(imported.Name, _library.Select(s => s.Name)) };
        }
        var list = _library.ToList();
        var index = list.FindIndex(s => string.Equals(s.Name, imported.Name, StringComparison.OrdinalIgnoreCase));
        if (index >= 0) list[index] = imported;
        else list.Add(imported);
        try { _store.SaveLibrary(list); }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "保存导入方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        _library = list;
        _activeSchemeName = imported.Name;
        _activeScheme = imported;
        _updatingCopies = true;
        _numCopiesAll.Value = Math.Clamp(imported.DefaultCopies, 1, SetPrintPlanBuilder.MaxCopies);
        _updatingCopies = false;
        UpdateSchemeButton();
        if (_source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot)) RebuildDraft();
        MessageBox.Show(this, $"已导入方案「{imported.Name}」。", "导入方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void ExportCurrentScheme()
    {
        var scheme = _activeScheme with { DefaultCopies = (int)_numCopiesAll.Value };
        if (!SetBatchPlanner.ValidateScheme(scheme, out var error))
        {
            MessageBox.Show(this, error ?? "方案无效。", "导出方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        using var dlg = new SaveFileDialog
        {
            Title = "导出成套方案",
            Filter = "成套方案 (*.set-scheme.json)|*.set-scheme.json|JSON 文件 (*.json)|*.json",
            FileName = SetSchemeStore.SuggestExportFileName(scheme.Name),
            AddExtension = true,
            OverwritePrompt = true,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            _store.Export(scheme, dlg.FileName);
            MessageBox.Show(this, $"方案已导出：\r\n{dlg.FileName}", "导出方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "导出方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    // ------------------------------------------------------------------ 来源与套数

    private void OnSourceChanged()
    {
        if (_initializing) return;
        var picked = _rbFolder.Checked ? SetBatchSource.Folder : SetBatchSource.CurrentList;
        if (picked == _source) return;
        var previous = _source;
        if (!ConfirmDiscardDraft("切换来源"))
        {
            _initializing = true;
            _rbCurrentList.Checked = previous == SetBatchSource.CurrentList;
            _rbFolder.Checked = previous == SetBatchSource.Folder;
            _initializing = false;
            return;
        }
        _source = picked;
        ApplySourceUi();
        _selectedGroupIndex = 0;
        RebuildDraft();
    }

    private void ApplySourceUi()
    {
        var isFolder = _source == SetBatchSource.Folder;
        var isCustom = _source == SetBatchSource.Custom;
        var multiGroup = isFolder || isCustom || (_draft?.Groups.Count ?? 0) > 1;
        ApplySourceToggleLook();
        _lblRoot.Visible = isFolder;
        _lblFolder.Visible = isFolder;
        _btnBrowse.Visible = isFolder;
        _btnScheme.Visible = true;
        _lblCopiesAll.Text = multiGroup ? "每组套数" : "套数";
        UpdateGroupCopiesVisibility();
        _lblSourceNotice.Visible = (isFolder && _currentPaths.Count > 0) || isCustom;
        if (isCustom)
        {
            _lblSourceNotice.Text = "直接添加的套组：可继续拖入文件夹或文件";
            _tip.SetToolTip(_lblSourceNotice, "可以把文件夹拖到窗口任意位置，每个文件夹成为新套组；文件拖入当前选中的套组。点上方来源可重新按当前列表/父文件夹生成。");
        }
        else if (isFolder && _currentPaths.Count > 0)
        {
            _lblSourceNotice.Text = $"主窗口现有 {_currentPaths.Count} 个文件不参与本次打印";
            _tip.SetToolTip(_lblSourceNotice, "开始打印后主窗口列表会用于显示当前正在打印的组；开始前主列表里的文件不会被打印。");
        }
        else
        {
            _lblSourceNotice.Text = string.Empty;
            _tip.SetToolTip(_lblSourceNotice, null);
        }
        _lblRoot.Text = string.IsNullOrEmpty(_folderRoot) ? "（未选择文件夹）" : _folderRoot;
        _lblRoot.ForeColor = string.IsNullOrEmpty(_folderRoot) ? SystemColors.GrayText : SystemColors.ControlText;
        _tip.SetToolTip(_lblRoot, string.IsNullOrEmpty(_folderRoot) ? null : _folderRoot);
        UpdateSchemeButton();
    }

    private bool ConfirmDiscardDraft(string action)
    {
        if (!_draftDirty || _draft is null || _draft.Groups.Count == 0) return true;
        return MessageBox.Show(this,
            $"{action}会重新生成清单，当前手动添加/删除、勾选、范围和套数修改将丢失。\r\n\r\n继续？",
            "成套打印 · 清单", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
    }

    private void BrowseRoot()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "选择包含多个委托单/联络单子文件夹的父文件夹（每个子文件夹各成一组）",
            ShowNewFolderButton = false,
            SelectedPath = Directory.Exists(_folderRoot) ? _folderRoot : string.Empty,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        if (!ConfirmDiscardDraft("更换文件夹")) return;
        _folderRoot = dlg.SelectedPath;
        ApplySourceUi();
        _selectedGroupIndex = 0;
        RebuildDraft();
    }

    private void OnAllCopiesChanged()
    {
        if (_initializing || _updatingCopies || _draft is null) return;
        var copies = (int)_numCopiesAll.Value;
        foreach (var group in _draft.Groups) group.Copies = copies;
        _draftDirty = true;
        var selected = SelectedGroup;
        if (selected is not null)
        {
            _updatingCopies = true;
            _numCopiesGroup.Value = copies;
            _updatingCopies = false;
        }
        if (_draft.Groups.Count > 0)
        {
            RefreshGroupList(_selectedGroupIndex);
            RefreshSummary();
        }
    }

    private void OnGroupCopiesChanged()
    {
        if (_updatingCopies || _draft is null) return;
        var group = SelectedGroup;
        if (group is null) return;
        group.Copies = (int)_numCopiesGroup.Value;
        _draftDirty = true;
        RefreshGroupList(_selectedGroupIndex);
        RefreshSummary();
    }

    // ------------------------------------------------------------------ 草稿与清单

    private SetBatchGroupDraft? SelectedGroup =>
        _draft is not null && _selectedGroupIndex >= 0 && _selectedGroupIndex < _draft.Groups.Count
            ? _draft.Groups[_selectedGroupIndex]
            : null;

    /// <summary>
    /// 界面刷新用的文件存在性缓存：避免每次勾选/改范围对每个文件反复打磁盘；
    /// 真正的“开始打印”仍走 BuildPlan 的实时 File.Exists 校验。
    /// </summary>
    private bool CachedFileExists(string path)
    {
        if (_fileExistsCache.TryGetValue(path, out var exists)) return exists;
        exists = File.Exists(path);
        _fileExistsCache[path] = exists;
        return exists;
    }

    private void RebuildDraft()
    {
        _fileExistsCache.Clear();
        _scanError = null;
        _draft = null;
        _draftDirty = false;
        if (_source == SetBatchSource.Custom)
        {
            _draft = CreateEmptyDraft();
            _selectedGroupIndex = -1;
            RefreshGroupList();
            ShowEmptyState();
            RefreshSummary();
            return;
        }
        if (_source == SetBatchSource.Folder)
        {
            if (!string.IsNullOrEmpty(_folderRoot))
            {
                try
                {
                    _draft = SetBatchPlanner.Scan(_folderRoot, _activeScheme);
                    var copies = (int)_numCopiesAll.Value;
                    foreach (var group in _draft.Groups)
                    {
                        group.Copies = copies;
                        AppendUnusedAsExcludedItems(group);
                        SetBatchPlanner.NormalizeItemOrder(group);
                    }
                }
                catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or IOException or UnauthorizedAccessException)
                {
                    _draft = null;
                    _scanError = "扫描失败：" + ex.Message;
                }
            }
        }
        else
        {
            _draft = SetBatchPlanner.CreateManualDraft(_currentPaths, _currentRanges, (int)_numCopiesAll.Value, out var error);
            _scanError = error;
        }
        _draftDirty = false;

        if (_draft is not null && _draft.Groups.Count > 0)
        {
            if (_selectedGroupIndex < 0 || _selectedGroupIndex >= _draft.Groups.Count) _selectedGroupIndex = 0;
        }
        else
        {
            _selectedGroupIndex = -1;
        }
        RefreshGroupList(_selectedGroupIndex);
        if (_draft is not null && _selectedGroupIndex >= 0 && _selectedGroupIndex < _draft.Groups.Count)
            ShowSelectedGroup();
        else
            ShowEmptyState();
        RefreshSummary();
    }

    /// <summary>把规则排除/未选用的文件也放进本组唯一清单，默认不勾选；用户可直接打勾改为打印。</summary>
    private void AppendUnusedAsExcludedItems(SetBatchGroupDraft group)
    {
        if (group.Unused.Count == 0) return;
        var nextOrder = group.Items.Count == 0 ? 0 : group.Items.Max(i => i.SortOrder) + 1;
        foreach (var unused in group.Unused)
        {
            group.Items.Add(new SetBatchItemDraft
            {
                SortOrder = nextOrder++,
                SlotIndex = -1,
                SlotRole = string.Empty,
                Required = false,
                Path = unused.Path,
                Kind = unused.Kind,
                Included = false,
                Range = DefaultRangeForKind(unused.Kind),
                Manual = true,
                PendingDecision = false,
            });
        }
        group.Unused.Clear();
    }

    private string DefaultRangeForKind(PrintFileKind kind)
    {
        foreach (var slot in _activeScheme.Slots)
            if (SetBatchDisplay.KindMatches(slot.Kind, kind)) return slot.Range;
        return string.Empty;
    }

    private SetBatchDraft CreateEmptyDraft() => new()
    {
        RootDirectory = _source == SetBatchSource.Folder ? _folderRoot : string.Empty,
        Scheme = _activeScheme,
    };

    private SetBatchDraft EnsureDraft() => _draft ??= CreateEmptyDraft();

    private void SwitchToCustomIfEmptySource()
    {
        if (_source == SetBatchSource.Folder && !string.IsNullOrEmpty(_folderRoot)) return;
        if (_source == SetBatchSource.CurrentList && _currentPaths.Count > 0) return;
        _source = SetBatchSource.Custom;
        _initializing = true;
        _rbCurrentList.Checked = false;
        _rbFolder.Checked = false;
        _initializing = false;
        ApplySourceUi();
        _draft ??= CreateEmptyDraft();
        _scanError = null;
    }

    private static List<string> EnumerateSupportedFiles(string directory)
    {
        var list = new List<string>();
        foreach (var file in Directory.EnumerateFiles(directory, "*", SearchOption.TopDirectoryOnly))
        {
            if (Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal)) continue;
            if (!PrintFileKinds.IsSupported(file)) continue;
            list.Add(Path.GetFullPath(file));
        }
        list.Sort((a, b) => SetBatchPlanner.CompareNatural(Path.GetFileName(a), Path.GetFileName(b)));
        return list;
    }

    private int AddFolderGroupsInternal(string directory, List<string>? addedNames = null,
        int depth = 0, HashSet<string>? visited = null)
    {
        if (depth > 8) return 0;
        var draft = EnsureDraft();
        string fullDir;
        try { fullDir = Path.GetFullPath(directory); }
        catch { return 0; }
        if (fullDir.Length > 3)
            fullDir = fullDir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        visited ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!visited.Add(fullDir)) return 0;
        if (!Directory.Exists(fullDir)) return 0;
        List<string> direct;
        try { direct = EnumerateSupportedFiles(fullDir); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return 0; }
        if (direct.Count > 0)
        {
            if (draft.Groups.Any(g => string.Equals(g.Directory, fullDir, StringComparison.OrdinalIgnoreCase))) return 0;
            SetBatchGroupDraft? group = null;
            try
            {
                var scheme = _activeScheme with { Grouping = SetBatchGrouping.SingleFolder };
                var scanned = SetBatchPlanner.Scan(fullDir, scheme);
                if (scanned.Groups.Count > 0) group = scanned.Groups[0];
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or IOException or UnauthorizedAccessException)
            {
                group = null;
            }
            if (group is null) return 0;
            group.Copies = Math.Clamp((int)_numCopiesAll.Value, 1, SetPrintPlanBuilder.MaxCopies);
            AppendUnusedAsExcludedItems(group);
            SetBatchPlanner.NormalizeItemOrder(group);
            draft.Groups.Add(group);
            addedNames?.Add(group.Name);
            return 1;
        }
        string[] subdirs;
        try { subdirs = Directory.GetDirectories(fullDir); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return 0; }
        // 不跟随符号链接/目录联接，避免环路或跑到完全无关的目录；深度也设上限。
        subdirs = subdirs.Where(d =>
        {
            try { return (File.GetAttributes(d) & FileAttributes.ReparsePoint) == 0; }
            catch { return false; }
        }).ToArray();
        Array.Sort(subdirs, (a, b) => SetBatchPlanner.CompareNatural(Path.GetFileName(a), Path.GetFileName(b)));
        var count = 0;
        foreach (var sub in subdirs) count += AddFolderGroupsInternal(sub, addedNames, depth + 1, visited);
        return count;
    }

    /// <summary>按当前方案重新扫描清单中所有来自文件夹的套组；手动新建/添加的套组和文件保持不变。</summary>
    private void ReapplySchemeToFolderGroups()
    {
        var draft = _draft;
        if (draft is null) return;
        var folderGroups = draft.Groups.Where(g => !string.IsNullOrEmpty(g.Directory)).ToList();
        if (folderGroups.Count == 0)
        {
            MessageBox.Show(this, "当前清单没有来自文件夹的套组；手动新建的套组和文件不受规则生成影响。",
                "成套清单", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var schemeName = _activeSchemeName ?? SetBatchPlanner.DefaultSchemeName;
        if (MessageBox.Show(this,
                $"按当前方案「{schemeName}」重新生成当前清单中 {folderGroups.Count} 个来自文件夹的套组？\r\n\r\n" +
                "这些套组里的手动增删文件、勾选、范围和套数修改会被覆盖；手动新建/添加的套组和文件不变。",
                "按当前方案重新生成", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;
        ReapplyFolderGroupsCore();
    }

    private void ReapplyFolderGroupsCore()
    {
        _fileExistsCache.Clear();
        var draft = _draft;
        if (draft is null) return;
        var folderGroups = draft.Groups.Where(g => !string.IsNullOrEmpty(g.Directory)).ToList();
        if (folderGroups.Count == 0) return;
        var schemeName = _activeSchemeName ?? SetBatchPlanner.DefaultSchemeName;
        var scheme = _activeScheme with { Grouping = SetBatchGrouping.SingleFolder };
        var changed = 0;
        var skipped = 0;
        foreach (var group in folderGroups)
        {
            var index = draft.Groups.IndexOf(group);
            if (index < 0) continue;
            if (!Directory.Exists(group.Directory)) { skipped++; continue; }
            try
            {
                var scanned = SetBatchPlanner.Scan(group.Directory, scheme);
                if (scanned.Groups.Count == 0) { skipped++; continue; }
                var replacement = scanned.Groups[0];
                replacement.Name = group.Name;
                replacement.Copies = group.Copies;
                AppendUnusedAsExcludedItems(replacement);
                SetBatchPlanner.NormalizeItemOrder(replacement);
                draft.Groups[index] = replacement;
                changed++;
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or IOException or UnauthorizedAccessException)
            {
                skipped++;
            }
        }
        _draftDirty = true;
        _scanError = null;
        if (_selectedGroupIndex >= draft.Groups.Count) _selectedGroupIndex = draft.Groups.Count - 1;
        RefreshGroupList(_selectedGroupIndex);
        if (_selectedGroupIndex >= 0) ShowSelectedGroup();
        else ShowEmptyState();
        RefreshSummary();
        UpdateGroupButtons();
        _lblItemHint.Text = $"已按方案「{schemeName}」重新生成 {changed} 个文件夹套组" +
                            (skipped > 0 ? $"；{skipped} 个已跳过（文件夹不存在或无法读取）。" : "。");
        _lblItemHint.ForeColor = GreenText;
    }

    private string UniqueGroupName(string baseName)
    {
        var draft = _draft;
        if (draft is null || !draft.Groups.Any(g => string.Equals(g.Name, baseName, StringComparison.OrdinalIgnoreCase)))
            return baseName;
        for (var n = 2; n < 10000; n++)
        {
            var candidate = $"{baseName} {n}";
            if (!draft.Groups.Any(g => string.Equals(g.Name, candidate, StringComparison.OrdinalIgnoreCase)))
                return candidate;
        }
        return baseName;
    }

    private SetBatchGroupDraft CreateNewGroupInternal(string name)
    {
        var draft = EnsureDraft();
        var group = new SetBatchGroupDraft
        {
            Name = UniqueGroupName(name),
            Directory = string.Empty,
            Copies = Math.Clamp((int)_numCopiesAll.Value, 1, SetPrintPlanBuilder.MaxCopies),
        };
        draft.Groups.Add(group);
        return group;
    }

    private int AddFilesToGroupInternal(SetBatchGroupDraft group, IEnumerable<string> files)
    {
        var nextOrder = group.Items.Count == 0 ? 0 : group.Items.Max(i => i.SortOrder) + 1;
        var added = 0;
        foreach (var file in files)
        {
            if (string.IsNullOrWhiteSpace(file) || !File.Exists(file)) continue;
            if (Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal)) continue;
            if (!PrintFileKinds.TryGetKind(file, out var kind)) continue;
            string full;
            try { full = Path.GetFullPath(file); }
            catch { continue; }
            if (group.Items.Any(i => string.Equals(i.Path, full, StringComparison.OrdinalIgnoreCase))) continue;
            group.Items.Add(new SetBatchItemDraft
            {
                SortOrder = nextOrder++,
                SlotIndex = -1,
                SlotRole = string.Empty,
                Required = false,
                Path = full,
                Kind = kind,
                Included = true,
                Range = DefaultRangeForKind(kind),
                Manual = true,
                PendingDecision = false,
            });
            added++;
        }
        if (added > 0) SetBatchPlanner.NormalizeItemOrder(group);
        return added;
    }

    private void ImportInitialPaths()
    {
        var draft = EnsureDraft();
        var addedNames = new List<string>();
        var folders = 0;
        foreach (var folder in _initialFolders) folders += AddFolderGroupsInternal(folder, addedNames);
        var files = 0;
        if (_initialFiles.Count > 0)
        {
            var group = CreateNewGroupInternal("拖入文件");
            files = AddFilesToGroupInternal(group, _initialFiles);
            if (files == 0) draft.Groups.Remove(group);
        }
        _draftDirty = draft.Groups.Count > 0;
        _selectedGroupIndex = draft.Groups.Count > 0 ? 0 : -1;
        RefreshGroupList(_selectedGroupIndex);
        if (_selectedGroupIndex >= 0) ShowSelectedGroup();
        else ShowEmptyState();
        RefreshSummary();
        UpdateGroupButtons();
        if (folders + files == 0)
        {
            _scanError = "拖入的内容里没有可添加的文档（docx/doc/xlsx/xls/pdf），或文件夹已在清单中。";
            ShowEmptyState();
            RefreshSummary();
        }
    }

    private void ImportPaths(IReadOnlyList<string> paths, bool userInitiated)
    {
        if (paths.Count == 0) return;
        _fileExistsCache.Clear();
        SwitchToCustomIfEmptySource();
        var draft = EnsureDraft();
        var dirs = paths.Where(Directory.Exists).ToList();
        var files = paths.Where(File.Exists).ToList();
        var targetGroup = SelectedGroup;
        var addedNames = new List<string>();
        var folders = 0;
        foreach (var dir in dirs) folders += AddFolderGroupsInternal(dir, addedNames);
        var addedFiles = 0;
        SetBatchGroupDraft? fileGroup = null;
        if (files.Count > 0)
        {
            fileGroup = targetGroup ?? CreateNewGroupInternal("拖入文件");
            addedFiles = AddFilesToGroupInternal(fileGroup, files);
            if (targetGroup is null && addedFiles == 0) draft.Groups.Remove(fileGroup);
        }
        if (folders + addedFiles == 0)
        {
            if (userInitiated)
                MessageBox.Show(this, "没有添加任何内容：所选文件夹里没有支持的文档（或已经在清单中）、或所选文件无法添加。",
                    "成套清单", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _draftDirty = true;
        _scanError = null;
        ApplySourceUi();
        var select = addedNames.Count > 0
            ? draft.Groups.FindIndex(g => string.Equals(g.Name, addedNames[0], StringComparison.Ordinal))
            : (fileGroup is not null ? draft.Groups.IndexOf(fileGroup) : _selectedGroupIndex);
        _selectedGroupIndex = Math.Max(0, select);
        RefreshGroupList(_selectedGroupIndex);
        ShowSelectedGroup();
        RefreshSummary();
        UpdateGroupButtons();
        if (userInitiated)
        {
            _lblItemHint.Text = $"已添加 {folders} 个套组、{addedFiles} 个文件到清单。";
            _lblItemHint.ForeColor = GreenText;
        }
    }

    private void AddFolderDialog()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "选择要加入清单的文件夹：单个文件夹会成为一个套组；若选父文件夹则其每个子文件夹各成一套（多文件夹可直接一起拖进窗口）",
            ShowNewFolderButton = false,
            SelectedPath = Directory.Exists(_folderRoot) ? _folderRoot : string.Empty,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        ImportPaths(new[] { dlg.SelectedPath }, userInitiated: true);
    }

    private void AddEmptyGroup()
    {
        SwitchToCustomIfEmptySource();
        var group = CreateNewGroupInternal("新套组");
        _draftDirty = true;
        _scanError = null;
        ApplySourceUi();
        _selectedGroupIndex = _draft!.Groups.IndexOf(group);
        RefreshGroupList(_selectedGroupIndex);
        ShowSelectedGroup();
        RefreshSummary();
        UpdateGroupButtons();
        _lblItemHint.Text = "新套组为空：点「添加文件…」或把文件拖进来即可加入；打勾=打印。";
        _lblItemHint.ForeColor = SystemColors.GrayText;
    }

    private void AddFilesDialog()
    {
        using var dlg = new OpenFileDialog
        {
            Title = "添加文件到当前套组",
            Multiselect = true,
            Filter = "支持的文档 (*.docx;*.doc;*.xlsx;*.xls;*.pdf)|*.docx;*.doc;*.xlsx;*.xls;*.pdf|Word 文档 (*.docx;*.doc)|*.docx;*.doc|Excel 表格 (*.xlsx;*.xls)|*.xlsx;*.xls|PDF 文档 (*.pdf)|*.pdf|所有文件 (*.*)|*.*",
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        ImportPaths(dlg.FileNames, userInitiated: true);
    }

    private void MoveGroup(int delta)
    {
        if (_draft is null || _selectedGroupIndex < 0) return;
        var target = _selectedGroupIndex + delta;
        if (target < 0 || target >= _draft.Groups.Count) return;
        (_draft.Groups[_selectedGroupIndex], _draft.Groups[target]) = (_draft.Groups[target], _draft.Groups[_selectedGroupIndex]);
        _selectedGroupIndex = target;
        _draftDirty = true;
        RefreshGroupList(target);
        ShowSelectedGroup();
        RefreshSummary();
    }

    private void DeleteSelectedGroup()
    {
        var draft = _draft;
        var group = SelectedGroup;
        if (draft is null || group is null || _selectedGroupIndex < 0) return;
        var name = group.Name;
        var count = group.Items.Count;
        if (MessageBox.Show(this, $"从本次清单移除套组「{name}」（{count} 个文件）？\r\n不会删除磁盘上的文件。", "移除套组",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;
        var index = _selectedGroupIndex;
        RemoveGroupAt(index);
        if (_selectedGroupIndex >= 0)
        {
            _lblItemHint.Text = $"已从本次清单移除套组「{name}」（磁盘文件未删除）。";
            _lblItemHint.ForeColor = GreenText;
        }
    }

    private void RemoveGroupAt(int index)
    {
        var draft = _draft;
        if (draft is null || index < 0 || index >= draft.Groups.Count) return;
        draft.Groups.RemoveAt(index);
        _draftDirty = true;
        ApplySourceUi();
        _selectedGroupIndex = draft.Groups.Count == 0 ? -1 : Math.Min(index, draft.Groups.Count - 1);
        RefreshGroupList(_selectedGroupIndex);
        if (_selectedGroupIndex >= 0) ShowSelectedGroup();
        else ShowEmptyState();
        RefreshSummary();
        UpdateGroupButtons();
    }

    private void DeleteSelectedItem()
    {
        var group = SelectedGroup;
        if (group is null || _gridItems.SelectedRows.Count == 0) return;
        var row = _gridItems.SelectedRows[0].Index;
        if (row < 0 || row >= group.Items.Count) return;
        var item = group.Items[row];
        group.Items.RemoveAt(row);
        SetBatchPlanner.NormalizeItemOrder(group);
        var next = group.Items.Count > 0 ? group.Items[Math.Min(row, group.Items.Count - 1)] : null;
        _draftDirty = true;
        PopulateItems(group, next);
        RefreshGroupList(_selectedGroupIndex);
        UpdateAttention(group);
        RefreshSummary();
        _lblItemHint.Text = $"已从本次清单移除「{item.FileName}」（磁盘文件未删除），需要时可重新添加。";
        _lblItemHint.ForeColor = GreenText;
    }

    private void UpdateGroupButtons()
    {
        var hasGroup = SelectedGroup is not null && _selectedGroupIndex >= 0;
        _btnAddFolder.Enabled = true;
        _btnNewGroup.Enabled = true;
        _btnGroupUp.Enabled = hasGroup && _selectedGroupIndex > 0;
        _btnGroupDown.Enabled = hasGroup && _draft is not null && _selectedGroupIndex < _draft.Groups.Count - 1;
        _btnDeleteGroup.Enabled = hasGroup;
    }

    private sealed record GroupRow(string Title, string Subtitle, Color SubtitleColor, string Directory);

    private void RefreshGroupList(int selectIndex = -1)
    {
        _updatingGroups = true;
        var topIndex = _groupList.TopIndex;
        _groupList.BeginUpdate();
        try
        {
            _groupList.Items.Clear();
            if (_draft is not null && _draft.Groups.Count > 0)
            {
                var pick = selectIndex >= 0 ? selectIndex : _selectedGroupIndex;
                pick = Math.Clamp(pick, 0, _draft.Groups.Count - 1);
                _selectedGroupIndex = pick;
                for (var i = 0; i < _draft.Groups.Count; i++)
                {
                    var group = _draft.Groups[i];
                    var issues = SetBatchPlanner.ValidateGroup(_draft, i, CachedFileExists);
                    var errors = issues.Where(x => x.IsError).ToList();
                    var pendingRoles = group.Items.Where(x => x.PendingDecision)
                        .Select(x => string.IsNullOrEmpty(x.SlotRole) ? "文件" : x.SlotRole).Distinct().ToList();
                    var included = group.Items.Count(x => x.Included);
                    string status;
                    Color color;
                    if (pendingRoles.Count > 0)
                    {
                        status = "需选择：" + string.Join("、", pendingRoles);
                        color = AmberText;
                    }
                    else if (errors.Count > 0)
                    {
                        status = $"{errors.Count} 个问题";
                        color = RedText;
                    }
                    else if (included == 0)
                    {
                        status = "没有要打印的文件";
                        color = RedText;
                    }
                    else
                    {
                        status = "就绪";
                        color = GreenText;
                    }
                    _groupList.Items.Add(new GroupRow(group.Name, $"{included} 项 · {group.Copies} 套 · {status}", color, group.Directory));
                }
                _groupList.SelectedIndex = _selectedGroupIndex;
            }
            else
            {
                _selectedGroupIndex = -1;
            }
        }
        finally
        {
            _groupList.EndUpdate();
            _updatingGroups = false;
        }
        if (topIndex >= 0 && topIndex < _groupList.Items.Count)
        {
            try { _groupList.TopIndex = topIndex; } catch (ArgumentOutOfRangeException) { }
        }
        _lblGroupsHeader.Text = $"套组（{_draft?.Groups.Count ?? 0}）";
        var empty = _draft is null || _draft.Groups.Count == 0;
        _lblGroupHint.Visible = empty;
        _lblGroupHint.Text = _source == SetBatchSource.Custom
            ? "还没有套组\r\n把文件夹或文件拖到这里，或点下方「添加文件夹…」「新建空组」"
            : _source == SetBatchSource.Folder
                ? "还没有套组\r\n选择父文件夹后会自动生成"
                : "还没有套组";
        if (empty) _lblGroupHint.BringToFront();
        _groupList.Invalidate();
        UpdateGroupButtons();
    }

    private void OnGroupSelectionChanged()
    {
        if (_updatingGroups) return;
        var index = _groupList.SelectedIndex;
        if (_draft is null || index < 0 || index >= _draft.Groups.Count) return;
        _selectedGroupIndex = index;
        ShowSelectedGroup();
        UpdateGroupButtons();
    }

    private void DrawGroupRow(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0 || e.Index >= _groupList.Items.Count) return;
        if (_groupList.Items[e.Index] is not GroupRow row) return;
        var selected = (e.State & DrawItemState.Selected) != 0;
        var bounds = e.Bounds;
        using (var back = new SolidBrush(selected ? RowSelectBack : Color.White))
            e.Graphics.FillRectangle(back, bounds);
        using (var sep = new Pen(Color.FromArgb(0xEE, 0xF1, 0xF4)))
            e.Graphics.DrawLine(sep, bounds.Left + 10, bounds.Bottom - 1, bounds.Right - 10, bounds.Bottom - 1);
        using (var bar = new SolidBrush(selected ? ToggleCheckedBorder : row.SubtitleColor))
            e.Graphics.FillRectangle(bar, bounds.X + 6, bounds.Y + 9, 3, Math.Max(1, bounds.Height - 18));
        var titleColor = selected ? ToggleCheckedText : Color.FromArgb(0x2B, 0x36, 0x44);
        var subColor = selected ? ToggleCheckedText : row.SubtitleColor;
        var x = bounds.X + 18;
        var w = Math.Max(10, bounds.Width - 28);
        var lineH = Font.Height + 4;
        var top = bounds.Y + Math.Max(4, (bounds.Height - lineH * 2) / 2);
        var textFlags = TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter;
        TextRenderer.DrawText(e.Graphics, row.Title, Font, new Rectangle(x, top, w, lineH), titleColor, textFlags);
        TextRenderer.DrawText(e.Graphics, row.Subtitle, Font, new Rectangle(x, top + lineH, w, lineH), subColor, textFlags);
        if ((e.State & DrawItemState.Focus) != 0) e.DrawFocusRectangle();
    }

    private void ShowEmptyState()
    {
        _lblGroupTitle.Text = _source == SetBatchSource.CurrentList ? "当前列表为空"
            : _source == SetBatchSource.Custom ? "清单为空"
            : "还没有生成清单";
        _lblGroupTitle.ForeColor = SystemColors.GrayText;
        _tip.SetToolTip(_lblGroupTitle, null);
        _updatingItems = true;
        _gridItems.Rows.Clear();
        _updatingItems = false;
        _gridItems.Visible = false;
        _emptyPanel.Visible = true;
        _lblAttention.Visible = false;
        _lblAttention.Text = string.Empty;
        _numCopiesGroup.Enabled = false;
        _btnIgnorePending.Visible = false;
        string title;
        string body;
        Color titleColor;
        if (!string.IsNullOrEmpty(_scanError))
        {
            title = "无法读取文件夹";
            body = _scanError;
            titleColor = RedText;
        }
        else if (_source == SetBatchSource.CurrentList)
        {
            title = "当前列表为空";
            body = "切到「按文件夹生成」并选择文件夹，或直接把文件夹/文件拖进窗口；\r\n也可以取消后先往主窗口列表添加文件。";
            titleColor = Color.FromArgb(0x2B, 0x36, 0x44);
        }
        else if (_source == SetBatchSource.Custom)
        {
            title = "清单为空";
            body = "把文件夹拖进窗口，每个文件夹自动成为一个套组；\r\n也可以点左下方「添加文件夹…」或「新建空组」，再把文件拖进当前套组。";
            titleColor = Color.FromArgb(0x2B, 0x36, 0x44);
        }
        else if (string.IsNullOrEmpty(_folderRoot))
        {
            title = "还没有生成清单";
            body = "点「选择文件夹…」选择父文件夹，或直接把文件夹/文件拖进窗口，不需要先配置规则。\r\n" +
                   "默认按 Word → PDF → Excel（Excel 默认工作表 1）排序；\r\n" +
                   "同一类型有多个文件时会标成「需选择」，不会擅自替你决定。";
            titleColor = Color.FromArgb(0x2B, 0x36, 0x44);
        }
        else
        {
            title = _draftDirty ? "清单已清空" : "没有可打印的套组";
            body = _draftDirty
                ? "可继续拖入文件夹/文件，或点左下方「添加文件夹…」「新建空组」；\r\n也可切换来源重新生成。"
                : _draft?.Notices.FirstOrDefault()
                  ?? "这个文件夹下没有可生成的套组。\r\n请选择包含委托单子文件夹的父文件夹，也可直接拖入文件夹/文件，或切换到「当前列表」。";
            titleColor = AmberText;
        }
        _lblEmptyTitle.Text = title;
        _lblEmptyTitle.ForeColor = titleColor;
        _lblEmptyBody.Text = body;
        _tip.SetToolTip(_emptyPanel, body);
        _lblItemHint.Text = string.Empty;
        UpdateGroupCopiesVisibility();
        UpdateItemButtons();
        UpdateGroupButtons();
    }

    private void ShowSelectedGroup()
    {
        var group = SelectedGroup;
        if (_draft is null || group is null)
        {
            ShowEmptyState();
            return;
        }
        _lblGroupTitle.Text = group.Name;
        _lblGroupTitle.ForeColor = Color.FromArgb(0x2B, 0x36, 0x44);
        _tip.SetToolTip(_lblGroupTitle, string.IsNullOrEmpty(group.Directory) ? null : group.Directory);
        _updatingCopies = true;
        _numCopiesGroup.Value = Math.Clamp(group.Copies, 1, SetPrintPlanBuilder.MaxCopies);
        _updatingCopies = false;
        _numCopiesGroup.Enabled = true;
        _emptyPanel.Visible = false;
        _gridItems.Visible = true;
        UpdateGroupCopiesVisibility();
        PopulateItems(group);
        UpdateAttention(group);
    }

    private void PopulateItems(SetBatchGroupDraft group, SetBatchItemDraft? selectItem = null)
    {
        _updatingItems = true;
        _gridItems.SuspendLayout();
        try
        {
            _gridItems.Rows.Clear();
            var order = 0;
            foreach (var item in group.Items)
            {
                var orderText = item.Included ? (++order).ToString() : "—";
                var rowIndex = _gridItems.Rows.Add(item.Included, orderText, item.FileName,
                    SetBatchDisplay.KindText(item.Kind), item.Range);
                var row = _gridItems.Rows[rowIndex];
                row.Tag = item;
                row.Cells[2].ToolTipText = item.Path;
                row.Cells[4].ToolTipText = "点击修改范围；当前：" + SetPrintPlanBuilder.DescribeScope(item.Path, item.Range);
                ApplyItemRowStyle(row, item);
            }
            if (_gridItems.Rows.Count > 0)
            {
                var pick = 0;
                if (selectItem is not null)
                {
                    for (var i = 0; i < group.Items.Count; i++)
                        if (ReferenceEquals(group.Items[i], selectItem)) { pick = i; break; }
                }
                _gridItems.ClearSelection();
                _gridItems.CurrentCell = _gridItems.Rows[pick].Cells[2];
                _gridItems.Rows[pick].Selected = true;
            }
        }
        finally
        {
            _gridItems.ResumeLayout(true);
            _updatingItems = false;
        }
        _lblItemHint.Text = "打勾=打印；未勾选灰显不打印。可把文件夹拖进窗口添加套组、把文件拖进当前组；Delete 移除选中文件（不动磁盘）。";
        _lblItemHint.ForeColor = SystemColors.GrayText;
        UpdateItemButtons();
    }

    /// <summary>勾选变化后若行顺序没变，只原地更新顺序/行样式，避免清空重建整张表；顺序变化时仍走 PopulateItems。</summary>
    private void RefreshItemRowOrder(SetBatchGroupDraft group, SetBatchItemDraft focusItem)
    {
        if (_gridItems.Rows.Count != group.Items.Count)
        {
            PopulateItems(group, focusItem);
            return;
        }
        for (var i = 0; i < group.Items.Count; i++)
        {
            if (!ReferenceEquals(_gridItems.Rows[i].Tag, group.Items[i]))
            {
                PopulateItems(group, focusItem);
                return;
            }
        }
        _updatingItems = true;
        _gridItems.SuspendLayout();
        DataGridViewRow? focusRow = null;
        try
        {
            var order = 0;
            for (var i = 0; i < group.Items.Count; i++)
            {
                var item = group.Items[i];
                var row = _gridItems.Rows[i];
                row.Cells[1].Value = item.Included ? (++order).ToString() : "—";
                ApplyItemRowStyle(row, item);
                if (ReferenceEquals(item, focusItem)) focusRow = row;
            }
            if (focusRow is not null)
            {
                _gridItems.ClearSelection();
                _gridItems.CurrentCell = focusRow.Cells[2];
                focusRow.Selected = true;
            }
        }
        finally
        {
            _gridItems.ResumeLayout(true);
            _updatingItems = false;
        }
        UpdateItemButtons();
    }

    private static void ApplyItemRowStyle(DataGridViewRow row, SetBatchItemDraft item)
    {
        if (item.PendingDecision)
        {
            row.DefaultCellStyle.ForeColor = AmberText;
            row.DefaultCellStyle.BackColor = Color.FromArgb(255, 249, 235);
        }
        else if (!item.Included)
        {
            row.DefaultCellStyle.ForeColor = SystemColors.GrayText;
            row.DefaultCellStyle.BackColor = Color.FromArgb(247, 248, 249);
        }
        else
        {
            row.DefaultCellStyle.ForeColor = SystemColors.ControlText;
            row.DefaultCellStyle.BackColor = Color.White;
        }
    }

    private void UpdateAttention(SetBatchGroupDraft group)
    {
        if (_draft is null || _selectedGroupIndex < 0) return;
        var issues = SetBatchPlanner.ValidateGroup(_draft, _selectedGroupIndex, CachedFileExists);
        var errors = issues.Where(i => i.IsError).Select(i => i.Message).Distinct().ToList();
        if (errors.Count > 0)
        {
            var full = string.Join(Environment.NewLine, errors);
            _lblAttention.Text = errors.Count == 1
                ? errors[0]
                : string.Join(Environment.NewLine, errors.Take(2)) + (errors.Count > 2 ? $" ……共 {errors.Count} 处" : string.Empty);
            _lblAttention.BackColor = Color.FromArgb(253, 240, 239);
            _lblAttention.ForeColor = Color.FromArgb(0xA1, 0x2A, 0x2A);
            _lblAttention.Visible = true;
            _tip.SetToolTip(_lblAttention, full);
        }
        else
        {
            _lblAttention.Visible = false;
            _lblAttention.Text = string.Empty;
            _tip.SetToolTip(_lblAttention, null);
        }
        var hasPending = group.Items.Any(i => i.PendingDecision);
        _btnIgnorePending.Visible = hasPending;
        _btnIgnorePending.Enabled = hasPending;
    }

    private void UpdateItemButtons()
    {
        var group = SelectedGroup;
        var hasSelection = _gridItems.Visible && _gridItems.SelectedRows.Count > 0 && group is not null;
        var rowIndex = hasSelection ? _gridItems.SelectedRows[0].Index : -1;
        var item = hasSelection && rowIndex >= 0 && rowIndex < group!.Items.Count ? group.Items[rowIndex] : null;
        _btnItemUp.Enabled = item is not null && item.Included && rowIndex > 0 && group!.Items[rowIndex - 1].Included;
        _btnItemDown.Enabled = item is not null && item.Included && rowIndex + 1 < group!.Items.Count && group.Items[rowIndex + 1].Included;
        _btnAddFiles.Enabled = true;
        _btnDeleteItem.Enabled = hasSelection;
        _btnApplyRangeKind.Enabled = item is not null;
        _btnApplyRangeKind.Text = item is null
            ? "将本项范围应用到全部同类"
            : $"将本项范围应用到全部{SetBatchDisplay.KindText(item.Kind)}";
    }

    private void OnItemCellValueChanged(int rowIndex, int columnIndex)
    {
        if (_updatingItems || columnIndex != 0) return;
        var group = SelectedGroup;
        if (group is null || rowIndex < 0 || rowIndex >= group.Items.Count || rowIndex >= _gridItems.Rows.Count) return;
        var item = group.Items[rowIndex];
        item.Included = Convert.ToBoolean(_gridItems.Rows[rowIndex].Cells[0].Value ?? false);
        if (item.SlotIndex >= 0) SetBatchPlanner.ResolveSlotPending(group, item.SlotIndex);
        SetBatchPlanner.NormalizeItemOrder(group);
        _draftDirty = true;
        if (_checkedChangePending) return;
        _checkedChangePending = true;
        _updatingItems = true;
        try
        {
            BeginInvoke(new Action(() =>
            {
                _checkedChangePending = false;
                _updatingItems = false;
                if (IsDisposed || _draft is null) return;
                var current = SelectedGroup;
                if (current is null) return;
                if (!ReferenceEquals(current, group))
                {
                    RefreshGroupList(_selectedGroupIndex);
                    RefreshSummary();
                    return;
                }
                RefreshItemRowOrder(group, item);
                RefreshGroupList(_selectedGroupIndex);
                UpdateAttention(group);
                RefreshSummary();
            }));
        }
        catch (InvalidOperationException)
        {
            _checkedChangePending = false;
            _updatingItems = false;
        }
    }

    private static string NormalizeFriendlyRange(string? text)
    {
        var value = (text ?? string.Empty).Trim();
        if (value is "全部" or "全部页" or "全部工作表") return string.Empty;
        if (value.StartsWith("工作表 ", StringComparison.Ordinal)) return value[4..].Trim();
        if (value.StartsWith("页 ", StringComparison.Ordinal)) return value[2..].Trim();
        return value;
    }

    private void OnItemCellEndEdit(int rowIndex, int columnIndex)
    {
        if (_updatingItems || columnIndex != 4 || _draft is null) return;
        var group = SelectedGroup;
        if (group is null || rowIndex < 0 || rowIndex >= group.Items.Count || rowIndex >= _gridItems.Rows.Count) return;
        var cell = _gridItems.Rows[rowIndex].Cells[4];
        var value = NormalizeFriendlyRange(cell.Value?.ToString());
        var normalized = SetPrintPlanBuilder.NormalizeRange(value);
        group.Items[rowIndex].Range = normalized;
        _draftDirty = true;
        _updatingItems = true;
        try
        {
            if (!Equals(cell.Value?.ToString(), normalized)) cell.Value = normalized;
            _gridItems.InvalidateCell(cell);
        }
        finally
        {
            _updatingItems = false;
        }
        RefreshGroupList(_selectedGroupIndex);
        UpdateAttention(group);
        RefreshSummary();
    }

    private void OnItemCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.ColumnIndex != 4 || e.RowIndex < 0 || e.RowIndex >= _gridItems.Rows.Count) return;
        if (_gridItems.Rows[e.RowIndex].Tag is not SetBatchItemDraft item) return;
        e.Value = SetPrintPlanBuilder.DescribeScope(item.Path, item.Range);
        e.FormattingApplied = true;
    }

    private void MoveItem(int delta)
    {
        var group = SelectedGroup;
        if (group is null || _gridItems.SelectedRows.Count == 0) return;
        var from = _gridItems.SelectedRows[0].Index;
        var to = from + delta;
        if (from < 0 || to < 0 || to >= group.Items.Count || to >= _gridItems.Rows.Count) return;
        if (!group.Items[from].Included || !group.Items[to].Included) return;
        var fromOrder = group.Items[from].SortOrder;
        var toOrder = group.Items[to].SortOrder;
        (group.Items[from], group.Items[to]) = (group.Items[to], group.Items[from]);
        group.Items[to].SortOrder = fromOrder;
        group.Items[from].SortOrder = toOrder;
        var moved = group.Items[to];
        _draftDirty = true;
        PopulateItems(group, moved);
        RefreshGroupList(_selectedGroupIndex);
        UpdateAttention(group);
        RefreshSummary();
    }

    private void ApplySelectedRangeToKind()
    {
        var draft = _draft;
        var group = SelectedGroup;
        if (draft is null || group is null || _gridItems.SelectedRows.Count == 0) return;
        var rowIndex = _gridItems.SelectedRows[0].Index;
        if (rowIndex < 0 || rowIndex >= group.Items.Count) return;
        var item = group.Items[rowIndex];
        if (!SetPrintPlanBuilder.ValidateItem(item.Path, item.Range, out var error))
        {
            MessageBox.Show(this, $"当前项的范围无效：{error}\r\n请先把这一项的范围改正确，再应用到全部同类项。",
                "范围无效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var count = SetBatchPlanner.ApplyRangeToKind(draft, item.Kind, item.Range);
        _draftDirty = true;
        var scope = SetPrintPlanBuilder.DescribeScope(item.Path, item.Range);
        PopulateItems(group, item);
        RefreshGroupList(_selectedGroupIndex);
        UpdateAttention(group);
        RefreshSummary();
        _lblItemHint.Text = $"已把「{scope}」应用到全部 {count} 个 {SetBatchDisplay.KindText(item.Kind)} 项。";
        _lblItemHint.ForeColor = GreenText;
    }

    private void IgnorePendingCandidates()
    {
        var group = SelectedGroup;
        if (group is null) return;
        var cleared = SetBatchPlanner.ResolveAllPendingAsExcluded(group);
        if (cleared == 0) return;
        _draftDirty = true;
        SetBatchPlanner.NormalizeItemOrder(group);
        PopulateItems(group);
        RefreshGroupList(_selectedGroupIndex);
        UpdateAttention(group);
        RefreshSummary();
    }

    private void RefreshSummary()
    {
        if (_draft is null || _draft.Groups.Count == 0)
        {
            var text = _scanError;
            if (string.IsNullOrEmpty(text) && _source == SetBatchSource.Folder && string.IsNullOrEmpty(_folderRoot))
                text = "请选择一个父文件夹，或直接把文件夹/文件拖进窗口，或切回“当前列表”。";
            if (string.IsNullOrEmpty(text) && _source == SetBatchSource.Folder)
                text = _draftDirty ? "清单为空：可继续拖入文件夹/文件或点“添加文件夹…”。" : "没有可打印的套组。";
            if (string.IsNullOrEmpty(text))
                text = _source == SetBatchSource.Custom
                    ? "清单为空：请拖入文件夹/文件，或点“添加文件夹…”“新建空组”。"
                    : "请先往主窗口添加文件、切换到“按文件夹生成”，或直接拖入文件夹/文件。";
            _lblSummary.Text = text + "\r\n添加或选择套组后即可开始打印。";
            _lblSummary.ForeColor = _source == SetBatchSource.Folder && string.IsNullOrEmpty(_folderRoot)
                ? SystemColors.GrayText
                : RedText;
            _btnStart.Enabled = false;
            _btnStart.Text = "开始打印";
            _tip.SetToolTip(_lblSummary, _lblSummary.Text);
            return;
        }

        var errors = 0;
        var includedTotal = 0;
        long occurrences = 0;
        var issueTexts = new List<string>();
        for (var i = 0; i < _draft.Groups.Count; i++)
        {
            var group = _draft.Groups[i];
            var issues = SetBatchPlanner.ValidateGroup(_draft, i, CachedFileExists);
            foreach (var issue in issues.Where(x => x.IsError))
            {
                errors++;
                if (issueTexts.Count < 12)
                    issueTexts.Add($"第 {i + 1} 组「{group.Name}」：{issue.Message}");
            }
            var included = group.Items.Count(x => x.Included);
            includedTotal += included;
            occurrences += (long)included * Math.Clamp(group.Copies, 0, SetPrintPlanBuilder.MaxCopies);
        }
        var valid = errors == 0 && includedTotal > 0;
        _lblSummary.Text = $"共 {_draft.Groups.Count} 组 · {includedTotal} 项 · 预计 {occurrences} 次送印\r\n" +
                           (valid
                               ? "校验通过，可以开始打印"
                               : errors > 0
                                   ? $"{errors} 处需要处理（见左侧红色套组和右侧提示），处理后才能开始"
                                   : "没有勾选任何要打印的文件");
        _lblSummary.ForeColor = valid ? GreenText : RedText;
        _btnStart.Enabled = valid;
        _btnStart.Text = valid ? $"开始打印（{occurrences} 次送印）" : "开始打印";
        var tip = new StringBuilder(_lblSummary.Text.Replace("\r\n", "；"));
        foreach (var message in issueTexts) tip.Append(Environment.NewLine).Append(message);
        if (_draft.Groups.Any(g => g.Notices.Count > 0))
        {
            foreach (var notice in _draft.Groups.SelectMany(g => g.Notices).Distinct().Take(8))
                tip.Append(Environment.NewLine).Append("提示：").Append(notice);
        }
        if (_draft.RootUnused.Count > 0)
            tip.Append(Environment.NewLine).Append($"根目录未参与打印的文件：{_draft.RootUnused.Count} 个");
        _tip.SetToolTip(_lblSummary, tip.ToString());
    }

    private void ConfirmAndClose()
    {
        _gridItems.EndEdit();
        if (_draft is null) return;
        var plan = SetBatchPlanner.BuildPlan(_draft, out var error);
        if (plan is null)
        {
            MessageBox.Show(this, error ?? "清单校验未通过。", "成套打印", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        Plan = plan;
        _allowClose = true;
        DialogResult = DialogResult.OK;
        Close();
    }
}
