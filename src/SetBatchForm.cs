using System.Text;

namespace DocxPrint;

/// <summary>
/// 批量成套打印的预检/校对窗口：源文件夹 + 规则方案 → 可编辑草稿（勾选、调序、范围、套数）
/// → 确认后返回冻结的 SetBatchPlan。这里不打印、不启动 WPS/PDF/COM。
/// </summary>
public sealed class SetBatchForm : Form
{
    private readonly SetSchemeStore _store;
    private readonly TextBox _txtRoot;
    private readonly ComboBox _cboScheme;
    private readonly Label _lblSchemeInfo;
    private readonly Label _lblGroupsHeader;
    private readonly DataGridView _gridGroups;
    private readonly Label _lblGroupHeader;
    private readonly Button _btnGroupUp;
    private readonly Button _btnGroupDown;
    private readonly DataGridView _gridItems;
    private readonly Button _btnItemUp;
    private readonly Button _btnItemDown;
    private readonly Label _lblUnused;
    private readonly Button _btnAddUnused;
    private readonly ListView _listUnused;
    private readonly Label _lblGroupIssues;
    private readonly Label _lblSummary;
    private readonly Button _btnStart;
    private readonly ToolTip _tip = new();

    private List<SetScheme> _library = new();
    private SetScheme _scheme;
    private SetBatchDraft? _draft;
    private string? _loadWarning;
    private bool _updatingScheme;
    private bool _updatingGroups;
    private bool _updatingItems;

    public SetBatchPlan? Plan { get; private set; }

    public SetBatchForm(string? initialFolder) : this(initialFolder, new SetSchemeStore()) { }

    public SetBatchForm(string? initialFolder, SetSchemeStore store)
    {
        _store = store;
        _scheme = SetBatchPlanner.CreateStarterScheme();

        Text = "批量成套打印";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimizeBox = false;
        MaximizeBox = true;
        ShowInTaskbar = false;
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(1100, 700);
        MinimumSize = new Size(960, 600);
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        Button SmallButton(string text) => new()
        {
            Text = text,
            AutoSize = true,
            MinimumSize = new Size(68, 0),
            Margin = new Padding(0, 0, 6, 0),
        };
        Label AutoLabel(string text) => new()
        {
            Text = text,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 4, 6, 0),
        };

        // ---------- 顶部：源文件夹 / 方案 ----------
        _txtRoot = new TextBox
        {
            Dock = DockStyle.Fill,
            PlaceholderText = "选择父文件夹，或输入后按回车",
            Margin = new Padding(0, 2, 8, 2),
            AccessibleName = "源文件夹",
        };
        _txtRoot.KeyDown += (_, e) =>
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;
            Rescan();
        };
        var btnBrowse = SmallButton("浏览…");
        btnBrowse.Margin = new Padding(0);
        btnBrowse.Click += (_, _) => BrowseRoot();
        var rootRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 4),
        };
        rootRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        rootRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        rootRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        rootRow.Controls.Add(AutoLabel("源文件夹"), 0, 0);
        rootRow.Controls.Add(_txtRoot, 1, 0);
        rootRow.Controls.Add(btnBrowse, 2, 0);

        _cboScheme = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 220,
            Margin = new Padding(0, 2, 8, 2),
            AccessibleName = "成套方案",
        };
        _cboScheme.SelectedIndexChanged += (_, _) => OnSchemeSelectionChanged();
        var btnNewScheme = SmallButton("新建…");
        btnNewScheme.Click += (_, _) => NewScheme();
        var btnEditScheme = SmallButton("编辑…");
        btnEditScheme.Click += (_, _) => EditScheme();
        var btnDeleteScheme = SmallButton("删除");
        btnDeleteScheme.Click += (_, _) => DeleteScheme();
        var btnImportScheme = SmallButton("导入方案…");
        btnImportScheme.Click += (_, _) => ImportScheme();
        var btnExportScheme = SmallButton("导出方案…");
        btnExportScheme.Margin = new Padding(0);
        btnExportScheme.Click += (_, _) => ExportScheme();
        var schemeButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = new Padding(0),
        };
        schemeButtons.Controls.AddRange(new Control[]
        {
            btnNewScheme, btnEditScheme, btnDeleteScheme, btnImportScheme, btnExportScheme,
        });
        var schemeRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 2),
        };
        schemeRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        schemeRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        schemeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        schemeRow.Controls.Add(AutoLabel("规则方案"), 0, 0);
        schemeRow.Controls.Add(_cboScheme, 1, 0);
        schemeRow.Controls.Add(schemeButtons, 2, 0);

        _lblSchemeInfo = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 20,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, 6),
        };
        var top = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 3,
            Margin = new Padding(0),
        };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        top.Controls.Add(rootRow, 0, 0);
        top.Controls.Add(schemeRow, 0, 1);
        top.Controls.Add(_lblSchemeInfo, 0, 2);

        // ---------- 左侧：套组列表 ----------
        _lblGroupsHeader = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 22,
            TextAlign = ContentAlignment.MiddleLeft,
            Text = "套组（0）",
            Margin = new Padding(0, 0, 0, 3),
        };
        _gridGroups = new DataGridView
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
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { WrapMode = DataGridViewTriState.False },
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None,
            Margin = new Padding(0),
            AccessibleName = "套组列表",
        };
        _gridGroups.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "group",
            HeaderText = "套组（来源文件夹）",
            ReadOnly = true,
            FillWeight = 44,
            MinimumWidth = 100,
        });
        _gridGroups.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "copies",
            HeaderText = "套数",
            FillWeight = 14,
            MinimumWidth = 50,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter },
        });
        _gridGroups.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "count",
            HeaderText = "项数",
            ReadOnly = true,
            FillWeight = 14,
            MinimumWidth = 50,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter },
        });
        _gridGroups.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "status",
            HeaderText = "状态",
            ReadOnly = true,
            FillWeight = 28,
            MinimumWidth = 68,
        });
        _gridGroups.SelectionChanged += (_, _) => { if (!_updatingGroups) ShowSelectedGroup(); };
        _gridGroups.CellEndEdit += (_, e) => OnGroupCellEndEdit(e.RowIndex, e.ColumnIndex);
        _gridGroups.DataError += (_, e) => e.ThrowException = false;
        var left = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0, 0, 10, 0),
        };
        left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        left.Controls.Add(_lblGroupsHeader, 0, 0);
        left.Controls.Add(_gridGroups, 0, 1);

        // ---------- 右侧：当前组的项、未采用文件、提示 ----------
        _lblGroupHeader = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 22,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Text = "未选择套组",
            Margin = new Padding(0, 0, 6, 0),
        };
        _btnGroupUp = SmallButton("组上移");
        _btnGroupUp.Margin = new Padding(0, 0, 4, 0);
        _btnGroupUp.Click += (_, _) => MoveGroup(-1);
        _btnGroupDown = SmallButton("组下移");
        _btnGroupDown.Margin = new Padding(0);
        _btnGroupDown.Click += (_, _) => MoveGroup(1);
        var groupHeader = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 3),
        };
        groupHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        groupHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        groupHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        groupHeader.Controls.Add(_lblGroupHeader, 0, 0);
        groupHeader.Controls.Add(_btnGroupUp, 1, 0);
        groupHeader.Controls.Add(_btnGroupDown, 2, 0);

        _gridItems = new DataGridView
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
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { WrapMode = DataGridViewTriState.False },
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None,
            Margin = new Padding(0),
            AccessibleName = "当前套组的打印项",
        };
        _gridItems.Columns.Add(new DataGridViewCheckBoxColumn
        {
            Name = "include",
            HeaderText = "打印",
            FillWeight = 6,
            MinimumWidth = 64,
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "order",
            HeaderText = "顺序",
            ReadOnly = true,
            FillWeight = 6,
            MinimumWidth = 64,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter },
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "file",
            HeaderText = "文件（悬停看完整路径）",
            ReadOnly = true,
            FillWeight = 38,
            MinimumWidth = 150,
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "kind",
            HeaderText = "类型",
            ReadOnly = true,
            FillWeight = 8,
            MinimumWidth = 50,
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "range",
            HeaderText = "范围",
            FillWeight = 14,
            MinimumWidth = 96,
        });
        _gridItems.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "note",
            HeaderText = "说明",
            ReadOnly = true,
            FillWeight = 28,
            MinimumWidth = 110,
        });
        _gridItems.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_gridItems.IsCurrentCellDirty) _gridItems.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _gridItems.CellValueChanged += (_, e) => OnItemCellValueChanged(e.RowIndex, e.ColumnIndex);
        _gridItems.CellEndEdit += (_, e) => OnItemCellEndEdit(e.RowIndex, e.ColumnIndex);
        _gridItems.SelectionChanged += (_, _) => UpdateItemButtons();
        _gridItems.DataError += (_, e) => e.ThrowException = false;

        _btnItemUp = SmallButton("项上移");
        _btnItemUp.Click += (_, _) => MoveItem(-1);
        _btnItemDown = SmallButton("项下移");
        _btnItemDown.Click += (_, _) => MoveItem(1);
        var itemHint = new Label
        {
            AutoSize = true,
            Text = "勾选=打印；可改范围；未勾选/未采用的不打印。",
            ForeColor = SystemColors.GrayText,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(6, 4, 0, 0),
            AutoEllipsis = true,
        };
        var itemButtons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = new Padding(0, 4, 0, 4),
        };
        itemButtons.Controls.Add(_btnItemUp);
        itemButtons.Controls.Add(_btnItemDown);
        itemButtons.Controls.Add(itemHint);

        _lblUnused = new Label
        {
            AutoSize = true,
            Text = "未采用文件（0）",
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 4, 8, 0),
        };
        _btnAddUnused = SmallButton("加入所选到本组末尾");
        _btnAddUnused.Margin = new Padding(0);
        _btnAddUnused.Enabled = false;
        _btnAddUnused.Click += (_, _) => AddSelectedUnused();
        var unusedHeader = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = new Padding(0),
        };
        unusedHeader.Controls.Add(_lblUnused);
        unusedHeader.Controls.Add(_btnAddUnused);

        _listUnused = new ListView
        {
            Dock = DockStyle.Fill,
            View = View.Details,
            FullRowSelect = true,
            MultiSelect = true,
            HideSelection = false,
            BorderStyle = BorderStyle.FixedSingle,
            ShowItemToolTips = true,
            Margin = new Padding(0),
            AccessibleName = "未采用文件列表",
        };
        _listUnused.Columns.Add("文件名", 340);
        _listUnused.Columns.Add("未采用原因", 360);
        _listUnused.Resize += (_, _) =>
        {
            LayoutUnusedColumns();
            if (_listUnused.IsHandleCreated)
            {
                try { BeginInvoke(new Action(() => { if (!_listUnused.IsDisposed) LayoutUnusedColumns(); })); }
                catch (InvalidOperationException) { }
            }
        };
        _listUnused.SelectedIndexChanged += (_, _) => UpdateUnusedButton();
        _listUnused.ItemActivate += (_, _) => AddSelectedUnused();

        _lblGroupIssues = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 34,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 4, 0, 0),
            Text = "选择套组后显示校验结果。",
        };

        var right = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 6,
            Margin = new Padding(0),
        };
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 58f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 42f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.Controls.Add(groupHeader, 0, 0);
        right.Controls.Add(_gridItems, 0, 1);
        right.Controls.Add(itemButtons, 0, 2);
        right.Controls.Add(unusedHeader, 0, 3);
        right.Controls.Add(_listUnused, 0, 4);
        right.Controls.Add(_lblGroupIssues, 0, 5);

        var main = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 6, 0, 6),
        };
        main.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 37f));
        main.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 63f));
        main.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        main.Controls.Add(left, 0, 0);
        main.Controls.Add(right, 1, 0);

        // ---------- 底部：汇总 + 取消/开始 ----------
        _lblSummary = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 38,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            Text = "请选择源文件夹。",
            Margin = new Padding(0, 0, 8, 0),
        };
        var btnCancel = new Button
        {
            Text = "取消",
            AutoSize = true,
            MinimumSize = new Size(84, 0),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(0, 0, 8, 0),
        };
        _btnStart = new Button
        {
            Text = "开始打印",
            AutoSize = true,
            MinimumSize = new Size(100, 0),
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

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(12, 10, 12, 10),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(top, 0, 0);
        root.Controls.Add(main, 0, 1);
        root.Controls.Add(bottom, 0, 2);
        Controls.Add(root);
        CancelButton = btnCancel;

        LoadLibrary();
        if (!string.IsNullOrWhiteSpace(initialFolder) && Directory.Exists(initialFolder))
            _txtRoot.Text = initialFolder;
        Rescan();
        Shown += (_, _) =>
        {
            if (!string.IsNullOrEmpty(_loadWarning))
                MessageBox.Show(this, _loadWarning, "方案库提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            if (!string.IsNullOrEmpty(_txtRoot.Text) && _draft is null) _txtRoot.Focus();
        };
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _tip.Dispose();
        base.Dispose(disposing);
    }

    private void LoadLibrary()
    {
        var loaded = _store.LoadLibrary();
        _library = loaded.Schemes.ToList();
        _loadWarning = loaded.Warning;
        _updatingScheme = true;
        _cboScheme.Items.Clear();
        if (_library.Count == 0)
        {
            _scheme = SetBatchPlanner.CreateStarterScheme();
            _cboScheme.Items.Add(_scheme.Name + "（未保存）");
            _cboScheme.SelectedIndex = 0;
        }
        else
        {
            foreach (var scheme in _library) _cboScheme.Items.Add(scheme.Name);
            _cboScheme.SelectedIndex = 0;
            _scheme = _library[0];
        }
        _updatingScheme = false;
        RefreshSchemeInfo();
    }

    private void RefreshSchemeInfo()
    {
        var unsaved = _library.Count == 0 || !_library.Any(s => string.Equals(s.Name, _scheme.Name, StringComparison.OrdinalIgnoreCase));
        var text = $"{SetBatchDisplay.GroupingText(_scheme.Grouping)} · 默认 {_scheme.DefaultCopies} 套 · {_scheme.Slots.Count} 个项位" +
                   (unsaved ? " · 当前方案尚未保存到方案库" : string.Empty);
        _lblSchemeInfo.Text = text;
        _tip.SetToolTip(_lblSchemeInfo, "规则方案只保存分组、项位和默认范围/套数，不保存源文件夹路径。点“编辑…”修改规则；套数可在左侧每组单独改。");
    }

    private void OnSchemeSelectionChanged()
    {
        if (_updatingScheme || _library.Count == 0) return;
        var index = _cboScheme.SelectedIndex;
        if (index < 0 || index >= _library.Count) return;
        _scheme = _library[index];
        RefreshSchemeInfo();
        Rescan();
    }

    private void SelectSchemeInCombo(string name)
    {
        _updatingScheme = true;
        _cboScheme.Items.Clear();
        foreach (var scheme in _library) _cboScheme.Items.Add(scheme.Name);
        var index = _library.FindIndex(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        _cboScheme.SelectedIndex = index >= 0 ? index : (_library.Count > 0 ? 0 : -1);
        _updatingScheme = false;
        if (_library.Count > 0) _scheme = _library[Math.Max(0, index)];
        RefreshSchemeInfo();
    }

    private void BrowseRoot()
    {
        using var dlg = new FolderBrowserDialog
        {
            Description = "选择包含若干委托单子文件夹的父文件夹（每个子文件夹各成一套）",
            ShowNewFolderButton = false,
            SelectedPath = Directory.Exists(_txtRoot.Text.Trim()) ? _txtRoot.Text.Trim() : string.Empty,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        _txtRoot.Text = dlg.SelectedPath;
        Rescan();
    }

    private void Rescan()
    {
        var root = _txtRoot.Text.Trim();
        _draft = null;
        if (root.Length == 0)
        {
            RebuildGroupGrid();
            SetScanSummary("请选择源文件夹。", isError: false);
            return;
        }
        try
        {
            _draft = SetBatchPlanner.Scan(root, _scheme);
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            RebuildGroupGrid();
            SetScanSummary("扫描失败：" + ex.Message, isError: true);
            return;
        }
        RebuildGroupGrid();
    }

    private void SetScanSummary(string text, bool isError)
    {
        _lblSummary.Text = text;
        _lblSummary.ForeColor = isError ? Color.Firebrick : SystemColors.GrayText;
        _tip.SetToolTip(_lblSummary, text);
        _btnStart.Enabled = false;
    }

    private void RebuildGroupGrid()
    {
        _updatingGroups = true;
        _gridGroups.Rows.Clear();
        if (_draft is not null)
        {
            foreach (var group in _draft.Groups)
            {
                var rowIndex = _gridGroups.Rows.Add(group.Name, group.Copies.ToString(), string.Empty, string.Empty);
                _gridGroups.Rows[rowIndex].Cells[0].ToolTipText = group.Directory;
            }
        }
        _updatingGroups = false;
        _lblGroupsHeader.Text = $"套组（{_draft?.Groups.Count ?? 0}）";
        if (_draft is not null && _draft.Groups.Count > 0) SelectGroup(0);
        else
        {
            ShowSelectedGroup();
        }
        RefreshAllGroupStatuses();
        RefreshGroupIssueLabel();
        RefreshSummary();
    }

    private int SelectedGroupIndex => _gridGroups.SelectedRows.Count > 0 ? _gridGroups.SelectedRows[0].Index : -1;

    private void SelectGroup(int index)
    {
        if (_gridGroups.Rows.Count == 0) return;
        var clamped = Math.Clamp(index, 0, _gridGroups.Rows.Count - 1);
        _updatingGroups = true;
        _gridGroups.ClearSelection();
        _gridGroups.CurrentCell = _gridGroups.Rows[clamped].Cells[0];
        _gridGroups.Rows[clamped].Selected = true;
        _updatingGroups = false;
        ShowSelectedGroup();
    }

    private SetBatchGroupDraft? SelectedGroup
    {
        get
        {
            var index = SelectedGroupIndex;
            return _draft is not null && index >= 0 && index < _draft.Groups.Count ? _draft.Groups[index] : null;
        }
    }

    private void ShowSelectedGroup()
    {
        var group = SelectedGroup;
        if (_draft is null || group is null)
        {
            _lblGroupHeader.Text = "未选择套组";
            _tip.SetToolTip(_lblGroupHeader, null);
            _btnGroupUp.Enabled = false;
            _btnGroupDown.Enabled = false;
            _updatingItems = true;
            _gridItems.Rows.Clear();
            _updatingItems = false;
            _listUnused.Items.Clear();
            _lblUnused.Text = "未采用文件（0）";
            _btnAddUnused.Enabled = false;
            _lblGroupIssues.Text = "选择套组后显示校验结果。";
            _lblGroupIssues.ForeColor = SystemColors.GrayText;
            _tip.SetToolTip(_lblGroupIssues, _lblGroupIssues.Text);
            UpdateItemButtons();
            if (_draft is not null) RefreshSummary();
            return;
        }
        var index = SelectedGroupIndex;
        _lblGroupHeader.Text = $"第 {index + 1}/{_draft.Groups.Count} 组：{group.Name}（{group.Copies} 套）";
        _tip.SetToolTip(_lblGroupHeader, group.Directory);
        _btnGroupUp.Enabled = index > 0;
        _btnGroupDown.Enabled = index < _draft.Groups.Count - 1;
        PopulateItems(group);
        PopulateUnused(group);
        RefreshGroupIssueLabel();
    }

    private void PopulateItems(SetBatchGroupDraft group)
    {
        _updatingItems = true;
        _gridItems.Rows.Clear();
        var order = 0;
        foreach (var item in group.Items)
        {
            var orderText = item.Included ? (++order).ToString() : "—";
            var rowIndex = _gridItems.Rows.Add(item.Included, orderText, item.FileName,
                SetBatchDisplay.KindText(item.Kind), item.Range, ItemNote(item));
            var row = _gridItems.Rows[rowIndex];
            row.Tag = item;
            row.Cells[2].ToolTipText = item.Path;
            row.Cells[5].ToolTipText = ItemNote(item);
            ApplyItemStyle(row, item);
        }
        _updatingItems = false;
        if (_gridItems.Rows.Count > 0) _gridItems.ClearSelection();
        UpdateItemButtons();
    }

    private void RefreshItemRows(SetBatchGroupDraft group)
    {
        if (_gridItems.Rows.Count != group.Items.Count) return;
        _updatingItems = true;
        var order = 0;
        for (var i = 0; i < group.Items.Count; i++)
        {
            var item = group.Items[i];
            var row = _gridItems.Rows[i];
            var orderText = item.Included ? (++order).ToString() : "—";
            row.Cells[1].Value = orderText;
            row.Cells[4].Value = item.Range;
            row.Cells[5].Value = ItemNote(item);
            row.Cells[5].ToolTipText = ItemNote(item);
            ApplyItemStyle(row, item);
        }
        _updatingItems = false;
    }

    private void ApplyItemStyle(DataGridViewRow row, SetBatchItemDraft item)
    {
        row.DefaultCellStyle.ForeColor = !item.Included
            ? SystemColors.GrayText
            : item.PendingDecision ? Color.FromArgb(146, 64, 14) : SystemColors.ControlText;
    }

    private static string ItemNote(SetBatchItemDraft item)
    {
        if (item.Manual) return "手动加入";
        if (item.PendingDecision)
            return $"项位「{item.SlotRole}」有多个候选：勾选=打印，不勾=不打印";
        return $"项位「{item.SlotRole}」{(item.Required ? " · 必需" : " · 可选")}";
    }

    private void PopulateUnused(SetBatchGroupDraft group)
    {
        _listUnused.BeginUpdate();
        _listUnused.Items.Clear();
        foreach (var unused in group.Unused)
        {
            var item = new ListViewItem(unused.FileName) { Tag = unused, ToolTipText = unused.Path + "\r\n" + unused.Reason };
            item.SubItems.Add(unused.Reason);
            _listUnused.Items.Add(item);
        }
        _listUnused.EndUpdate();
        _lblUnused.Text = $"未采用文件（{group.Unused.Count}）";
        _btnAddUnused.Enabled = false;
        LayoutUnusedColumns();
        _tip.SetToolTip(_lblUnused, "规则未选用的文件不会打印；可在这里选中后手动加入本组末尾，或回到方案规则调整包含/排除条件。");
    }

    private void LayoutUnusedColumns()
    {
        if (_listUnused.Columns.Count < 2) return;
        var width = Math.Max(200, _listUnused.ClientSize.Width - 40);
        var first = Math.Max(130, (int)(width * 0.54));
        _listUnused.Columns[0].Width = first;
        _listUnused.Columns[1].Width = Math.Max(120, width - first);
    }

    private void UpdateUnusedButton()
    {
        _btnAddUnused.Enabled = _listUnused.SelectedItems.Count > 0;
    }

    private void UpdateItemButtons()
    {
        var group = SelectedGroup;
        var hasSelection = _gridItems.SelectedRows.Count > 0 && group is not null;
        var index = _gridItems.SelectedRows.Count > 0 ? _gridItems.SelectedRows[0].Index : -1;
        _btnItemUp.Enabled = hasSelection && index > 0;
        _btnItemDown.Enabled = hasSelection && group is not null && index >= 0 && index < group.Items.Count - 1;
    }

    private void OnItemCellValueChanged(int rowIndex, int columnIndex)
    {
        if (_updatingItems || columnIndex != 0 || _draft is null) return;
        var group = SelectedGroup;
        if (group is null || rowIndex < 0 || rowIndex >= group.Items.Count || rowIndex >= _gridItems.Rows.Count) return;
        var item = group.Items[rowIndex];
        item.Included = Convert.ToBoolean(_gridItems.Rows[rowIndex].Cells[0].Value ?? false);
        if (item.Included) item.PendingDecision = false;
        RefreshItemRows(group);
        RefreshAfterGroupEdit();
    }

    private void OnItemCellEndEdit(int rowIndex, int columnIndex)
    {
        if (_updatingItems || columnIndex != 4 || _draft is null) return;
        var group = SelectedGroup;
        if (group is null || rowIndex < 0 || rowIndex >= group.Items.Count || rowIndex >= _gridItems.Rows.Count) return;
        var cell = _gridItems.Rows[rowIndex].Cells[4];
        var value = SetPrintPlanBuilder.NormalizeRange(cell.Value?.ToString());
        group.Items[rowIndex].Range = value;
        if (!Equals(cell.Value?.ToString(), value))
        {
            _updatingItems = true;
            cell.Value = value;
            _updatingItems = false;
        }
        RefreshAfterGroupEdit();
    }

    private void OnGroupCellEndEdit(int rowIndex, int columnIndex)
    {
        if (_updatingGroups || columnIndex != 1 || _draft is null || rowIndex < 0 || rowIndex >= _draft.Groups.Count) return;
        var group = _draft.Groups[rowIndex];
        var cell = _gridGroups.Rows[rowIndex].Cells[1];
        if (!int.TryParse(cell.Value?.ToString()?.Trim(), out var copies) || copies < 1 || copies > SetPrintPlanBuilder.MaxCopies)
        {
            MessageBox.Show(this, $"套数必须在 1–{SetPrintPlanBuilder.MaxCopies} 之间。", "套数", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            copies = group.Copies;
        }
        group.Copies = copies;
        _updatingGroups = true;
        cell.Value = copies.ToString();
        _updatingGroups = false;
        RefreshAfterGroupEdit();
    }

    private void RefreshAfterGroupEdit()
    {
        var group = SelectedGroup;
        var index = SelectedGroupIndex;
        if (group is not null && _draft is not null)
        {
            _lblGroupHeader.Text = $"第 {index + 1}/{_draft.Groups.Count} 组：{group.Name}（{group.Copies} 套）";
            if (index >= 0 && index < _gridGroups.Rows.Count)
            {
                var row = _gridGroups.Rows[index];
                _updatingGroups = true;
                row.Cells[1].Value = group.Copies.ToString();
                _updatingGroups = false;
            }
        }
        RefreshAllGroupStatuses();
        RefreshGroupIssueLabel();
        RefreshSummary();
        UpdateItemButtons();
    }

    private void RefreshAllGroupStatuses()
    {
        if (_draft is null) return;
        _updatingGroups = true;
        for (var i = 0; i < _draft.Groups.Count && i < _gridGroups.Rows.Count; i++)
        {
            var issues = SetBatchPlanner.ValidateGroup(_draft, i);
            var errorCount = issues.Count(issue => issue.IsError);
            var warningCount = issues.Count - errorCount;
            var row = _gridGroups.Rows[i];
            var group = _draft.Groups[i];
            row.Cells[0].Value = group.Name;
            row.Cells[1].Value = group.Copies.ToString();
            row.Cells[2].Value = group.Items.Count(item => item.Included).ToString();
            row.Cells[3].Value = errorCount > 0 ? $"{errorCount} 个错误" : warningCount > 0 ? $"{warningCount} 条提示" : "就绪";
            row.Cells[3].Style.ForeColor = errorCount > 0
                ? Color.Firebrick
                : warningCount > 0 ? Color.FromArgb(146, 64, 14) : Color.FromArgb(0, 110, 60);
        }
        _updatingGroups = false;
    }

    private void RefreshGroupIssueLabel()
    {
        var group = SelectedGroup;
        var index = SelectedGroupIndex;
        if (_draft is null || group is null || index < 0)
        {
            _lblGroupIssues.Text = "选择套组后显示校验结果。";
            _lblGroupIssues.ForeColor = SystemColors.GrayText;
            _tip.SetToolTip(_lblGroupIssues, null);
            return;
        }
        var issues = SetBatchPlanner.ValidateGroup(_draft, index);
        var errors = issues.Where(i => i.IsError).Select(i => i.Message).Distinct().ToList();
        var warnings = issues.Where(i => !i.IsError).Select(i => i.Message).Distinct().ToList();
        if (errors.Count == 0 && warnings.Count == 0)
        {
            _lblGroupIssues.Text = "本组校验通过。";
            _lblGroupIssues.ForeColor = Color.FromArgb(0, 110, 60);
            _tip.SetToolTip(_lblGroupIssues, _lblGroupIssues.Text);
            return;
        }
        var parts = new List<string>();
        if (errors.Count > 0) parts.Add("错误：" + string.Join("；", errors));
        if (warnings.Count > 0) parts.Add("提示：" + string.Join("；", warnings));
        var full = string.Join(Environment.NewLine, parts);
        _lblGroupIssues.Text = full.Replace(Environment.NewLine, "  ");
        _lblGroupIssues.ForeColor = errors.Count > 0 ? Color.Firebrick : Color.FromArgb(146, 64, 14);
        _tip.SetToolTip(_lblGroupIssues, full);
    }

    private void RefreshSummary()
    {
        if (_draft is null)
        {
            _btnStart.Enabled = false;
            return;
        }
        var includedTotal = 0;
        long occurrences = 0;
        var errorCount = 0;
        var warningCount = 0;
        var issueTexts = new List<string>();
        for (var i = 0; i < _draft.Groups.Count; i++)
        {
            var group = _draft.Groups[i];
            var issues = SetBatchPlanner.ValidateGroup(_draft, i);
            foreach (var issue in issues)
            {
                if (issue.IsError) errorCount++;
                else warningCount++;
                if (issueTexts.Count < 12)
                    issueTexts.Add($"第 {i + 1} 组「{group.Name}」：{issue.Message}");
            }
            var included = group.Items.Count(item => item.Included);
            includedTotal += included;
            occurrences += (long)included * Math.Clamp(group.Copies, 0, SetPrintPlanBuilder.MaxCopies);
        }

        var sb = new StringBuilder();
        if (_draft.Groups.Count == 0)
        {
            sb.Append(_draft.Notices.FirstOrDefault() ?? "没有可打印的套组。");
        }
        else
        {
            sb.Append($"共 {_draft.Groups.Count} 组 · {includedTotal} 项 · 预计 {occurrences} 次送印");
            if (errorCount > 0) sb.Append($" · {errorCount} 个错误待处理（见左侧红色套组）");
            else if (warningCount > 0) sb.Append($" · {warningCount} 条提示");
            else sb.Append(" · 校验通过");
        }
        _lblSummary.Text = sb.ToString();
        _lblSummary.ForeColor = errorCount > 0 || _draft.Groups.Count == 0 ? Color.Firebrick : Color.FromArgb(0, 90, 50);
        _btnStart.Enabled = _draft.Groups.Count > 0 && errorCount == 0;

        var tip = new StringBuilder(sb.ToString());
        foreach (var notice in _draft.Notices) tip.Append(Environment.NewLine).Append("提示：").Append(notice);
        foreach (var message in issueTexts) tip.Append(Environment.NewLine).Append(message);
        if (errorCount + warningCount > issueTexts.Count)
            tip.Append(Environment.NewLine).Append($"……另有 {errorCount + warningCount - issueTexts.Count} 条校验提示");
        if (_draft.RootUnused.Count > 0)
        {
            tip.Append(Environment.NewLine).Append("根目录未参与打印的文件：");
            foreach (var file in _draft.RootUnused.Take(8)) tip.Append(Environment.NewLine).Append("  ").Append(file.FileName);
        }
        _tip.SetToolTip(_lblSummary, tip.ToString());
    }

    private void MoveGroup(int delta)
    {
        if (_draft is null) return;
        var index = SelectedGroupIndex;
        var target = index + delta;
        if (index < 0 || target < 0 || target >= _draft.Groups.Count) return;
        (_draft.Groups[index], _draft.Groups[target]) = (_draft.Groups[target], _draft.Groups[index]);
        RebuildGroupGrid();
        SelectGroup(target);
        RefreshSummary();
    }

    private void MoveItem(int delta)
    {
        var group = SelectedGroup;
        if (group is null || _gridItems.SelectedRows.Count == 0) return;
        var from = _gridItems.SelectedRows[0].Index;
        var to = from + delta;
        if (from < 0 || to < 0 || to >= group.Items.Count) return;
        (group.Items[from], group.Items[to]) = (group.Items[to], group.Items[from]);
        PopulateItems(group);
        if (to >= 0 && to < _gridItems.Rows.Count)
        {
            _updatingItems = true;
            _gridItems.ClearSelection();
            _gridItems.CurrentCell = _gridItems.Rows[to].Cells[2];
            _gridItems.Rows[to].Selected = true;
            _updatingItems = false;
        }
        UpdateItemButtons();
        RefreshAfterGroupEdit();
    }

    private void AddSelectedUnused()
    {
        var group = SelectedGroup;
        if (group is null || _listUnused.SelectedItems.Count == 0) return;
        var selected = _listUnused.SelectedItems.Cast<ListViewItem>()
            .Select(listItem => listItem.Tag as SetBatchUnusedFile)
            .Where(unused => unused is not null)
            .Select(unused => unused!)
            .ToList();
        var added = 0;
        foreach (var unused in selected)
        {
            if (group.Items.Any(item => string.Equals(item.Path, unused.Path, StringComparison.OrdinalIgnoreCase))) continue;
            group.Items.Add(new SetBatchItemDraft
            {
                Path = unused.Path,
                Kind = unused.Kind,
                Included = true,
                Range = string.Empty,
                Manual = true,
                SlotIndex = -1,
            });
            group.Unused.Remove(unused);
            added++;
        }
        if (added == 0) return;
        PopulateItems(group);
        if (_gridItems.Rows.Count > 0)
        {
            var last = _gridItems.Rows.Count - 1;
            _updatingItems = true;
            _gridItems.ClearSelection();
            _gridItems.CurrentCell = _gridItems.Rows[last].Cells[2];
            _gridItems.Rows[last].Selected = true;
            _updatingItems = false;
        }
        PopulateUnused(group);
        UpdateItemButtons();
        RefreshAfterGroupEdit();
    }

    private void NewScheme()
    {
        var starter = SetBatchPlanner.CreateStarterScheme();
        starter = starter with { Name = SetSchemeStore.MakeUniqueName("新方案", _library.Select(s => s.Name)) };
        using var dlg = new SetSchemeForm(starter);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        CommitScheme(dlg.Scheme, originalName: null);
    }

    private void EditScheme()
    {
        using var dlg = new SetSchemeForm(_scheme);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var originalName = _library.Any(s => string.Equals(s.Name, _scheme.Name, StringComparison.OrdinalIgnoreCase))
            ? _scheme.Name
            : null;
        CommitScheme(dlg.Scheme, originalName);
    }

    private void CommitScheme(SetScheme edited, string? originalName)
    {
        if (!SetBatchPlanner.ValidateScheme(edited, out var error))
        {
            MessageBox.Show(this, error ?? "方案无效。", "方案规则", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        edited = SetBatchPlanner.NormalizeScheme(edited);
        var existingIndex = _library.FindIndex(s => string.Equals(s.Name, edited.Name, StringComparison.OrdinalIgnoreCase));
        var originalIndex = originalName is null
            ? -1
            : _library.FindIndex(s => string.Equals(s.Name, originalName, StringComparison.OrdinalIgnoreCase));
        if (existingIndex >= 0 && existingIndex != originalIndex)
        {
            if (MessageBox.Show(this, $"方案库中已存在同名方案「{edited.Name}」。是否替换它？", "方案重名",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
        }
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
        try
        {
            _store.SaveLibrary(list);
        }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "保存方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        _library = list;
        SelectSchemeInCombo(edited.Name);
        Rescan();
    }

    private void DeleteScheme()
    {
        var index = _library.FindIndex(s => string.Equals(s.Name, _scheme.Name, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            MessageBox.Show(this, "当前方案尚未保存到方案库，没有可删除的本地方案。", "删除方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (_library.Count <= 1)
        {
            MessageBox.Show(this, "方案库至少保留一个方案。", "删除方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (MessageBox.Show(this, $"确定删除方案「{_library[index].Name}」吗？", "删除方案",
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
        SelectSchemeInCombo(_library[Math.Min(index, _library.Count - 1)].Name);
        Rescan();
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
        SelectSchemeInCombo(imported.Name);
        Rescan();
        MessageBox.Show(this, $"已导入方案「{imported.Name}」。", "导入方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void ExportScheme()
    {
        if (!SetBatchPlanner.ValidateScheme(_scheme, out var error))
        {
            MessageBox.Show(this, error ?? "方案无效。", "导出方案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        using var dlg = new SaveFileDialog
        {
            Title = "导出成套方案",
            Filter = "成套方案 (*.set-scheme.json)|*.set-scheme.json|JSON 文件 (*.json)|*.json",
            FileName = SetSchemeStore.SuggestExportFileName(_scheme.Name),
            AddExtension = true,
            OverwritePrompt = true,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            _store.Export(_scheme, dlg.FileName);
            MessageBox.Show(this, $"方案已导出：\r\n{dlg.FileName}", "导出方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (SetSchemeStoreException ex)
        {
            MessageBox.Show(this, ex.Message, "导出方案失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void ConfirmAndClose()
    {
        _gridItems.EndEdit();
        _gridGroups.EndEdit();
        if (_draft is null) return;
        var plan = SetBatchPlanner.BuildPlan(_draft, out var error);
        if (plan is null)
        {
            MessageBox.Show(this, error ?? "清单校验未通过。", "批量成套打印", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        Plan = plan;
        DialogResult = DialogResult.OK;
        Close();
    }
}
