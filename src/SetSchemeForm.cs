namespace DocxPrint;

/// <summary>批量成套方案编辑器：规则只是数据，按项位顺序选择文件并设定默认范围。</summary>
public sealed class SetSchemeForm : Form
{
    private const int ColOrder = 0;
    private const int ColRole = 1;
    private const int ColKind = 2;
    private const int ColInclude = 3;
    private const int ColExclude = 4;
    private const int ColMulti = 5;
    private const int ColRequired = 6;
    private const int ColRange = 7;

    private readonly TextBox _txtName;
    private readonly ComboBox _cboGrouping;
    private readonly NumericUpDown _numCopies;
    private readonly DataGridView _grid;

    public SetScheme Scheme { get; private set; }

    public SetSchemeForm(SetScheme initial)
    {
        Scheme = initial;
        Text = "成套方案规则";
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = true;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(1040, 580), new Size(900, 480));
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        var intro = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 46,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(0x5A, 0x65, 0x72),
            Margin = new Padding(0, 0, 0, 10),
            Text = "项位按顺序打印；一个文件只会归入最先命中的项位。通配符只匹配文件名（忽略大小写）：* 任意串、? 单个字符；留空=不限。\r\n" +
                   "Word/PDF 默认范围填打印页（如 1,3,5-7，留空=全部页）；Excel 填工作表序号（如 1 只打第 1 个工作表，留空=全部）。",
        };

        _txtName = new TextBox
        {
            Dock = DockStyle.Fill,
            MaxLength = SetBatchPlanner.MaxNameLength,
            Margin = new Padding(0, 2, 0, 2),
            AccessibleName = "方案名称",
        };
        _cboGrouping = new ComboBox
        {
            Dock = DockStyle.Fill,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Margin = new Padding(0, 2, 12, 2),
            AccessibleName = "分组方式",
        };
        _cboGrouping.Items.AddRange(SetBatchDisplay.GroupingTexts);
        _numCopies = new NumericUpDown
        {
            Width = 70,
            Minimum = 1,
            Maximum = SetPrintPlanBuilder.MaxCopies,
            Value = 1,
            Margin = new Padding(0, 2, 6, 2),
            AccessibleName = "默认套数",
        };
        var lblName = new Label { Text = "方案名称", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = SystemColors.GrayText, Margin = new Padding(0, 5, 6, 0) };
        var lblGrouping = new Label { Text = "分组方式", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = SystemColors.GrayText, Margin = new Padding(0, 5, 6, 0) };
        var lblCopies = new Label { Text = "默认套数", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = SystemColors.GrayText, Margin = new Padding(8, 5, 6, 0) };
        var lblCopiesUnit = new Label { Text = "套（每组可单独修改）", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = SystemColors.GrayText, Margin = new Padding(0, 5, 0, 0) };

        var fields = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 4,
            RowCount = 2,
            Margin = new Padding(0, 0, 0, 8),
        };
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55f));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45f));
        fields.Controls.Add(lblName, 0, 0);
        fields.Controls.Add(_txtName, 1, 0);
        fields.SetColumnSpan(_txtName, 3);
        fields.Controls.Add(lblGrouping, 0, 1);
        fields.Controls.Add(_cboGrouping, 1, 1);
        fields.Controls.Add(lblCopies, 2, 1);
        var copiesFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
        };
        copiesFlow.Controls.Add(_numCopies);
        copiesFlow.Controls.Add(lblCopiesUnit);
        fields.Controls.Add(copiesFlow, 3, 1);

        _grid = new BufferedDataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            EditMode = DataGridViewEditMode.EditOnEnter,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            EnableHeadersVisualStyles = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
            ColumnHeadersHeight = 32,
            ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single,
            GridColor = Color.FromArgb(0xE6, 0xE9, 0xED),
            ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.FromArgb(0xF3, 0xF5, 0xF7),
                ForeColor = Color.FromArgb(0x3A, 0x45, 0x52),
                SelectionBackColor = Color.FromArgb(0xF3, 0xF5, 0xF7),
                SelectionForeColor = Color.FromArgb(0x3A, 0x45, 0x52),
                Padding = new Padding(4, 0, 4, 0),
            },
            DefaultCellStyle = new DataGridViewCellStyle
            {
                SelectionBackColor = Color.FromArgb(226, 240, 255),
                SelectionForeColor = Color.FromArgb(0x1F, 0x29, 0x33),
                Padding = new Padding(6, 0, 6, 0),
            },
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None,
            RowTemplate = { Height = 38, MinimumHeight = 26 },
            Margin = new Padding(0),
            AccessibleName = "方案项位列表",
        };
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "order",
            HeaderText = "顺序",
            ReadOnly = true,
            FillWeight = 6,
            MinimumWidth = 46,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter },
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "role",
            HeaderText = "项位名",
            FillWeight = 16,
            MinimumWidth = 100,
        });
        _grid.Columns.Add(new DataGridViewComboBoxColumn
        {
            Name = "kind",
            HeaderText = "类型",
            FillWeight = 9,
            MinimumWidth = 68,
            FlatStyle = FlatStyle.Flat,
            DataSource = SetBatchDisplay.SlotKindTexts.ToList(),
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "include",
            HeaderText = "包含通配符（留空=不限）",
            FillWeight = 18,
            MinimumWidth = 120,
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "exclude",
            HeaderText = "排除通配符",
            FillWeight = 14,
            MinimumWidth = 95,
        });
        _grid.Columns.Add(new DataGridViewComboBoxColumn
        {
            Name = "multi",
            HeaderText = "多个命中",
            FillWeight = 11,
            MinimumWidth = 92,
            FlatStyle = FlatStyle.Flat,
            DataSource = SetBatchDisplay.MultiMatchTexts.ToList(),
        });
        _grid.Columns.Add(new DataGridViewCheckBoxColumn
        {
            Name = "required",
            HeaderText = "必需",
            FillWeight = 6,
            MinimumWidth = 46,
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "range",
            HeaderText = "默认范围",
            FillWeight = 11,
            MinimumWidth = 82,
        });
        _grid.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex == ColRequired) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.DataError += (_, e) => e.ThrowException = false;

        Button FitButton(string text, int minWidth = 82)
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
        var btnAdd = FitButton("添加项位");
        btnAdd.AccessibleName = "添加项位";
        btnAdd.Click += (_, _) => AddRow();
        var btnRemove = FitButton("删除项位");
        btnRemove.Click += (_, _) => RemoveRow();
        var btnUp = FitButton("上移");
        btnUp.Margin = new Padding(12, 0, 6, 0);
        btnUp.Click += (_, _) => MoveRow(-1);
        var btnDown = FitButton("下移");
        btnDown.Click += (_, _) => MoveRow(1);
        var leftButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
        };
        leftButtons.Controls.AddRange(new Control[] { btnAdd, btnRemove, btnUp, btnDown });

        var ok = new Button
        {
            Text = "确定",
            AutoSize = false,
            Size = new Size(92, 32),
            TextAlign = ContentAlignment.MiddleCenter,
            Margin = new Padding(0, 0, 8, 0),
        };
        ok.Font = new Font(ok.Font, FontStyle.Bold);
        var cancel = new Button
        {
            Text = "取消",
            AutoSize = false,
            Size = new Size(88, 32),
            TextAlign = ContentAlignment.MiddleCenter,
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(0),
        };
        ok.Click += (_, _) => ConfirmAndClose();
        var rightButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        rightButtons.Controls.Add(ok);
        rightButtons.Controls.Add(cancel);

        var separator = new Panel
        {
            Dock = DockStyle.Fill,
            Height = 1,
            BackColor = Color.FromArgb(0xDD, 0xE2, 0xE8),
            Margin = new Padding(0, 10, 0, 10),
        };
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.Controls.Add(leftButtons, 0, 0);
        footer.Controls.Add(rightButtons, 1, 0);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 5,
            Padding = new Padding(14, 12, 14, 12),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(intro, 0, 0);
        root.Controls.Add(fields, 0, 1);
        root.Controls.Add(_grid, 0, 2);
        root.Controls.Add(separator, 0, 3);
        root.Controls.Add(footer, 0, 4);
        Controls.Add(root);

        CancelButton = cancel;
        AcceptButton = ok;
        LoadData(initial);
        Shown += (_, _) =>
        {
            if (_grid.Rows.Count > 0) _grid.CurrentCell = _grid.Rows[0].Cells[ColRole];
        };
    }

    private void LoadData(SetScheme scheme)
    {
        _txtName.Text = scheme.Name ?? string.Empty;
        var grouping = (int)scheme.Grouping;
        _cboGrouping.SelectedIndex = grouping >= 0 && grouping < _cboGrouping.Items.Count ? grouping : 0;
        _numCopies.Value = Math.Clamp(scheme.DefaultCopies, 1, SetPrintPlanBuilder.MaxCopies);
        _grid.Rows.Clear();
        if (scheme.Slots is null) return;
        foreach (var slot in scheme.Slots)
        {
            var kind = (int)slot.Kind;
            var multi = (int)slot.MultiMatch;
            _grid.Rows.Add(
                (_grid.Rows.Count + 1).ToString(),
                slot.Role ?? string.Empty,
                SetBatchDisplay.SlotKindTexts[Math.Clamp(kind, 0, SetBatchDisplay.SlotKindTexts.Length - 1)],
                slot.IncludePattern ?? string.Empty,
                slot.ExcludePattern ?? string.Empty,
                SetBatchDisplay.MultiMatchTexts[Math.Clamp(multi, 0, SetBatchDisplay.MultiMatchTexts.Length - 1)],
                slot.Required,
                slot.Range ?? string.Empty);
        }
    }

    private void AddRow()
    {
        _grid.EndEdit();
        var index = _grid.Rows.Add(
            (_grid.Rows.Count + 1).ToString(),
            "新项位",
            SetBatchDisplay.SlotKindTexts[(int)SetSlotKind.Word],
            string.Empty,
            string.Empty,
            SetBatchDisplay.MultiMatchTexts[(int)SetSlotMultiMatch.Confirm],
            false,
            string.Empty);
        _grid.CurrentCell = _grid.Rows[index].Cells[ColRole];
        _grid.BeginEdit(true);
    }

    private void RemoveRow()
    {
        _grid.EndEdit();
        if (_grid.CurrentRow is null) return;
        if (_grid.Rows.Count <= 1)
        {
            MessageBox.Show(this, "方案至少要保留一个项位。", "成套方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        var index = _grid.CurrentRow.Index;
        _grid.Rows.RemoveAt(index);
        Renumber();
        if (_grid.Rows.Count > 0)
            _grid.CurrentCell = _grid.Rows[Math.Min(index, _grid.Rows.Count - 1)].Cells[ColRole];
    }

    private void MoveRow(int delta)
    {
        _grid.EndEdit();
        if (_grid.CurrentRow is null) return;
        var from = _grid.CurrentRow.Index;
        var to = from + delta;
        if (to < 0 || to >= _grid.Rows.Count) return;
        var values = _grid.Rows[from].Cells.Cast<DataGridViewCell>().Select(c => c.Value).ToArray();
        _grid.Rows.RemoveAt(from);
        _grid.Rows.Insert(to, values);
        Renumber();
        _grid.CurrentCell = _grid.Rows[to].Cells[ColRole];
    }

    private void Renumber()
    {
        for (var i = 0; i < _grid.Rows.Count; i++)
            _grid.Rows[i].Cells[ColOrder].Value = (i + 1).ToString();
    }

    private void ConfirmAndClose()
    {
        _grid.EndEdit();
        var slots = new List<SetSlotRule>();
        for (var i = 0; i < _grid.Rows.Count; i++)
        {
            var row = _grid.Rows[i];
            var kindText = row.Cells[ColKind].Value?.ToString() ?? string.Empty;
            var multiText = row.Cells[ColMulti].Value?.ToString() ?? string.Empty;
            var kindIndex = Array.IndexOf(SetBatchDisplay.SlotKindTexts, kindText);
            var multiIndex = Array.IndexOf(SetBatchDisplay.MultiMatchTexts, multiText);
            if (kindIndex < 0)
            {
                ShowRowError(i, ColKind, $"第 {i + 1} 行请选择类型。");
                return;
            }
            if (multiIndex < 0)
            {
                ShowRowError(i, ColMulti, $"第 {i + 1} 行请选择多个命中时的处理方式。");
                return;
            }
            slots.Add(new SetSlotRule(
                row.Cells[ColRole].Value?.ToString() ?? string.Empty,
                (SetSlotKind)kindIndex,
                row.Cells[ColInclude].Value?.ToString() ?? string.Empty,
                row.Cells[ColExclude].Value?.ToString() ?? string.Empty,
                (SetSlotMultiMatch)multiIndex,
                Convert.ToBoolean(row.Cells[ColRequired].Value ?? false),
                row.Cells[ColRange].Value?.ToString() ?? string.Empty));
        }
        var groupingIndex = Math.Max(0, _cboGrouping.SelectedIndex);
        var scheme = new SetScheme(_txtName.Text, (SetBatchGrouping)groupingIndex, (int)_numCopies.Value, slots);
        if (!SetBatchPlanner.ValidateScheme(scheme, out var error))
        {
            MessageBox.Show(this, error ?? "方案无效。", "方案规则", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            if (string.IsNullOrWhiteSpace(_txtName.Text)) _txtName.Focus();
            return;
        }
        Scheme = SetBatchPlanner.NormalizeScheme(scheme);
        DialogResult = DialogResult.OK;
        Close();
    }

    private void ShowRowError(int rowIndex, int columnIndex, string message)
    {
        MessageBox.Show(this, message, "方案规则", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        _grid.CurrentCell = _grid.Rows[rowIndex].Cells[columnIndex];
        _grid.BeginEdit(true);
    }
}
