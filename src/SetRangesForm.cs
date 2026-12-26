namespace DocxPrint;

/// <summary>成套打印：逐项设置本项目实际打印范围。Word/PDF 是页，Excel 是工作表序号；留空=全部。</summary>
public sealed class SetRangesForm : Form
{
    private readonly List<string> _paths;
    private readonly List<string> _ranges;
    private readonly DataGridView _grid;
    private readonly Label _rowHint;

    public IReadOnlyList<string> Ranges => _ranges;

    public SetRangesForm(IReadOnlyList<string> paths, IReadOnlyList<string>? currentRanges)
    {
        _paths = paths.ToList();
        _ranges = _paths.Select((_, i) => SetPrintPlanBuilder.NormalizeRange(
            currentRanges is not null && i < currentRanges.Count ? currentRanges[i] : null)).ToList();

        Text = "成套打印范围";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(760, 430);
        MinimumSize = new Size(680, 380);
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        var intro = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 46,
            TextAlign = ContentAlignment.MiddleLeft,
            Text = "以下每项都是「一套」里的一个打印顺序项。双击“本次范围”单元格修改：\r\n" +
                   "Word / PDF 填打印页（如 1,3,5-7）；Excel 填工作表序号（如 1 只打第 1 个工作表）；留空=该项全部。",
            Margin = new Padding(0, 0, 0, 8),
        };

        _grid = new DataGridView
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
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None,
            Margin = new Padding(0),
            AccessibleName = "成套打印每项范围",
        };
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "顺序",
            ReadOnly = true,
            FillWeight = 12,
            MinimumWidth = 48,
            DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter },
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "文件（按当前列表顺序）",
            ReadOnly = true,
            FillWeight = 63,
            MinimumWidth = 220,
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "范围按",
            ReadOnly = true,
            FillWeight = 25,
            MinimumWidth = 112,
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "本次范围（留空=全部）",
            ReadOnly = false,
            FillWeight = 35,
            MinimumWidth = 160,
        });
        for (var i = 0; i < _paths.Count; i++)
        {
            var path = _paths[i];
            PrintFileKinds.TryGetKind(path, out var kind);
            var unit = kind == PrintFileKind.Spreadsheet ? "工作表序号" : "打印页";
            var row = _grid.Rows.Add(i + 1, Path.GetFileName(path), unit, _ranges[i]);
            _grid.Rows[row].Tag = path;
        }

        _rowHint = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 34,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 6, 0, 4),
            Text = "选中一行查看该文件的范围写法。",
        };

        var ok = new Button
        {
            Text = "确定",
            AutoSize = true,
            MinimumSize = new Size(80, 0),
            Margin = new Padding(0, 0, 8, 0),
        };
        var cancel = new Button
        {
            Text = "取消",
            AutoSize = true,
            MinimumSize = new Size(80, 0),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(0),
        };
        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        buttons.Controls.Add(ok);
        buttons.Controls.Add(cancel);

        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.Controls.Add(_rowHint, 0, 0);
        footer.Controls.Add(buttons, 1, 0);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(12, 10, 12, 10),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(intro, 0, 0);
        root.Controls.Add(_grid, 0, 1);
        root.Controls.Add(_rowHint, 0, 2);
        root.Controls.Add(buttons, 0, 3);
        Controls.Add(root);

        _grid.SelectionChanged += (_, _) => UpdateRowHint();
        _grid.CellValueChanged += (_, e) => { if (e.RowIndex >= 0) UpdateRowHint(); };
        _grid.CellEndEdit += (_, e) =>
        {
            if (e.RowIndex < 0) return;
            var cell = _grid.Rows[e.RowIndex].Cells[3];
            var normalized = SetPrintPlanBuilder.NormalizeRange(cell.Value?.ToString());
            if (!Equals(cell.Value?.ToString(), normalized)) cell.Value = normalized;
            _ranges[e.RowIndex] = normalized;
            UpdateRowHint();
        };
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        ok.Click += (_, _) => ConfirmAndClose();
        CancelButton = cancel;
        AcceptButton = ok;
        Shown += (_, _) =>
        {
            if (_grid.Rows.Count > 0 && _grid.Rows[0].Cells[3] is DataGridViewCell cell)
                _grid.CurrentCell = cell;
            UpdateRowHint();
        };
    }

    private void UpdateRowHint()
    {
        if (_grid.CurrentRow is not { Index: var index } row || index < 0 || index >= _paths.Count)
        {
            _rowHint.Text = "选中一行查看该文件的范围写法。";
            return;
        }
        var path = _paths[index];
        PrintFileKinds.TryGetKind(path, out var kind);
        var current = SetPrintPlanBuilder.NormalizeRange(row.Cells[3].Value?.ToString());
        _rowHint.Text = kind == PrintFileKind.Spreadsheet
            ? $"第 {index + 1} 项 Excel：按工作表序号，整表打印；留空=全部工作表，当前：{SetPrintPlanBuilder.DescribeScope(path, current)}。例：1 只打第 1 个工作表。"
            : $"第 {index + 1} 项 {(kind == PrintFileKind.Pdf ? "PDF" : "Word")}：按打印页；留空=全部页，当前：{SetPrintPlanBuilder.DescribeScope(path, current)}。例：1,3,5-7。";
    }

    private void ConfirmAndClose()
    {
        _grid.EndEdit();
        for (var i = 0; i < _paths.Count; i++)
        {
            var value = SetPrintPlanBuilder.NormalizeRange(_grid.Rows[i].Cells[3].Value?.ToString());
            if (!SetPrintPlanBuilder.ValidateItem(_paths[i], value, out var error))
            {
                MessageBox.Show(this, error, "范围无效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _grid.CurrentCell = _grid.Rows[i].Cells[3];
                _grid.BeginEdit(true);
                return;
            }
            _ranges[i] = value;
        }
        DialogResult = DialogResult.OK;
        Close();
    }
}
