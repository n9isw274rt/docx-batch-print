namespace DocxPrint;

/// <summary>规则参数弹窗：字段由 PrintRuleCatalog 的定义动态生成；新规则只需加定义。</summary>
public sealed class RuleParamsForm : Form
{
    private readonly PrintRuleDefinition _definition;
    private readonly List<(RuleField Field, NumericUpDown Input)> _inputs = new();
    private readonly Label _preview;
    private readonly Label _hint;
    private readonly Label _error;
    private readonly Button _ok;

    public Dictionary<string, int> Values { get; private set; }

    public RuleParamsForm(PrintRuleDefinition definition, PrintSchemeSettings scheme)
    {
        _definition = definition;
        Values = definition.Normalize(scheme.Values);

        Text = $"参数 — {scheme.Name}";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;

        var root = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Padding = new Padding(14, 12, 14, 10),
            MinimumSize = new Size(480, 0),
            Margin = new Padding(0),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var title = new Label
        {
            AutoSize = true,
            Text = $"规则类型：{definition.Name}",
            Font = new Font(DefaultFont.FontFamily, DefaultFont.SizeInPoints + 1.5f, FontStyle.Bold),
            Margin = new Padding(0, 0, 0, 4),
        };
        root.Controls.Add(title, 0, 0);
        root.SetColumnSpan(title, 2);

        _hint = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(450, 0),
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, 8),
        };
        root.Controls.Add(_hint, 0, 1);
        root.SetColumnSpan(_hint, 2);

        var row = 2;
        foreach (var field in definition.Fields)
        {
            var label = new Label
            {
                Text = field.Label,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 4, 10, 4),
            };
            var input = new NumericUpDown
            {
                Minimum = field.Min,
                Maximum = field.Max,
                Increment = 1,
                Value = Values[field.Key],
                Width = 96,
                TextAlign = HorizontalAlignment.Right,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 2, 6, 2),
                AccessibleName = field.Label,
            };
            input.MouseWheel += (_, e) =>
            {
                if (e is HandledMouseEventArgs handled) handled.Handled = true;
                var delta = e.Delta > 0 ? input.Increment : -input.Increment;
                input.Value = Math.Clamp(input.Value + delta, input.Minimum, input.Maximum);
            };
            input.ValueChanged += (_, _) => UpdatePreview();

            var unit = new Label
            {
                Text = field.Unit,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 4, 0, 4),
            };
            var cell = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0),
            };
            cell.Controls.Add(input);
            cell.Controls.Add(unit);

            root.Controls.Add(label, 0, row);
            root.Controls.Add(cell, 1, row);
            _inputs.Add((field, input));
            row++;
        }

        _preview = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(450, 0),
            Margin = new Padding(0, 8, 0, 2),
        };
        root.Controls.Add(_preview, 0, row);
        root.SetColumnSpan(_preview, 2);
        row++;

        _error = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(450, 0),
            ForeColor = Color.Firebrick,
            Visible = false,
            Margin = new Padding(0, 2, 0, 2),
        };
        root.Controls.Add(_error, 0, row);
        root.SetColumnSpan(_error, 2);
        row++;

        var footer = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 10, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var reset = new Button
        {
            Text = "恢复默认",
            AutoSize = true,
            Padding = new Padding(10, 2, 10, 2),
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 3, 0, 3),
        };
        reset.Click += (_, _) =>
        {
            foreach (var (field, input) in _inputs) input.Value = Math.Clamp(field.Default, input.Minimum, input.Maximum);
            UpdatePreview();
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
        _ok = new Button
        {
            Text = "确定",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            Margin = new Padding(0, 3, 8, 3),
        };
        _ok.Click += (_, _) =>
        {
            var applied = _definition.ApplyValues(CurrentValues());
            if (applied.Error is not null)
            {
                ShowError(applied.Error);
                return;
            }
            Values = _definition.Normalize(CurrentValues());
            DialogResult = DialogResult.OK;
            Close();
        };
        var cancel = new Button
        {
            Text = "取消",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(0, 3, 0, 3),
        };
        buttons.Controls.Add(_ok);
        buttons.Controls.Add(cancel);
        footer.Controls.Add(reset, 0, 0);
        footer.Controls.Add(buttons, 1, 0);
        root.Controls.Add(footer, 0, row);
        root.SetColumnSpan(footer, 2);

        Controls.Add(root);
        AcceptButton = _ok;
        CancelButton = cancel;
        UpdatePreview();
    }

    private Dictionary<string, int> CurrentValues() =>
        _inputs.ToDictionary(x => x.Field.Key, x => (int)x.Input.Value);

    private void UpdatePreview()
    {
        var values = CurrentValues();
        var applied = _definition.ApplyValues(values);
        _hint.Text = _definition.FormatHint(values);
        _preview.Text = $"当前参数：{applied.Summary}";
        if (applied.Error is not null)
        {
            ShowError(applied.Error);
            _preview.ForeColor = SystemColors.GrayText;
        }
        else
        {
            _error.Visible = false;
            _ok.Enabled = true;
            _preview.ForeColor = Color.FromArgb(0, 80, 160);
        }
    }

    private void ShowError(string message)
    {
        _error.Text = "✗ " + message;
        _error.Visible = true;
        _ok.Enabled = false;
    }
}

/// <summary>「另存为方案」的小输入框：校验非空、长度、重名，不弹额外 MessageBox。</summary>
public sealed class SchemeNameForm : Form
{
    private readonly TextBox _name;
    private readonly Label _error;
    private readonly HashSet<string> _existing;

    public string SchemeName { get; private set; } = string.Empty;

    public SchemeNameForm(IEnumerable<string> existingNames, string suggestedName)
    {
        _existing = new HashSet<string>(existingNames, StringComparer.OrdinalIgnoreCase);
        Text = "另存为方案";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(420, 165);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(14, 12, 14, 10),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var label = new Label
        {
            AutoSize = true,
            Text = "为当前规则和参数起个方案名称：",
            Margin = new Padding(0, 0, 0, 6),
        };
        _name = new TextBox
        {
            Dock = DockStyle.Fill,
            Text = suggestedName,
            MaxLength = 30,
            Margin = new Padding(0, 0, 0, 2),
        };
        _error = new Label
        {
            AutoSize = true,
            ForeColor = Color.Firebrick,
            Visible = false,
            Margin = new Padding(0, 2, 0, 0),
        };
        _name.TextChanged += (_, _) => _error.Visible = false;

        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 8, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        var ok = new Button
        {
            Text = "确定",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            Margin = new Padding(0, 3, 8, 3),
        };
        ok.Click += (_, _) =>
        {
            var name = _name.Text.Trim();
            if (name.Length == 0) { ShowError("方案名称不能为空。"); return; }
            if (name.Length > 24) { ShowError("方案名称最长 24 个字。"); return; }
            if (_existing.Contains(name)) { ShowError("已有同名方案，请换一个名称。"); return; }
            SchemeName = name;
            DialogResult = DialogResult.OK;
            Close();
        };
        var cancel = new Button
        {
            Text = "取消",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(0, 3, 0, 3),
        };
        buttons.Controls.Add(ok);
        buttons.Controls.Add(cancel);
        footer.Controls.Add(buttons, 1, 0);

        root.Controls.Add(label, 0, 0);
        root.Controls.Add(_name, 0, 1);
        root.Controls.Add(_error, 0, 2);
        root.Controls.Add(footer, 0, 3);
        root.RowCount = 4;

        Controls.Add(root);
        AcceptButton = ok;
        CancelButton = cancel;
        Shown += (_, _) => { _name.Focus(); _name.SelectAll(); };
    }

    private void ShowError(string message)
    {
        _error.Text = "✗ " + message;
        _error.Visible = true;
    }
}
