namespace DocxPrint;

/// <summary>
/// 双文件「封面/内容分打」顺序模板编辑器：列表 + 名称 + 顺序模板 + 实时预览。
/// 只改工作副本；点「确定」时统一校验，由调用方保存回 AppSettings。
/// </summary>
public sealed class CoverSequenceManagerForm : Form
{
    private readonly List<CoverSequenceTemplate> _templates;
    private readonly ListBox _list;
    private readonly TextBox _name;
    private readonly TextBox _pattern;
    private readonly Label _preview;
    private readonly Button _delete;
    private bool _loading;

    public CoverSequenceManagerForm(IReadOnlyList<CoverSequenceTemplate>? templates)
    {
        _templates = CloneTemplates(templates);

        Text = "封面/内容输出顺序模板";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(640, 470));

        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(610, 0),
            ForeColor = SystemColors.GrayText,
            Text = "用于「封面/内容分打」。一个「皮」= 1 份封皮，一个「内」= 1 份内容，份数由模板统计。同一文档：皮=第 1 页、内=第 2 页起（至少 2 页）；两个文件：皮=封皮文件、内=内容文件。修改先保存在本页列表，点「确定」才写回设置。",
            Margin = new Padding(0, 0, 0, 8),
        };

        _list = new ListBox
        {
            Dock = DockStyle.Fill,
            IntegralHeight = false,
            HorizontalScrollbar = true,
            Margin = new Padding(0, 0, 10, 0),
        };
        var add = SmallButton("新建");
        _delete = SmallButton("删除");
        add.Click += (_, _) => AddTemplate();
        _delete.Click += (_, _) => DeleteTemplate();

        var listButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0, 6, 0, 0),
        };
        listButtons.Controls.Add(add);
        listButtons.Controls.Add(_delete);

        var left = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0),
        };
        left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.Controls.Add(_list, 0, 0);
        left.Controls.Add(listButtons, 0, 1);

        _name = new TextBox
        {
            Dock = DockStyle.Fill,
            MaxLength = 32,
            AccessibleName = "模板名称",
            Margin = new Padding(0, 2, 0, 6),
        };
        _pattern = new TextBox
        {
            Dock = DockStyle.Fill,
            MaxLength = 1000,
            AccessibleName = "顺序模板",
            Margin = new Padding(0, 2, 0, 6),
        };
        _preview = new Label
        {
            AutoSize = false,
            Dock = DockStyle.Fill,
            Height = 86,
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            Padding = new Padding(6),
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 2, 0, 6),
        };

        var right = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 4,
            Margin = new Padding(0),
        };
        right.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        right.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        Label FieldLabel(string text) => new()
        {
            Text = text,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 5, 10, 4),
        };
        right.Controls.Add(FieldLabel("名称"), 0, 0);
        right.Controls.Add(_name, 1, 0);
        right.Controls.Add(FieldLabel("顺序"), 0, 1);
        right.Controls.Add(_pattern, 1, 1);
        right.Controls.Add(FieldLabel("预览"), 0, 2);
        right.Controls.Add(_preview, 1, 2);

        var syntax = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(390, 0),
            ForeColor = SystemColors.GrayText,
            Text = "写法：皮/封/C = 1 份封皮，内/N = 1 份内容；空格、逗号可忽略。支持 皮3、皮×3、内2，以及分组重复 (皮皮内皮)×3。相邻同类会自动合并成一步 PrintOut。",
            Margin = new Padding(0, 0, 0, 0),
        };
        right.Controls.Add(syntax, 0, 3);
        right.SetColumnSpan(syntax, 2);

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 190f));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        body.Controls.Add(left, 0, 0);
        body.Controls.Add(right, 1, 0);

        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0, 10, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var footerHint = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(600, 0),
            Dock = DockStyle.Fill,
            ForeColor = SystemColors.GrayText,
            Text = "未选择模板时用默认规则：同一文档第 1 页封皮、其余内容（P≥N）；两个文件先补 P−N 份封皮，再循环 N 次（封皮 → 内容）。",
            Margin = new Padding(0, 0, 0, 4),
        };
        var ok = SmallButton("确定");
        ok.Padding = new Padding(14, 2, 14, 2);
        ok.Margin = new Padding(0, 2, 8, 0);
        var cancel = SmallButton("取消");
        cancel.Padding = new Padding(14, 2, 14, 2);
        cancel.DialogResult = DialogResult.Cancel;
        cancel.Margin = new Padding(0, 2, 0, 0);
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
        footer.Controls.Add(footerHint, 0, 0);
        footer.Controls.Add(buttons, 0, 1);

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
        root.Controls.Add(intro, 0, 0);
        root.Controls.Add(body, 0, 1);
        root.Controls.Add(footer, 0, 2);
        Controls.Add(root);

        _list.SelectedIndexChanged += (_, _) => { if (!_loading) LoadSelected(); };
        _name.TextChanged += (_, _) => OnNameChanged();
        _pattern.TextChanged += (_, _) => OnPatternChanged();
        ok.Click += (_, _) => ConfirmAndClose();
        AcceptButton = ok;
        CancelButton = cancel;

        ReloadList(selectIndex: _templates.Count > 0 ? 0 : -1);
    }

    public List<CoverSequenceTemplate> CoverSequenceTemplates => CloneTemplates(_templates);

    private static Button SmallButton(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Padding = new Padding(8, 2, 8, 2),
        Margin = new Padding(0, 0, 6, 0),
    };

    private static List<CoverSequenceTemplate> CloneTemplates(IReadOnlyList<CoverSequenceTemplate>? source) =>
        (source ?? Array.Empty<CoverSequenceTemplate>())
            .Where(t => t is not null)
            .Select(t => new CoverSequenceTemplate { Id = t.Id ?? string.Empty, Name = t.Name ?? string.Empty, Pattern = t.Pattern ?? string.Empty })
            .ToList();

    private static string DisplayName(string? name) =>
        string.IsNullOrWhiteSpace(name) ? "（未命名）" : name.Trim();

    private void ReloadList(string? selectId = null, int selectIndex = -1)
    {
        _loading = true;
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var template in _templates) _list.Items.Add(DisplayName(template.Name));
        _list.EndUpdate();

        var index = selectId is null ? -1 : _templates.FindIndex(t => string.Equals(t.Id, selectId, StringComparison.Ordinal));
        if (index < 0 && _templates.Count > 0)
            index = Math.Clamp(selectIndex < 0 ? 0 : selectIndex, 0, _templates.Count - 1);
        _list.SelectedIndex = index;
        _loading = false;
        LoadSelected();
    }

    private void LoadSelected()
    {
        var index = _list.SelectedIndex;
        var has = index >= 0 && index < _templates.Count;
        _loading = true;
        _name.Enabled = _pattern.Enabled = _delete.Enabled = has;
        _name.Text = has ? _templates[index].Name : string.Empty;
        _pattern.Text = has ? _templates[index].Pattern : string.Empty;
        _loading = false;
        UpdatePreview();
    }

    private void OnNameChanged()
    {
        if (_loading) return;
        var index = _list.SelectedIndex;
        if (index < 0 || index >= _templates.Count) return;
        _templates[index].Name = _name.Text;
        var display = DisplayName(_name.Text);
        if (!string.Equals(_list.Items[index]?.ToString(), display, StringComparison.Ordinal))
        {
            _loading = true;
            _list.Items[index] = display;
            _loading = false;
        }
        UpdatePreview();
    }

    private void OnPatternChanged()
    {
        if (_loading) return;
        var index = _list.SelectedIndex;
        if (index < 0 || index >= _templates.Count) return;
        _templates[index].Pattern = _pattern.Text;
        UpdatePreview();
    }

    private string? NameProblem(int index)
    {
        var name = (_templates[index].Name ?? string.Empty).Trim();
        if (name.Length == 0) return "模板名称不能为空。";
        for (var i = 0; i < _templates.Count; i++)
        {
            if (i == index) continue;
            if (string.Equals((_templates[i].Name ?? string.Empty).Trim(), name, StringComparison.OrdinalIgnoreCase))
                return $"模板名称「{name}」重复；请改成唯一名称。";
        }
        return null;
    }

    private void UpdatePreview()
    {
        var index = _list.SelectedIndex;
        if (index < 0 || index >= _templates.Count)
        {
            _preview.ForeColor = SystemColors.GrayText;
            _preview.Text = "还没有自定义模板。点左侧「新建」添加；不选择模板时使用内置默认规则。";
            return;
        }

        var nameProblem = NameProblem(index);
        var plan = CoverSequenceParser.Parse(_templates[index].Pattern, out var patternError);
        if (plan is null)
        {
            _preview.ForeColor = Color.Firebrick;
            _preview.Text = "模板有误：" + patternError + (nameProblem is null ? string.Empty : "\r\n" + nameProblem);
            return;
        }

        var text = $"输出步骤：{CoverSequenceParser.DescribeSteps(plan.Steps)}\r\n封皮 {plan.CoverCopies} 份、内容 {plan.ContentCopies} 份（实际页数按各自文件页数计算）。";
        if (nameProblem is not null)
        {
            _preview.ForeColor = Color.Firebrick;
            _preview.Text = text + "\r\n" + nameProblem;
        }
        else
        {
            _preview.ForeColor = Color.DarkGreen;
            _preview.Text = text;
        }
    }

    private void AddTemplate()
    {
        var name = "新顺序";
        var suffix = 2;
        while (_templates.Any(t => string.Equals((t.Name ?? string.Empty).Trim(), name, StringComparison.OrdinalIgnoreCase)))
            name = $"新顺序 {suffix++}";
        var template = new CoverSequenceTemplate
        {
            Id = Guid.NewGuid().ToString("N"),
            Name = name,
            Pattern = "皮内皮内",
        };
        _templates.Add(template);
        ReloadList(selectId: template.Id);
        _name.Focus();
        _name.SelectAll();
    }

    private void DeleteTemplate()
    {
        var index = _list.SelectedIndex;
        if (index < 0 || index >= _templates.Count) return;
        _templates.RemoveAt(index);
        ReloadList(selectIndex: _templates.Count == 0 ? -1 : Math.Min(index, _templates.Count - 1));
    }

    private void ConfirmAndClose()
    {
        var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < _templates.Count; i++)
        {
            var template = _templates[i];
            if (string.IsNullOrWhiteSpace(template.Id))
                template.Id = Guid.NewGuid().ToString("N");
            template.Name = (template.Name ?? string.Empty).Trim();
            template.Pattern = (template.Pattern ?? string.Empty).Trim();
            if (template.Name.Length == 0)
            {
                ShowEditorError(i, "模板名称不能为空。", _name);
                return;
            }
            if (!seenNames.Add(template.Name))
            {
                ShowEditorError(i, $"模板名称「{template.Name}」重复；请改成唯一名称。", _name);
                return;
            }
            if (CoverSequenceParser.Parse(template.Pattern, out var error) is null)
            {
                ShowEditorError(i, $"顺序模板「{template.Name}」有误：{error}", _pattern);
                return;
            }
        }
        DialogResult = DialogResult.OK;
        Close();
    }

    private void ShowEditorError(int index, string message, Control focus)
    {
        _loading = true;
        _list.SelectedIndex = index;
        _loading = false;
        LoadSelected();
        MessageBox.Show(this, message, "顺序模板", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        focus.Focus();
    }
}
