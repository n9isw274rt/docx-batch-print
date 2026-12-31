using System.Drawing.Drawing2D;

namespace DocxPrint;

/// <summary>
/// 「说明」窗口：模式演示（默认，纯内存示例）、本次打印核对（按真实列表只读估算）、常见问题。
/// 不启动 WPS/PDF、不打印、不修改设置；核对文件在页签内后台读取。
/// </summary>
public sealed class InstructionForm : Form
{
    private static readonly ModeDemoKind[] DemoKinds =
        { ModeDemoKind.Daily, ModeDemoKind.Cover, ModeDemoKind.PageGrouped, ModeDemoKind.Set };
    private static readonly string[] DemoLabels =
        { "日常打印", "封面/内容分打", "封皮按页分打", "成套打印" };

    private static readonly (string Question, string Answer)[] FaqItems =
    {
        ("这些打印方式怎么选？",
         "日常打印：一批文件按列表顺序逐份打。成套打印：把多个文件当成一套，整套重复，适合打印后人工装订。封面/内容分打：第 1 页是封皮、其余是内容，封皮份数不少于内容份数。封皮按页分打：前几页封皮每页各自印多份，再把剩余页整份重复。可以在「模式演示」里拨参数直接看效果。"),
        ("为什么页数可能不准？",
         "PDF 读取文件里的实际页数；DOCX 用的是文件属性里的页数，编辑后可能没更新；Excel 只统计工作表数，不按物理页估算。最终以 WPS / Excel 打开后的排版为准。"),
        ("点了停止，为什么打印机还在出纸？",
         "「停止」只停止后续提交，不取消已经送到 Windows 打印队列的作业。已经送出的那份会打完，后面的不再送；如果在等待队列时取消，会提示未确认队列清空并保留列表。"),
        ("为什么全部打完了，列表还在？",
         "只有所有文件都成功、没有告警，并且打印期间列表没有增删，才会自动清空。有失败、告警、取消或只选了部分文件时，列表会保留，方便核对后重试；日志仍可查看。"),
        ("Excel 的「页范围」怎么填？",
         "Excel 按工作表序号，不按物理页：填 2 表示第 2 张工作表，填 1,3 表示第 1、3 张；每张表整表打印。留空表示全部工作表。Word / PDF 才是按打印页选择。"),
        ("提示找不到 WPS 或 PDF 工具怎么办？",
         "程序会按 Windows 默认打开程序和本机已安装组件自动检测。确认已安装 WPS / Word 和 PDF-XChange Editor；仍不可用时，到「设置 → 打印与队列 → 工具 → 外部工具…」查看检测结果或手动指定。PDF 只支持 PDF-XChange Editor。"),
        ("为什么显示可打印，实际却没出纸？",
         "「可打印」只是根据 Windows 后台和打印机自身状态给出的参考，不保证某一份作业一定出纸。共享打印机、其他电脑的作业、缺纸 / 卡纸或驱动问题都可能影响出纸；详情和打印链路诊断在「设置 → 打印与队列 → 工具 → 打印机详情…」。"),
    };

    private readonly int _currentModeIndex;
    private readonly IReadOnlyList<string> _paths;
    private readonly PrintPreviewInput? _previewInput;
    private readonly TabControl _tabs;
    private readonly ToolTip _tip = new();

    private readonly Font _titleFont;
    private readonly Font _sectionFont;
    private readonly Font _summaryFont;
    private readonly Font _faqBoldFont;
    private readonly Font _faqRegularFont;

    private readonly Button[] _modeButtons = new Button[4];
    private readonly TableLayoutPanel[] _paramPanels = new TableLayoutPanel[4];
    private readonly Label _paramTitle;
    private readonly Label _ruleLabel;
    private readonly Label _explanationLabel;
    private readonly Label _warnLabel;
    private readonly Label _demoTip;
    private readonly LinkLabel _detailLink;

    private readonly Panel _leftScroll;
    private readonly TableLayoutPanel _paramStack;
    private readonly Label _summaryLabel;
    private readonly Panel _resultScroll;
    private readonly TableLayoutPanel _resultStack;

    private readonly NumericUpDown _dailyCopies;
    private readonly CheckBox _dailyPartial;
    private readonly CheckBox _coverTwoFiles;
    private readonly NumericUpDown _coverP;
    private readonly NumericUpDown _coverN;
    private readonly ComboBox _coverTemplate;
    private readonly NumericUpDown _coverPages;
    private readonly NumericUpDown _pagePages;
    private readonly NumericUpDown _pageK;
    private readonly NumericUpDown _pageP;
    private readonly NumericUpDown _pageN;
    private readonly NumericUpDown _setCopies;

    private readonly Label _checkStatus;
    private readonly Panel _checkBody;
    private readonly RichTextBox _checkText;
    private readonly Panel _checkPlaceholder;
    private readonly Label _checkPlaceholderTitle;
    private readonly Label _checkPlaceholderBody;
    private readonly Button _btnCopyCheck;
    private readonly RichTextBox _faqBox;

    private ModeDemoKind _demoKind;
    private bool _syncingParams;
    private bool _demoNeedsRefresh = true;
    private bool _checkUnavailable;
    private bool _checkStarted;
    private bool _checkReady;

    public InstructionForm(int currentModeIndex, IReadOnlyList<string>? paths = null, PrintPreviewInput? previewInput = null)
    {
        _currentModeIndex = Math.Clamp(currentModeIndex, 0, 3);
        _paths = paths?.Where(p => !string.IsNullOrWhiteSpace(p)).ToList() ?? new List<string>();
        _previewInput = previewInput;
        _demoKind = KindForMode(_currentModeIndex);

        Text = "说明";
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(900, 640), new Size(740, 540));
        BackColor = UiTheme.Canvas;
        ForeColor = UiTheme.TextPrimary;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        _titleFont = new Font(Font.FontFamily, Font.SizeInPoints + 4f, FontStyle.Bold);
        _sectionFont = new Font(Font.FontFamily, Font.SizeInPoints + 0.5f, FontStyle.Bold);
        _summaryFont = new Font(Font.FontFamily, Font.SizeInPoints + 0.5f, FontStyle.Bold);
        _faqBoldFont = new Font(Font, FontStyle.Bold);
        _faqRegularFont = new Font(Font, FontStyle.Regular);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(14, 10, 14, 10),
            BackColor = UiTheme.Canvas,
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0, 0, 0, 6),
            BackColor = UiTheme.Canvas,
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        header.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var title = new Label
        {
            Text = "说明",
            AutoSize = true,
            Font = _titleFont,
            ForeColor = UiTheme.TextPrimary,
            BackColor = UiTheme.Canvas,
            Margin = new Padding(0, 0, 0, 2),
        };
        var subtitle = new Label
        {
            Text = "先用「模式演示」看懂四种打印方式；「本次核对」按当前文件和设置估算；「常见问题」收集了最容易踩的坑。演示和核对都不会打印或改动设置。",
            AutoSize = true,
            MaximumSize = new Size(840, 0),
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Canvas,
            Margin = new Padding(0),
        };
        header.Controls.Add(title, 0, 0);
        header.Controls.Add(subtitle, 0, 1);

        _tabs = new TabControl
        {
            Dock = DockStyle.Fill,
            Padding = new Point(16, 6),
            Margin = new Padding(0),
        };
        var demoPage = new TabPage("模式演示") { BackColor = UiTheme.Canvas, Padding = new Padding(2) };
        var checkPage = new TabPage("本次核对") { BackColor = UiTheme.Canvas, Padding = new Padding(2) };
        var faqPage = new TabPage("常见问题") { BackColor = UiTheme.Canvas, Padding = new Padding(2) };
        _tabs.TabPages.AddRange(new[] { demoPage, checkPage, faqPage });

        // 字段先声明/赋值，构建方法里初始化其余子控件。
        _paramTitle = new Label
        {
            Text = "示例参数",
            AutoSize = true,
            Font = _sectionFont,
            ForeColor = UiTheme.TextPrimary,
            BackColor = UiTheme.Surface,
        };
        _ruleLabel = WrapLabel("", UiTheme.TextPrimary);
        _explanationLabel = WrapLabel("", UiTheme.TextSecondary);
        _explanationLabel.Visible = false;
        _warnLabel = WrapLabel("", UiTheme.Warning);
        _warnLabel.BackColor = UiTheme.WarningSoft;
        _warnLabel.Padding = new Padding(7, 5, 7, 5);
        _warnLabel.Visible = false;
        _demoTip = WrapLabel("只影响本页演示，不会改动真实打印设置。", UiTheme.TextSecondary);
        _detailLink = new LinkLabel
        {
            Text = "详细说明 ▾",
            AutoSize = true,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0, 2, 0, 0),
        };
        UiTheme.StyleLink(_detailLink);
        _detailLink.LinkClicked += OnDetailLinkClicked;

        _dailyCopies = DemoNumber(2, 1, 4);
        _dailyPartial = DemoCheck("示例页范围填 2-3（默认全部页）");
        _coverTwoFiles = DemoCheck("两个文件（封皮.docx + 内容.docx）");
        _coverP = DemoNumber(4, 1, 4);
        _coverN = DemoNumber(3, 1, 4);
        _coverTemplate = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 150,
            Margin = new Padding(0, 2, 0, 3),
        };
        _coverTemplate.Items.AddRange(new object[] { "默认规则", "6皮3内（3-2-1）" });
        _coverTemplate.SelectedIndex = 0;
        _coverPages = DemoNumber(5, 2, 8);
        _pagePages = DemoNumber(5, 2, 8);
        _pageK = DemoNumber(3, 1, 7);
        _pageP = DemoNumber(4, 1, 4);
        _pageN = DemoNumber(1, 1, 3);
        _setCopies = DemoNumber(2, 1, 3);
        BuildParamPanels();
        WireDemoEvents();

        _summaryLabel = new Label
        {
            AutoSize = false,
            Height = 38,
            Dock = DockStyle.Top,
            ForeColor = UiTheme.TextPrimary,
            BackColor = UiTheme.Surface,
            Font = _summaryFont,
            TextAlign = ContentAlignment.MiddleLeft,
            Margin = new Padding(0, 0, 0, 4),
            AutoEllipsis = false,
        };
        _resultScroll = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0, 4, 0, 0),
        };
        _resultStack = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Top,
            ColumnCount = 2,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        _resultStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        _resultStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        _resultScroll.Controls.Add(_resultStack);

        _leftScroll = new Panel
        {
            Dock = DockStyle.Fill,
            AutoScroll = true,
            BackColor = UiTheme.Surface,
            Padding = new Padding(14, 12, 14, 12),
            Margin = new Padding(0, 0, 10, 0),
        };
        _paramStack = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Top,
            ColumnCount = 1,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        _paramStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _leftScroll.Controls.Add(_paramStack);

        BuildDemoPage(demoPage);

        _checkStatus = new Label
        {
            AutoSize = false,
            Height = 40,
            Dock = DockStyle.Top,
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0, 0, 0, 4),
        };
        _checkText = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            BackColor = UiTheme.Surface,
            ForeColor = UiTheme.TextPrimary,
            DetectUrls = false,
            WordWrap = true,
            HideSelection = false,
            ScrollBars = RichTextBoxScrollBars.Vertical,
            Visible = true,
            TabStop = false,
            Margin = new Padding(0),
        };
        _checkPlaceholder = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Surface, Visible = false };
        _checkPlaceholderTitle = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(520, 0),
            Font = _summaryFont,
            ForeColor = UiTheme.TextPrimary,
            BackColor = UiTheme.Surface,
            TextAlign = ContentAlignment.MiddleCenter,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0, 0, 0, 6),
        };
        _checkPlaceholderBody = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(520, 0),
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Surface,
            TextAlign = ContentAlignment.MiddleCenter,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0),
        };
        BuildCheckPlaceholderLayout();
        _btnCopyCheck = new Button
        {
            Text = "复制核对结果",
            AutoSize = true,
            Padding = new Padding(10, 3, 10, 3),
            Enabled = false,
            Margin = new Padding(8, 0, 0, 0),
        };
        UiTheme.StyleButton(_btnCopyCheck);
        _btnCopyCheck.Click += (_, _) => CopyCheckReport();
        _checkBody = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Surface, Margin = new Padding(0) };
        _checkBody.Controls.Add(_checkText);
        _checkBody.Controls.Add(_checkPlaceholder);
        BuildCheckPage(checkPage);

        _faqBox = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            BackColor = UiTheme.Surface,
            ForeColor = UiTheme.TextPrimary,
            DetectUrls = false,
            WordWrap = true,
            HideSelection = false,
            ScrollBars = RichTextBoxScrollBars.Vertical,
            TabStop = false,
            Margin = new Padding(0),
        };
        BuildFaqPage(faqPage);

        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 8, 0, 0),
            BackColor = UiTheme.Canvas,
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var footerHint = new Label
        {
            AutoSize = true,
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Canvas,
            Text = "只读：不会打印、不会启动 WPS / PDF，也不会改动设置。",
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 8, 0),
        };
        var close = new Button
        {
            Text = "关闭",
            AutoSize = true,
            MinimumSize = new Size(88, 0),
            Padding = new Padding(14, 3, 14, 3),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(0),
        };
        UiTheme.StyleButton(close);
        footer.Controls.Add(footerHint, 0, 0);
        footer.Controls.Add(close, 1, 0);

        root.Controls.Add(header, 0, 0);
        root.Controls.Add(_tabs, 0, 1);
        root.Controls.Add(footer, 0, 2);
        Controls.Add(root);
        AcceptButton = close;
        CancelButton = close;

        SelectDemoKind(_demoKind, refresh: false);
        _tabs.SelectedIndexChanged += (_, _) =>
        {
            if (_tabs.SelectedIndex == 0 && _demoNeedsRefresh) RefreshDemo();
            else if (_tabs.SelectedIndex == 1 && !_checkUnavailable) EnsureCheckReport();
        };
        Shown += (_, _) =>
        {
            UpdateWrapWidths();
            RefreshDemo();
            if (_tabs.SelectedIndex == 1 && !_checkUnavailable) EnsureCheckReport();
        };
        DpiChanged += (_, _) =>
        {
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (IsDisposed) return;
                    UpdateWrapWidths();
                    RefreshDemo();
                    if (_explanationLabel.Visible) _paramStack.PerformLayout();
                }));
            }
            catch (InvalidOperationException) { }
        };
    }

    private ModeDemoKind KindForMode(int modeIndex) => modeIndex switch
    {
        1 => ModeDemoKind.Cover,
        2 => ModeDemoKind.PageGrouped,
        3 => ModeDemoKind.Set,
        _ => ModeDemoKind.Daily,
    };

    private Label WrapLabel(string text, Color color) => new()
    {
        Text = text,
        AutoSize = true,
        MaximumSize = new Size(220, 0),
        ForeColor = color,
        BackColor = UiTheme.Surface,
        Margin = new Padding(0, 0, 0, 4),
    };

    private static NumericUpDown DemoNumber(int value, int min, int max) => new()
    {
        Minimum = min,
        Maximum = max,
        Value = value,
        Width = 72,
        TextAlign = HorizontalAlignment.Right,
        Anchor = AnchorStyles.Left,
        Margin = new Padding(0, 2, 0, 3),
    };

    private static CheckBox DemoCheck(string text) => new()
    {
        Text = text,
        AutoSize = true,
        BackColor = UiTheme.Surface,
        ForeColor = UiTheme.TextPrimary,
        Margin = new Padding(0, 2, 0, 4),
    };

    private void BuildParamPanels()
    {
        _paramPanels[(int)ModeDemoKind.Daily] = MakeParamPanel(
            ("每份文件的份数", _dailyCopies), (null, _dailyPartial));
        _paramPanels[(int)ModeDemoKind.Cover] = MakeParamPanel(
            (null, _coverTwoFiles), ("示例文档页数", _coverPages), ("封皮份数 P", _coverP),
            ("内容份数 N", _coverN), ("顺序模板", _coverTemplate));
        _paramPanels[(int)ModeDemoKind.PageGrouped] = MakeParamPanel(
            ("示例总页数", _pagePages), ("封皮页数 K", _pageK), ("每页封皮 P 份", _pageP), ("内容 N 份", _pageN));
        _paramPanels[(int)ModeDemoKind.Set] = MakeParamPanel(("示例套数", _setCopies));
    }

    private static TableLayoutPanel MakeParamPanel(params (string? Label, Control Control)[] rows)
    {
        var panel = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Top,
            ColumnCount = 2,
            RowCount = 0,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        foreach (var (label, control) in rows)
        {
            var row = panel.RowCount++;
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            control.Anchor = AnchorStyles.Left;
            control.BackColor = UiTheme.Surface;
            if (label is null)
            {
                panel.Controls.Add(control, 0, row);
                panel.SetColumnSpan(control, 2);
            }
            else
            {
                var l = new Label
                {
                    Text = label,
                    AutoSize = true,
                    ForeColor = UiTheme.TextSecondary,
                    BackColor = UiTheme.Surface,
                    Anchor = AnchorStyles.Left,
                    Margin = new Padding(0, 5, 8, 4),
                };
                panel.Controls.Add(l, 0, row);
                panel.Controls.Add(control, 1, row);
            }
        }
        return panel;
    }

    private void WireDemoEvents()
    {
        EventHandler OnChange(Action? after = null) => (_, _) =>
        {
            if (_syncingParams) return;
            _syncingParams = true;
            try { after?.Invoke(); }
            finally { _syncingParams = false; }
            RefreshDemo();
        };

        _dailyCopies.ValueChanged += OnChange();
        _dailyPartial.CheckedChanged += OnChange();
        _coverTwoFiles.CheckedChanged += OnChange();
        _coverTemplate.SelectedIndexChanged += OnChange(() =>
        {
            var custom = _coverTemplate.SelectedIndex == 1;
            _coverP.Enabled = !custom;
            _coverN.Enabled = !custom;
        });
        _coverPages.ValueChanged += OnChange();
        _coverP.ValueChanged += OnChange(() =>
        {
            _coverN.Maximum = _coverP.Value;
            if (_coverN.Value > _coverP.Value) _coverN.Value = _coverP.Value;
        });
        _coverN.ValueChanged += OnChange();
        _pagePages.ValueChanged += OnChange(() =>
        {
            _pageK.Maximum = Math.Max(1, _pagePages.Value - 1);
            if (_pageK.Value > _pageK.Maximum) _pageK.Value = _pageK.Maximum;
        });
        _pageK.ValueChanged += OnChange();
        _pageP.ValueChanged += OnChange();
        _pageN.ValueChanged += OnChange();
        _setCopies.ValueChanged += OnChange();
    }

    private void OnDetailLinkClicked(object? sender, LinkLabelLinkClickedEventArgs e)
    {
        _explanationLabel.Visible = !_explanationLabel.Visible;
        _detailLink.Text = _explanationLabel.Visible ? "收起详细说明 ▴" : "详细说明 ▾";
        _paramStack.PerformLayout();
    }

    private void BuildDemoPage(TabPage page)
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = UiTheme.Canvas,
            Padding = new Padding(0, 8, 0, 0),
            Margin = new Padding(0),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        var modeRow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = true,
            BackColor = UiTheme.Canvas,
            Margin = new Padding(0, 0, 0, 8),
            Padding = new Padding(0),
        };
        for (var i = 0; i < DemoKinds.Length; i++)
        {
            var kind = DemoKinds[i];
            var button = new Button
            {
                Text = DemoLabels[i],
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlatStyle = FlatStyle.Flat,
                UseVisualStyleBackColor = false,
                Cursor = Cursors.Hand,
                Padding = new Padding(14, 6, 14, 6),
                Margin = new Padding(0, 0, 8, 4),
                TabStop = true,
            };
            button.FlatAppearance.BorderSize = 1;
            button.Click += (_, _) => SelectDemoKind(kind, refresh: true);
            _modeButtons[i] = button;
            modeRow.Controls.Add(button);
        }

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = UiTheme.Canvas,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 252f));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        var rightCard = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = UiTheme.Surface,
            Padding = new Padding(14, 12, 14, 12),
            Margin = new Padding(0),
        };
        var rightLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        rightLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        rightLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        rightLayout.Controls.Add(_summaryLabel, 0, 0);
        rightLayout.Controls.Add(_resultScroll, 0, 1);
        rightCard.Controls.Add(rightLayout);

        body.Controls.Add(_leftScroll, 0, 0);
        body.Controls.Add(rightCard, 1, 0);
        root.Controls.Add(modeRow, 0, 0);
        root.Controls.Add(body, 0, 1);
        page.Controls.Add(root);
    }

    private void BuildCheckPage(TabPage page)
    {
        var host = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Canvas, Padding = new Padding(0, 8, 0, 0) };
        var card = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Surface, Padding = new Padding(14, 12, 14, 12) };
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.Controls.Add(_checkStatus, 0, 0);
        layout.Controls.Add(_checkBody, 0, 1);
        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0, 8, 0, 0),
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottom.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var hint = new Label
        {
            Text = "核对只读；估算仅供参考，实际排版以 WPS / Excel 打开后的结果为准。",
            AutoSize = true,
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Surface,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 8, 0),
        };
        bottom.Controls.Add(hint, 0, 0);
        bottom.Controls.Add(_btnCopyCheck, 1, 0);
        layout.Controls.Add(bottom, 0, 2);
        card.Controls.Add(layout);
        host.Controls.Add(card);
        page.Controls.Add(host);
    }

    private void BuildCheckPlaceholderLayout()
    {
        var holder = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        holder.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        holder.RowStyles.Add(new RowStyle(SizeType.Percent, 50f));
        holder.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        holder.RowStyles.Add(new RowStyle(SizeType.Percent, 50f));
        var content = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = UiTheme.Surface,
            Anchor = AnchorStyles.None,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        content.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        content.Controls.Add(_checkPlaceholderTitle, 0, 0);
        content.Controls.Add(_checkPlaceholderBody, 0, 1);
        holder.Controls.Add(content, 0, 1);
        _checkPlaceholder.Controls.Add(holder);
    }

    private void BuildFaqPage(TabPage page)
    {
        var host = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Canvas, Padding = new Padding(0, 8, 0, 0) };
        var card = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Surface, Padding = new Padding(14, 12, 14, 12) };
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0),
            Padding = new Padding(0),
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        var title = new Label
        {
            Text = "常见问题",
            AutoSize = true,
            Font = _sectionFont,
            ForeColor = UiTheme.TextPrimary,
            BackColor = UiTheme.Surface,
            Margin = new Padding(0, 0, 0, 8),
        };
        _faqBox.Font = _faqRegularFont;
        FillFaqText();
        layout.Controls.Add(title, 0, 0);
        layout.Controls.Add(_faqBox, 0, 1);
        card.Controls.Add(layout);
        host.Controls.Add(card);
        page.Controls.Add(host);
    }

    private void FillFaqText()
    {
        _faqBox.Clear();
        foreach (var (question, answer) in FaqItems)
        {
            _faqBox.SelectionFont = _faqBoldFont;
            _faqBox.SelectionColor = UiTheme.TextPrimary;
            _faqBox.AppendText(question + "\n");
            _faqBox.SelectionFont = _faqRegularFont;
            _faqBox.SelectionColor = UiTheme.TextSecondary;
            _faqBox.AppendText(answer + "\n\n");
        }
        _faqBox.SelectionStart = 0;
        _faqBox.SelectionLength = 0;
        _faqBox.ScrollToCaret();
    }

    private void SelectDemoKind(ModeDemoKind kind, bool refresh)
    {
        _demoKind = kind;
        for (var i = 0; i < _modeButtons.Length; i++)
            ApplyModeButtonStyle(_modeButtons[i], DemoKinds[i] == kind);
        RebuildParamStack();
        if (refresh) RefreshDemo();
    }

    private void ApplyModeButtonStyle(Button button, bool selected)
    {
        if (button is null) return;
        button.BackColor = selected ? UiTheme.Accent : UiTheme.Surface;
        button.ForeColor = selected ? Color.White : UiTheme.TextSecondary;
        button.FlatAppearance.BorderColor = selected ? UiTheme.Accent : UiTheme.Border;
        button.FlatAppearance.MouseOverBackColor = selected ? UiTheme.AccentHover : UiTheme.AccentSoft;
        button.FlatAppearance.MouseDownBackColor = selected ? UiTheme.AccentPressed : UiTheme.AccentSoft;
        var style = selected ? FontStyle.Bold : FontStyle.Regular;
        if (button.Font.Style != style)
        {
            button.Font = new Font(Font.FontFamily, Font.SizeInPoints, style);
        }
    }

    private void RebuildParamStack()
    {
        _paramStack.SuspendLayout();
        _paramStack.Controls.Clear();
        _paramStack.RowStyles.Clear();
        _paramStack.RowCount = 0;
        AddParamRow(_paramTitle, 0);
        AddParamRow(_paramPanels[(int)_demoKind], 6);
        AddParamRow(_ruleLabel, 12);
        AddParamRow(_detailLink, 3);
        AddParamRow(_explanationLabel, 2);
        AddParamRow(_warnLabel, 6);
        AddParamRow(_demoTip, 10);
        _paramStack.ResumeLayout(true);
    }

    private void AddParamRow(Control control, int topMargin)
    {
        var row = _paramStack.RowCount++;
        _paramStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        control.Margin = new Padding(0, topMargin, 0, 0);
        _paramStack.Controls.Add(control, 0, row);
    }

    private void UpdateWrapWidths()
    {
        var width = Math.Max(120, UiTheme.Scale(this, 220));
        _ruleLabel.MaximumSize = new Size(width, 0);
        _explanationLabel.MaximumSize = new Size(width, 0);
        _warnLabel.MaximumSize = new Size(width, 0);
        _demoTip.MaximumSize = new Size(width, 0);
        _checkPlaceholderTitle.MaximumSize = new Size(UiTheme.Scale(this, 520), 0);
        _checkPlaceholderBody.MaximumSize = new Size(UiTheme.Scale(this, 520), 0);
    }

    private ModeDemoRequest BuildDemoRequest()
    {
        var copies = _demoKind switch
        {
            ModeDemoKind.Daily => (int)_dailyCopies.Value,
            ModeDemoKind.Cover => (int)_coverP.Value,
            ModeDemoKind.PageGrouped => (int)_pageP.Value,
            ModeDemoKind.Set => (int)_setCopies.Value,
            _ => 1,
        };
        return new ModeDemoRequest(
            _demoKind,
            copies,
            _dailyPartial.Checked,
            _coverTemplate.SelectedIndex == 1,
            _coverTwoFiles.Checked,
            _demoKind == ModeDemoKind.PageGrouped ? (int)_pagePages.Value : (int)_coverPages.Value,
            _demoKind == ModeDemoKind.PageGrouped ? (int)_pageN.Value : (int)_coverN.Value,
            (int)_pageK.Value);
    }

    private static string ShortRule(ModeDemoRequest request) => request.Kind switch
    {
        ModeDemoKind.Daily =>
            "按列表顺序逐个文件打印，份数相同。Word / PDF 按打印页；Excel 按工作表序号，整表打印",
        ModeDemoKind.Cover when request.UseCustomSequence =>
            "完全按模板顺序送印，不再先补封皮。一个“皮”=1 份封皮，一个“内”=1 份内容",
        ModeDemoKind.Cover when request.TwoFiles =>
            "封皮、内容各是整文件。封皮 P ≥ 内容 N：先补 P−N 份封皮，再重复 N 次「封皮 → 内容」",
        ModeDemoKind.Cover =>
            "第 1 页封皮，其余页内容。封皮 P ≥ 内容 N：先补 P−N 张封皮，再重复 N 次「封皮 → 内容」",
        ModeDemoKind.PageGrouped =>
            "前 K 页各自印 P 份（按页分组）；剩余页整份连续重复 N 次",
        ModeDemoKind.Set =>
            "每套按 Word → PDF → Excel 逐项送印，一套完成再下一套；每项是独立作业，人工装订",
        _ => string.Empty,
    };

    private void RefreshDemo()
    {
        if (!IsHandleCreated || IsDisposed) return;
        _demoNeedsRefresh = false;
        var request = BuildDemoRequest();
        ModeDemoResult result;
        try
        {
            result = ModeDemoBuilder.Build(request);
        }
        catch (Exception ex)
        {
            _summaryLabel.Text = "示例参数无法生成演示";
            _ruleLabel.Text = "请调整示例参数后再看。";
            _explanationLabel.Text = ex.Message;
            _warnLabel.Visible = false;
            _summaryLabel.ForeColor = UiTheme.Danger;
            _tip.SetToolTip(_summaryLabel, ex.Message);
            ClearResult("这组示例参数暂时无法演示。");
            return;
        }
        _summaryLabel.ForeColor = UiTheme.TextPrimary;
        _summaryLabel.Text = result.Summary;
        _ruleLabel.Text = ShortRule(request);
        _explanationLabel.Text = result.Rule + "\n\n" + result.Explanation;
        if (!string.IsNullOrWhiteSpace(result.Warning))
        {
            _warnLabel.Text = "注意：" + result.Warning;
            _warnLabel.Visible = true;
        }
        else
        {
            _warnLabel.Visible = false;
        }
        _tip.SetToolTip(_summaryLabel, result.Rule + "\n\n" + result.Explanation);
        _tip.SetToolTip(_ruleLabel, ShortRule(request));
        _paramStack.PerformLayout();
        RebuildResult(result);
    }

    private void ClearResult(string message)
    {
        _resultStack.SuspendLayout();
        foreach (var control in _resultStack.Controls.Cast<Control>().ToList()) control.Dispose();
        _resultStack.Controls.Clear();
        _resultStack.RowStyles.Clear();
        _resultStack.RowCount = 0;
        var label = new Label
        {
            Text = message,
            AutoSize = true,
            ForeColor = UiTheme.TextSecondary,
            BackColor = UiTheme.Surface,
            Margin = new Padding(UiTheme.Scale(this, 4), UiTheme.Scale(this, 12), UiTheme.Scale(this, 4), 0),
        };
        _resultStack.RowCount = 1;
        _resultStack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _resultStack.Controls.Add(label, 0, 0);
        _resultStack.SetColumnSpan(label, 2);
        _resultStack.ResumeLayout(true);
    }

    private void RebuildResult(ModeDemoResult result)
    {
        _resultStack.SuspendLayout();
        foreach (var control in _resultStack.Controls.Cast<Control>().ToList()) control.Dispose();
        _resultStack.Controls.Clear();
        _resultStack.RowStyles.Clear();
        _resultStack.RowCount = 0;
        var row = 0;
        var blockHeight = UiTheme.Scale(this, 54);
        var gap = UiTheme.Scale(this, 4);
        var firstGroup = true;
        foreach (var group in result.Groups)
        {
            if (!string.IsNullOrWhiteSpace(group.Title))
            {
                var title = new Label
                {
                    Text = group.Title,
                    AutoSize = true,
                    Font = _sectionFont,
                    ForeColor = UiTheme.TextSecondary,
                    BackColor = UiTheme.Surface,
                    Margin = new Padding(UiTheme.Scale(this, 4), firstGroup ? 0 : UiTheme.Scale(this, 8), UiTheme.Scale(this, 4), UiTheme.Scale(this, 2)),
                };
                AddResultCell(title, row, 0, 2);
                row++;
            }
            firstGroup = false;
            var col = 0;
            foreach (var block in group.Blocks)
            {
                var card = new DemoBlockControl(block, Font)
                {
                    Dock = DockStyle.Fill,
                    Height = blockHeight,
                    Margin = new Padding(gap, gap, gap, gap),
                    BackColor = UiTheme.Surface,
                };
                AddResultCell(card, row, col, absoluteHeight: blockHeight + gap * 2);
                col++;
                if (col == 2)
                {
                    col = 0;
                    row++;
                }
            }
            if (col > 0) row++;
        }
        if (row == 0) ClearResult("没有可演示的内容。");
        _resultStack.ResumeLayout(true);
        _resultScroll.AutoScrollPosition = new Point(0, 0);
    }

    private void AddResultCell(Control control, int row, int col, int span = 1, int absoluteHeight = 0)
    {
        while (_resultStack.RowCount <= row)
        {
            _resultStack.RowCount++;
            _resultStack.RowStyles.Add(absoluteHeight > 0
                ? new RowStyle(SizeType.Absolute, absoluteHeight)
                : new RowStyle(SizeType.AutoSize));
        }
        _resultStack.Controls.Add(control, col, row);
        if (span > 1) _resultStack.SetColumnSpan(control, span);
    }

    private void EnsureCheckReport()
    {
        if (_checkStarted || _checkUnavailable) return;
        if (_previewInput is null || _paths.Count == 0 || _previewInput.ModeIndex == 3)
        {
            ShowCheckUnavailable();
            return;
        }
        _checkStarted = true;
        _ = LoadCheckReportAsync();
    }

    private async Task LoadCheckReportAsync()
    {
        _checkStatus.Text = "正在读取文件页数，生成核对结果…";
        _checkText.Clear();
        _checkPlaceholder.Visible = false;
        _btnCopyCheck.Enabled = false;
        var input = _previewInput!;
        var paths = _paths.ToList();
        try
        {
            var report = await Task.Run(() => PrintPreviewBuilder.Build(paths, input));
            if (IsDisposed) return;
            _checkText.Text = report;
            _checkText.Select(0, 0);
            _checkText.Visible = true;
            _checkText.BringToFront();
            _checkPlaceholder.Visible = false;
            _checkReady = true;
            _btnCopyCheck.Enabled = true;
            _checkStatus.Text = "按当前主列表和设置生成，只读；页数为估算，实际以 WPS / Excel 排版为准。";
        }
        catch (Exception ex)
        {
            if (IsDisposed) return;
            ShowCheckPlaceholder("生成核对失败", ex.Message, "生成核对失败，请稍后重试。");
        }
    }

    private void ShowCheckUnavailable()
    {
        _checkUnavailable = true;
        if (_currentModeIndex == 3)
        {
            ShowCheckPlaceholder(
                "成套打印请在「成套清单…」里核对",
                "实际有哪些组、哪些文件、勾选 / 顺序 / 范围 / 套数，都在成套清单窗口里查看和修改。这里不重复预览；可以先用「模式演示」理解成套规则：逐项送印、人工装订。",
                "成套清单才是本次内容的核对位置。");
        }
        else if (_paths.Count == 0)
        {
            ShowCheckPlaceholder(
                "还没有文件可以核对",
                "把文件或文件夹拖入主窗口，选好打印方式后，这里会显示本次打印的顺序、份数和页数估算。也可以先看「模式演示」了解四种打印方式。",
                "当前列表为空。");
        }
        else
        {
            ShowCheckPlaceholder(
                "当前没有可核对的设置",
                "关闭说明后重新选择打印方式与文件，再打开本页。",
                "当前没有可核对的列表或参数。");
        }
    }

    private void ShowCheckPlaceholder(string title, string body, string status)
    {
        _checkText.Visible = false;
        _checkReady = false;
        _btnCopyCheck.Enabled = false;
        _checkPlaceholderTitle.Text = title;
        _checkPlaceholderBody.Text = body;
        _checkStatus.Text = status;
        _checkPlaceholder.Visible = true;
        _checkPlaceholder.BringToFront();
    }

    private void CopyCheckReport()
    {
        if (!_checkReady || !_checkText.Visible) return;
        try
        {
            Clipboard.SetText(_checkText.Text);
            _checkStatus.Text = "已复制核对结果到剪贴板。";
        }
        catch (Exception ex)
        {
            _checkStatus.Text = "复制失败：" + ex.Message;
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _tip.Dispose();
            _titleFont.Dispose();
            _sectionFont.Dispose();
            _summaryFont.Dispose();
            _faqBoldFont.Dispose();
            _faqRegularFont.Dispose();
        }
        base.Dispose(disposing);
    }

    /// <summary>一个送印块卡片：圆角浅色底 + 粗体名称 + 次要说明；只画，不是交互控件。</summary>
    private sealed class DemoBlockControl : Control
    {
        private readonly ModeDemoBlock _block;

        public DemoBlockControl(ModeDemoBlock block, Font font)
        {
            _block = block;
            Font = font;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            AccessibleName = block.Label + "：" + block.Detail;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var (fill, border, labelColor, detailColor) = ColorsFor(_block.Tone);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Math.Max(1, Width - 1), Math.Max(1, Height - 1));
            using var path = UiTheme.RoundRect(rect, UiTheme.Scale(this, 6));
            using var fillBrush = new SolidBrush(fill);
            g.FillPath(fillBrush, path);
            using var pen = new Pen(border);
            g.DrawPath(pen, path);

            var padX = UiTheme.Scale(this, 10);
            var padY = UiTheme.Scale(this, 7);
            var textWidth = Math.Max(1, Width - padX * 2);
            using var labelFont = new Font(Font, FontStyle.Bold);
            var labelHeight = TextRenderer.MeasureText(g, _block.Label, labelFont,
                new Size(textWidth, int.MaxValue), TextFormatFlags.NoPrefix | TextFormatFlags.WordBreak).Height;
            labelHeight = Math.Min(labelHeight, Math.Max(1, Height - padY * 2));
            TextRenderer.DrawText(g, _block.Label, labelFont,
                new Rectangle(padX, padY, textWidth, labelHeight), labelColor,
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.Left);
            var detailTop = padY + labelHeight + UiTheme.Scale(this, 1);
            var detailHeight = Math.Max(1, Height - detailTop - padY);
            if (detailHeight > 2)
            {
                TextRenderer.DrawText(g, _block.Detail, Font,
                    new Rectangle(padX, detailTop, textWidth, detailHeight), detailColor,
                    TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.Left);
            }
        }

        private static (Color Fill, Color Border, Color Label, Color Detail) ColorsFor(ModeDemoTone tone) => tone switch
        {
            ModeDemoTone.Cover => (UiTheme.AccentSoft, Color.FromArgb(199, 217, 255), UiTheme.AccentPressed, UiTheme.TextSecondary),
            ModeDemoTone.Word => (UiTheme.AccentSoft, Color.FromArgb(199, 217, 255), UiTheme.AccentPressed, UiTheme.TextSecondary),
            ModeDemoTone.Pdf => (UiTheme.DangerSoft, Color.FromArgb(244, 199, 199), UiTheme.Danger, UiTheme.TextSecondary),
            ModeDemoTone.Sheet => (UiTheme.SuccessSoft, Color.FromArgb(191, 227, 204), UiTheme.Success, UiTheme.TextSecondary),
            ModeDemoTone.Content => (UiTheme.SurfaceAlt, UiTheme.Divider, UiTheme.TextPrimary, UiTheme.TextSecondary),
            _ => (UiTheme.SurfaceAlt, UiTheme.Divider, UiTheme.TextPrimary, UiTheme.TextSecondary),
        };
    }
}
