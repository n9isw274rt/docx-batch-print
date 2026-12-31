namespace DocxPrint;

/// <summary>设置 → 外部工具：查看自动检测结果并覆盖 Word/表格的 ProgID、进程名及 PDF-XChange 路径。</summary>
public sealed class ExternalToolsForm : Form
{
    private readonly TextBox _wordProgId;
    private readonly TextBox _wordProcess;
    private readonly TextBox _sheetProgId;
    private readonly TextBox _sheetProcess;
    private readonly TextBox _pdfPath;
    private readonly Label _wordStatus;
    private readonly Label _sheetStatus;
    private readonly Label _pdfStatus;

    public ExternalToolsForm(ExternalToolSettings current)
    {
        Text = "外部工具";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(640, 500));

        _wordProgId = Field(current.WordProgId, "Word ProgID（留空自动）");
        _wordProcess = Field(current.WordProcessName, "Word 进程名（留空自动）");
        _sheetProgId = Field(current.SpreadsheetProgId, "表格 ProgID（留空自动）");
        _sheetProcess = Field(current.SpreadsheetProcessName, "表格进程名（留空自动）");
        _pdfPath = Field(current.PdfEditorPath, "PDF-XChange 路径（留空自动）");
        _wordStatus = StatusLabel();
        _sheetStatus = StatusLabel();
        _pdfStatus = StatusLabel();
        _wordStatus.AutoEllipsis = true;
        _sheetStatus.AutoEllipsis = true;
        _pdfStatus.AutoEllipsis = true;

        foreach (var text in new[] { _wordProgId, _wordProcess, _sheetProgId, _sheetProcess, _pdfPath })
            text.TextChanged += (_, _) => UpdateStatuses();

        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(610, 0),
            ForeColor = SystemColors.GrayText,
            Text = "全部留空 = 自动检测：Word/表格读取 Windows 默认文件关联与本机已注册 COM（Word 可用 WPS 文字或 Microsoft Word；表格优先已验证的 WPS，未注册才回退 Excel）。PDF 从 .pdf 默认程序、App Paths、卸载信息与常见安装目录查找 PDF-XChange Editor。这里只覆盖本机程序；「检测当前」只读注册表/文件，不启动、不打印。",
            Margin = new Padding(0, 0, 0, 8),
        };

        var body = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        body.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        body.Controls.Add(BuildWordGroup(), 0, 0);
        body.Controls.Add(BuildSheetGroup(), 1, 0);

        var pdfGroup = new GroupBox
        {
            Text = "PDF（.pdf）",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding(10, 8, 10, 8),
            Margin = new Padding(0, 8, 0, 0),
        };
        var pdfGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            ColumnCount = 2,
            RowCount = 3,
            Margin = new Padding(0),
        };
        pdfGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        pdfGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        pdfGrid.Controls.Add(new Label { Text = "PDF-XChange 路径", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 5, 8, 4) }, 0, 0);
        var pathRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = new Padding(0), ColumnStyles = { new ColumnStyle(SizeType.Percent, 100f), new ColumnStyle(SizeType.AutoSize) } };
        _pdfPath.Dock = DockStyle.Fill;
        var browse = new Button { Text = "浏览…", AutoSize = true, Padding = new Padding(8, 2, 8, 2), Margin = new Padding(6, 0, 0, 0) };
        browse.Click += (_, _) => BrowsePdf();
        pathRow.Controls.Add(_pdfPath, 0, 0);
        pathRow.Controls.Add(browse, 1, 0);
        pdfGrid.Controls.Add(pathRow, 1, 0);
        pdfGrid.Controls.Add(_pdfStatus, 0, 1);
        pdfGrid.SetColumnSpan(_pdfStatus, 2);
        var pdfHint = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(590, 0),
            ForeColor = SystemColors.GrayText,
            Text = "只支持 PDF-XChange Editor 的静默打印命令行；路径留空时自动检测（.pdf 默认程序、App Paths、卸载信息、常见安装目录；同时扫描 32/64 位注册表）。",
            Margin = new Padding(0, 2, 0, 0),
        };
        pdfGrid.Controls.Add(pdfHint, 0, 2);
        pdfGrid.SetColumnSpan(pdfHint, 2);
        pdfGroup.Controls.Add(pdfGrid);

        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 10, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var leftButtons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = new Padding(0) };
        var detect = SmallButton("检测当前");
        detect.Click += (_, _) => UpdateStatuses();
        var auto = SmallButton("全部恢复自动");
        auto.Click += (_, _) =>
        {
            foreach (var text in new[] { _wordProgId, _wordProcess, _sheetProgId, _sheetProcess, _pdfPath }) text.Text = string.Empty;
            UpdateStatuses();
        };
        leftButtons.Controls.Add(detect);
        leftButtons.Controls.Add(auto);

        var rightButtons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = new Padding(0) };
        var ok = SmallButton("确定");
        ok.Padding = new Padding(14, 2, 14, 2);
        ok.Margin = new Padding(0, 2, 8, 0);
        ok.Click += (_, _) => ConfirmAndClose();
        var cancel = SmallButton("取消");
        cancel.Padding = new Padding(14, 2, 14, 2);
        cancel.DialogResult = DialogResult.Cancel;
        cancel.Margin = new Padding(0, 2, 0, 0);
        rightButtons.Controls.Add(ok);
        rightButtons.Controls.Add(cancel);
        footer.Controls.Add(leftButtons, 0, 0);
        footer.Controls.Add(rightButtons, 1, 0);

        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(12, 10, 12, 10) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(intro, 0, 0);
        root.Controls.Add(body, 0, 1);
        root.Controls.Add(pdfGroup, 0, 2);
        root.Controls.Add(footer, 0, 3);
        Controls.Add(root);
        AcceptButton = ok;
        CancelButton = cancel;
        UpdateStatuses();
    }

    public ExternalToolSettings Settings => new(
        _wordProgId.Text.Trim(),
        _wordProcess.Text.Trim(),
        _sheetProgId.Text.Trim(),
        _sheetProcess.Text.Trim(),
        _pdfPath.Text.Trim());

    private GroupBox BuildWordGroup()
    {
        var group = new GroupBox { Text = "Word（docx/doc）", Dock = DockStyle.Fill, Padding = new Padding(10, 8, 10, 8), Margin = new Padding(0, 0, 5, 0) };
        var grid = FieldGrid();
        grid.Controls.Add(FieldLabel("ProgID"), 0, 0);
        grid.Controls.Add(_wordProgId, 1, 0);
        grid.Controls.Add(FieldLabel("进程名"), 0, 1);
        grid.Controls.Add(_wordProcess, 1, 1);
        grid.Controls.Add(_wordStatus, 0, 2);
        grid.SetColumnSpan(_wordStatus, 2);
        grid.Controls.Add(FieldHint("留空=自动：按 .docx 的 Windows 默认打开程序匹配 KWPS.Application（WPS 文字）或 Word.Application（Microsoft Word），无法判断时优先 WPS。进程名自动为 wps / WINWORD。"), 0, 3);
        grid.SetColumnSpan(grid.GetControlFromPosition(0, 3)!, 2);
        group.Controls.Add(grid);
        return group;
    }

    private GroupBox BuildSheetGroup()
    {
        var group = new GroupBox { Text = "表格（xlsx/xls）", Dock = DockStyle.Fill, Padding = new Padding(10, 8, 10, 8), Margin = new Padding(5, 0, 0, 0) };
        var grid = FieldGrid();
        grid.Controls.Add(FieldLabel("ProgID"), 0, 0);
        grid.Controls.Add(_sheetProgId, 1, 0);
        grid.Controls.Add(FieldLabel("进程名"), 0, 1);
        grid.Controls.Add(_sheetProcess, 1, 1);
        grid.Controls.Add(_sheetStatus, 0, 2);
        grid.SetColumnSpan(_sheetStatus, 2);
        grid.Controls.Add(FieldHint("留空=自动：优先 KET.Application（WPS 表格）；未注册时才按 .xlsx 默认关联/已注册项回退 Excel.Application（Microsoft Excel 后端未实测；别名按 on 处理）。"), 0, 3);
        grid.SetColumnSpan(grid.GetControlFromPosition(0, 3)!, 2);
        group.Controls.Add(grid);
        return group;
    }

    private static TableLayoutPanel FieldGrid() => new()
    {
        Dock = DockStyle.Fill,
        AutoSize = true,
        ColumnCount = 2,
        RowCount = 4,
        Margin = new Padding(0),
        ColumnStyles = { new ColumnStyle(SizeType.AutoSize), new ColumnStyle(SizeType.Percent, 100f) },
    };

    private static Label FieldLabel(string text) => new() { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 5, 8, 4) };

    private static Label FieldHint(string text) => new()
    {
        AutoSize = true,
        MaximumSize = new Size(260, 0),
        ForeColor = SystemColors.GrayText,
        Text = text,
        Margin = new Padding(0, 4, 0, 0),
    };

    private static TextBox Field(string value, string accessibleName) => new()
    {
        Text = value ?? string.Empty,
        Dock = DockStyle.Fill,
        AccessibleName = accessibleName,
        Margin = new Padding(0, 2, 0, 4),
    };

    private static Label StatusLabel() => new()
    {
        AutoSize = false,
        Height = 36,
        Dock = DockStyle.Fill,
        ForeColor = SystemColors.GrayText,
        Margin = new Padding(0, 6, 0, 0),
        TextAlign = ContentAlignment.TopLeft,
    };

    private static Button SmallButton(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Padding = new Padding(8, 2, 8, 2),
        Margin = new Padding(0, 0, 6, 0),
    };

    private void UpdateStatuses()
    {
        var settings = Settings;
        var word = ExternalTools.ProbeWord(settings);
        _wordStatus.Text = $"{word.Effective}\r\n{(word.Available ? "可用" : "不可用")} · {word.Detail}";
        _wordStatus.ForeColor = !word.Available ? Color.Firebrick : word.WatchdogReady ? Color.DarkGreen : Color.DarkOrange;
        var sheet = ExternalTools.ProbeSpreadsheet(settings);
        _sheetStatus.Text = $"{sheet.Effective}\r\n{(sheet.Available ? "可用" : "不可用")} · {sheet.Detail}";
        _sheetStatus.ForeColor = !sheet.Available ? Color.Firebrick : sheet.WatchdogReady ? Color.DarkGreen : Color.DarkOrange;
        var pdf = ExternalTools.ProbePdf(settings);
        _pdfStatus.Text = $"{(pdf.Available ? "可用" : "不可用")} · {pdf.Effective}\r\n{pdf.Detail}";
        _pdfStatus.ForeColor = pdf.Available ? Color.DarkGreen : Color.Firebrick;
    }

    private void BrowsePdf()
    {
        using var dlg = new OpenFileDialog
        {
            Title = "选择 PDFXEdit.exe",
            Filter = "PDF-XChange Editor (PDFXEdit.exe)|PDFXEdit.exe|可执行文件 (*.exe)|*.exe",
            CheckFileExists = true,
        };
        if (dlg.ShowDialog(this) == DialogResult.OK) _pdfPath.Text = dlg.FileName;
    }

    private void ConfirmAndClose()
    {
        var settings = Settings;
        var word = ExternalTools.ProbeWord(settings);
        var sheet = ExternalTools.ProbeSpreadsheet(settings);
        var pdf = ExternalTools.ProbePdf(settings);
        var watchdogWarnings = new List<string>();
        if (word.Available && !word.WatchdogReady)
            watchdogWarnings.Add($"Word（{word.Effective}）：进程名未知，卡死时无法自动重启/强制停止；请手填进程名。");
        if (sheet.Available && !sheet.WatchdogReady)
            watchdogWarnings.Add($"表格（{sheet.Effective}）：进程名未知，卡死时无法自动重启/强制停止；请手填进程名。");
        if ((!word.Available && settings.WordProgId.Length > 0) ||
            (!sheet.Available && settings.SpreadsheetProgId.Length > 0) ||
            (!pdf.Available && settings.PdfEditorPath.Length > 0) || watchdogWarnings.Count > 0)
        {
            if (MessageBox.Show(this, "有手动填写的 ProgID 或路径当前不可用，或无法确定卡死时用于恢复的进程名。仍然保存吗？\r\n\r\n" +
                    $"Word：{word.Effective}（{(word.Available ? "可用" : "不可用")}）\r\n" +
                    $"表格：{sheet.Effective}（{(sheet.Available ? "可用" : "不可用")}）\r\n" +
                    $"PDF：{pdf.Effective}（{(pdf.Available ? "可用" : "不可用")}）" +
                    (watchdogWarnings.Count > 0 ? "\r\n\r\n" + string.Join("\r\n", watchdogWarnings) : string.Empty),
                    "外部工具", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
        }
        DialogResult = DialogResult.OK;
        Close();
    }
}
