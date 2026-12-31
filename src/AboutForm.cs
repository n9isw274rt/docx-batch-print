using System.Diagnostics;

namespace DocxPrint;

public sealed class AboutForm : Form
{
    private readonly Label _status;
    private readonly ToolTip _tips = new();

    /// <summary>用户点了「检查更新」：关闭关于框后由主窗口走统一的手动检查/更新弹窗流程。</summary>
    public bool CheckUpdateRequested { get; private set; }

    public AboutForm()
    {
        Text = $"关于 {AppInfo.DisplayName}";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(580, 400));

        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 8,
            Padding = new Padding(16, 14, 16, 12),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // header
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // description
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // note
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // environment
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // links
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));       // spacer
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // status
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));            // buttons

        // ---- 头部：图标 + 名称/版本
        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 0, 0, 10),
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        header.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var iconBox = new PictureBox
        {
            Size = new Size(48, 48),
            SizeMode = PictureBoxSizeMode.Zoom,
            Margin = new Padding(0, 0, 12, 0),
        };
        try
        {
            using var icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            if (icon is not null) iconBox.Image = icon.ToBitmap();
        }
        catch { }

        var titles = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0),
        };
        titles.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        titles.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        titles.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var title = new Label
        {
            Text = AppInfo.DisplayName,
            AutoSize = true,
            Font = new Font(DefaultFont.FontFamily, DefaultFont.SizeInPoints + 5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(20, 30, 45),
            Margin = new Padding(0, 0, 0, 2),
        };
        var subtitle = new Label
        {
            Text = $"版本 {AppInfo.VersionText}    ·    docx 批量打印工具",
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0),
        };
        titles.Controls.Add(title, 0, 0);
        titles.Controls.Add(subtitle, 0, 1);
        header.Controls.Add(iconBox, 0, 0);
        header.Controls.Add(titles, 1, 0);

        var desc = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(548, 0),
            Text = "批量打印 Word 文档、Excel 表格与 PDF：串行送印、按打印队列判定完成。\r\n" +
                   "支持日常打印、封面/内容分打、封皮按页分打、成套打印。",
            Margin = new Padding(0, 0, 0, 4),
        };

        var note = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(548, 0),
            Text = "依赖 WPS Office 与 Windows 打印后台；本工具与金山办公、Microsoft 无关联。",
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, 8),
        };

        // ---- 运行环境
        var env = new GroupBox
        {
            Text = "运行环境",
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            Padding = new Padding(10, 6, 10, 8),
            Margin = new Padding(0, 0, 0, 6),
        };
        var envGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 3,
            RowCount = 5,
            Margin = new Padding(0),
        };
        envGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        envGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        envGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        for (var i = 0; i < 5; i++) envGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        AddEnvRow(envGrid, 0, "系统", AppDiagnostics.OsText(), _tips);
        AddEnvRow(envGrid, 1, "运行时", AppDiagnostics.RuntimeText(), _tips);
        AddEnvRow(envGrid, 2, "WPS", AppDiagnostics.WpsText(), _tips);
        AddEnvRow(envGrid, 3, "程序目录", AppDiagnostics.AppDirectory, _tips, "打开程序目录", () => OpenDirectory(AppDiagnostics.AppDirectory));
        AddEnvRow(envGrid, 4, "数据目录", AppDiagnostics.DataDirectory, _tips, "打开数据目录", () => OpenDirectory(AppDiagnostics.DataDirectory));
        env.Controls.Add(envGrid);

        // ---- 链接
        var links = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            FlowDirection = FlowDirection.LeftToRight,
            Margin = new Padding(0, 0, 0, 2),
        };
        links.Controls.Add(MakeLink("发布页面", AppInfo.ReleasesUrl, () => OpenUrl(AppInfo.ReleasesUrl)));
        links.Controls.Add(MakeDot());
        links.Controls.Add(MakeLink("问题反馈", AppInfo.IssuesUrl, () => OpenUrl(AppInfo.IssuesUrl)));
        links.Controls.Add(MakeDot());
        links.Controls.Add(MakeLink("开源许可（MIT）", AppInfo.LicenseUrl, () => OpenUrl(AppInfo.LicenseUrl)));
        links.Controls.Add(MakeDot());
        links.Controls.Add(MakeLink("打开日志目录", AppDiagnostics.LogDirectory, () => OpenDirectory(AppDiagnostics.LogDirectory)));

        // ---- 状态
        _status = new Label
        {
            AutoSize = false,
            Dock = DockStyle.Fill,
            Height = 22,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Text = "诊断信息包含版本、系统、运行时、WPS 与目录，不包含文档内容。",
            Margin = new Padding(0, 2, 0, 4),
        };

        // ---- 按钮
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 2, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var btnCopy = new Button
        {
            Text = "复制诊断信息",
            AutoSize = true,
            Padding = new Padding(10, 2, 10, 2),
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0),
        };
        btnCopy.Click += (_, _) => CopyDiagnostics();

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        var btnClose = new Button
        {
            Text = "关闭",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            DialogResult = DialogResult.OK,
        };
        var btnCheck = new Button
        {
            Text = "检查更新…",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
        };
        btnCheck.Click += (_, _) =>
        {
            CheckUpdateRequested = true;
            Close();
        };
        buttons.Controls.Add(btnClose);
        buttons.Controls.Add(btnCheck);

        footer.Controls.Add(btnCopy, 0, 0);
        footer.Controls.Add(buttons, 1, 0);

        root.Controls.Add(header, 0, 0);
        root.Controls.Add(desc, 0, 1);
        root.Controls.Add(note, 0, 2);
        root.Controls.Add(env, 0, 3);
        root.Controls.Add(links, 0, 4);
        root.Controls.Add(new Panel { Dock = DockStyle.Fill, Height = 4, Margin = new Padding(0) }, 0, 5);
        root.Controls.Add(_status, 0, 6);
        root.Controls.Add(footer, 0, 7);
        Controls.Add(root);

        AcceptButton = btnClose;
        CancelButton = btnClose;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _tips.Dispose();
        base.Dispose(disposing);
    }

    private static void AddEnvRow(TableLayoutPanel grid, int row, string key, string value,
        ToolTip tips, string? linkText = null, Action? open = null)
    {
        var keyLabel = new Label
        {
            Text = key,
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 3, 12, 3),
        };
        var valueLabel = new Label
        {
            Text = value,
            AutoSize = false,
            AutoEllipsis = true,
            Dock = DockStyle.Fill,
            Height = 22,
            TextAlign = ContentAlignment.MiddleLeft,
            Anchor = AnchorStyles.Left | AnchorStyles.Right,
            Margin = new Padding(0, 1, 8, 1),
        };
        tips.SetToolTip(valueLabel, value);

        grid.Controls.Add(keyLabel, 0, row);
        grid.Controls.Add(valueLabel, 1, row);

        if (linkText is not null && open is not null)
        {
            var link = new LinkLabel
            {
                Text = linkText,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 3, 0, 3),
            };
            link.LinkClicked += (_, _) => open();
            grid.Controls.Add(link, 2, row);
        }
    }

    private static LinkLabel MakeLink(string text, string url, Action onClick)
    {
        var link = new LinkLabel
        {
            Text = text,
            AutoSize = true,
            Margin = new Padding(0, 2, 0, 2),
            Tag = url,
        };
        link.LinkClicked += (_, _) => onClick();
        return link;
    }

    private static Label MakeDot() => new()
    {
        Text = "·",
        AutoSize = true,
        ForeColor = SystemColors.GrayText,
        Margin = new Padding(4, 2, 4, 2),
    };

    private void CopyDiagnostics()
    {
        try
        {
            Clipboard.SetText(AppDiagnostics.BuildTextForClipboard());
            SetStatus("已复制诊断信息，可直接粘贴到问题反馈中。", SystemColors.GrayText);
        }
        catch (Exception ex)
        {
            SetStatus("复制失败：" + ex.Message, Color.Firebrick);
        }
    }

    private void SetStatus(string text, Color color)
    {
        _status.ForeColor = color;
        _status.Text = text;
    }

    private void OpenUrl(string url)
    {
        try
        {
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            SetStatus("打开链接失败：" + ex.Message, Color.Firebrick);
        }
    }

    private void OpenDirectory(string dir)
    {
        try
        {
            Directory.CreateDirectory(dir);
            Process.Start(new ProcessStartInfo("explorer.exe", dir) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            SetStatus("打开目录失败：" + ex.Message, Color.Firebrick);
        }
    }
}
