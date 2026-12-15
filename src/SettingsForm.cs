namespace DocxPrint;

public sealed class SettingsForm : Form
{
    private readonly NumericUpDown _timeout;
    private readonly NumericUpDown _hang;
    private readonly NumericUpDown _logDays;
    private readonly CheckBox _autoCheck;
    private readonly CheckBox _autoInstall;

    public SettingsForm(AppSettings cfg)
    {
        Text = "设置";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(500, 432);

        _timeout = Number(cfg.TimeoutSec, 10, 3600, 10);
        _hang = Number(cfg.HangSeconds, 10, 3600, 10);
        _logDays = Number(cfg.LogRetentionDays, 0, 3650, 5);

        _autoCheck = new CheckBox
        {
            Text = "启动后检查更新（运行期间每 30 分钟复查）",
            AutoSize = true,
            Checked = cfg.AutoCheckUpdate,
            Margin = new Padding(0, 3, 0, 3),
        };
        _autoInstall = new CheckBox
        {
            Text = "发现新版本后自动下载（安装前仍会确认）",
            AutoSize = true,
            Checked = cfg.AutoInstallUpdate,
            Margin = new Padding(0, 3, 0, 3),
        };

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(12, 10, 12, 10),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        root.Controls.Add(Group("打印", new (string, Control, string)[]
        {
            ("每份等待队列清空（秒）", _timeout, "送出后等打印机队列排空的最长时间，超时则继续下一份。"),
            ("WPS 无响应判定（秒）", _hang, "超过这个时间没有回应，就重启 WPS 并重试当前这份。"),
        }), 0, 0);

        root.Controls.Add(Group("日志", new (string, Control, string)[]
        {
            ("保留天数", _logDays, "0 表示永不清理。日志位于「日志目录」按钮所指的位置。"),
        }), 0, 1);

        root.Controls.Add(Group("更新", new (string, Control, string)[]
        {
            ("", _autoCheck, ""),
            ("", _autoInstall, ""),
        }), 0, 2);

        // 底部：左边链接、右边按钮，两栏各自贴边，不再挤出窗口
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 8, 0, 0),
            AutoSize = true,
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var dataLink = new LinkLabel
        {
            Text = "打开配置与日志目录",
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(2, 9, 0, 0),
        };
        dataLink.LinkClicked += (_, _) => OpenDataDir();

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };

        var ok = new Button { Text = "确定", AutoSize = true, Padding = new Padding(16, 2, 16, 2), DialogResult = DialogResult.OK };
        var cancel = new Button { Text = "取消", AutoSize = true, Padding = new Padding(16, 2, 16, 2), DialogResult = DialogResult.Cancel };
        var reset = new Button { Text = "恢复默认", AutoSize = true, Padding = new Padding(12, 2, 12, 2) };
        reset.Click += (_, _) => ResetDefaults();

        buttons.Controls.Add(ok);
        buttons.Controls.Add(cancel);
        buttons.Controls.Add(reset);

        footer.Controls.Add(dataLink, 0, 0);
        footer.Controls.Add(buttons, 1, 0);
        root.Controls.Add(footer, 0, 3);

        Controls.Add(root);
        AcceptButton = ok;
        CancelButton = cancel;
    }

    private static NumericUpDown Number(int value, int min, int max, int step)
    {
        var n = new NumericUpDown
        {
            Minimum = min,
            Maximum = max,
            Increment = step,
            Value = Math.Clamp(value, min, max),
            Width = 96,
            TextAlign = HorizontalAlignment.Right,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 2, 0, 2),
        };
        // 设置项也按一格一步，避免滚动页面时误改
        n.MouseWheel += (_, e) =>
        {
            if (e is HandledMouseEventArgs handled) handled.Handled = true;
            var delta = e.Delta > 0 ? n.Increment : -n.Increment;
            n.Value = Math.Clamp(n.Value + delta, n.Minimum, n.Maximum);
        };
        return n;
    }

    private static GroupBox Group(string title, (string Label, Control Control, string Hint)[] rows)
    {
        var box = new GroupBox
        {
            Text = title,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Top,
            Padding = new Padding(10, 8, 10, 10),
            Margin = new Padding(0, 0, 0, 8),
        };

        // 两列：标签 / 控件。提示文字单独占满下一行，不参与列宽计算，避免把窗口撑宽
        var grid = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Margin = new Padding(0),
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var row = 0;
        foreach (var (label, control, hint) in rows)
        {
            if (!string.IsNullOrEmpty(label))
            {
                grid.Controls.Add(new Label
                {
                    Text = label,
                    AutoSize = true,
                    Anchor = AnchorStyles.Left,
                    Margin = new Padding(0, 7, 12, 3),
                }, 0, row);
                grid.Controls.Add(control, 1, row);
                row++;
            }
            else
            {
                grid.Controls.Add(control, 0, row);
                grid.SetColumnSpan(control, 2);
                row++;
            }

            if (!string.IsNullOrEmpty(hint))
            {
                var hintLabel = new Label
                {
                    Text = hint,
                    AutoSize = true,
                    ForeColor = SystemColors.GrayText,
                    Anchor = AnchorStyles.Left,
                    Margin = new Padding(0, 0, 0, 8),
                    MaximumSize = new Size(440, 0),
                };
                grid.Controls.Add(hintLabel, 0, row);
                grid.SetColumnSpan(hintLabel, 2);
                row++;
            }
        }

        grid.RowCount = row;
        for (var i = 0; i < row; i++) grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        box.Controls.Add(grid);
        return box;
    }

    private void ResetDefaults()
    {
        var d = new AppSettings();
        _timeout.Value = d.TimeoutSec;
        _hang.Value = d.HangSeconds;
        _logDays.Value = d.LogRetentionDays;
        _autoCheck.Checked = d.AutoCheckUpdate;
        _autoInstall.Checked = d.AutoInstallUpdate;
    }

    private static void OpenDataDir()
    {
        try
        {
            Directory.CreateDirectory(AppSettings.DataDir);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", AppSettings.DataDir)
            {
                UseShellExecute = true,
            });
        }
        catch { }
    }

    public int TimeoutSec => (int)_timeout.Value;
    public int HangSeconds => (int)_hang.Value;
    public int LogRetentionDays => (int)_logDays.Value;
    public bool AutoCheckUpdate => _autoCheck.Checked;
    public bool AutoInstallUpdate => _autoInstall.Checked;
}

