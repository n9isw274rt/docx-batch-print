namespace DocxPrint;

public sealed class SettingsForm : Form
{
    private readonly NumericUpDown _timeout;
    private readonly NumericUpDown _hang;
    private readonly NumericUpDown _pairIntervalMs;
    private readonly CheckBox _pairWaitDrain;
    private readonly NumericUpDown _queueGraceMs;
    private readonly NumericUpDown _queuePollMs;
    private readonly NumericUpDown _statusRefreshSec;
    private readonly NumericUpDown _updateIntervalMin;
    private readonly NumericUpDown _logDays;
    private readonly CheckBox _autoCheck;
    private readonly CheckBox _autoInstall;
    private readonly Label _status;
    private readonly List<CoverSequenceTemplate> _sequenceTemplates;
    private ExternalToolSettings _externalTools;
    private readonly AppSettings _baseForExport;
    private readonly CheckBox _profileEnabled;
    private readonly Dictionary<string, PrinterProfile> _printerProfiles;
    private readonly string _profilePrinter;
    private bool _syncingTuning;

    public SettingsForm(AppSettings cfg, string? activePrinterName = null,
        Action? openLogDirectory = null, Action<Form>? openPrinterDetails = null, bool printerDetailsAvailable = false)
    {
        _sequenceTemplates = CloneTemplates(cfg.CoverSequenceTemplates);
        _externalTools = ExternalToolSettings.From(cfg);
        _baseForExport = SettingsTransfer.Clone(cfg);
        _printerProfiles = CloneProfiles(cfg.PrinterProfiles);
        _profilePrinter = !string.IsNullOrWhiteSpace(activePrinterName) ? activePrinterName.Trim() : (cfg.Printer ?? string.Empty).Trim();
        _printerProfiles.TryGetValue(_profilePrinter, out var initialProfile);

        Text = "设置";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(560, 700));

        _timeout = Number(initialProfile?.TimeoutSec ?? cfg.TimeoutSec, 10, 3600, 10);
        _timeout.AccessibleName = "队列等待超时（秒）";
        _hang = Number(initialProfile?.HangSeconds ?? cfg.HangSeconds, 10, 3600, 10);
        _hang.AccessibleName = "WPS 卡死判定（秒）";
        _pairIntervalMs = Number(initialProfile?.CoverPairStepIntervalMs ?? cfg.CoverPairStepIntervalMs, 0, 60000, 100);
        _pairIntervalMs.AccessibleName = "顺序模板每步间隔（毫秒）";
        _queueGraceMs = Number(initialProfile?.QueueGraceMs ?? cfg.QueueGraceMs, 0, 10000, 100);
        _queueGraceMs.AccessibleName = "队列空窗宽限（毫秒）";
        _queuePollMs = Number(initialProfile?.QueuePollMs ?? cfg.QueuePollMs, 50, 5000, 50);
        _queuePollMs.AccessibleName = "队列轮询（毫秒）";
        _statusRefreshSec = Number(cfg.StatusRefreshSec, 3, 3600, 1);
        _statusRefreshSec.AccessibleName = "打印机状态刷新（秒）";
        _updateIntervalMin = Number(cfg.UpdateCheckIntervalMin, 5, 1440, 1);
        _updateIntervalMin.AccessibleName = "更新检查间隔（分钟）";
        _pairWaitDrain = new CheckBox
        {
            Text = "顺序模板每步先等队列清空",
            AutoSize = true,
            Checked = initialProfile?.CoverPairWaitDrainEachStep ?? cfg.CoverPairWaitDrainEachStep,
            Margin = new Padding(0, 2, 0, 2),
        };
        _profileEnabled = new CheckBox
        {
            Text = _profilePrinter.Length > 0
                ? $"为「{_profilePrinter}」保存专属配置（覆盖上面的超时/间隔等调度参数）"
                : "当前没有选中打印机，无法保存专属配置",
            AutoSize = true,
            MaximumSize = new Size(500, 0),
            Checked = initialProfile is not null,
            Enabled = _profilePrinter.Length > 0,
            Margin = new Padding(0, 2, 0, 2),
        };
        _profileEnabled.CheckedChanged += (_, _) => OnProfileToggled();
        _logDays = Number(cfg.LogRetentionDays, 0, 3650, 5);
        _logDays.AccessibleName = "日志保留天数";

        _autoCheck = new CheckBox
        {
            Text = "启动后检查更新",
            AutoSize = true,
            Checked = cfg.AutoCheckUpdate,
            Margin = new Padding(0, 2, 0, 1),
        };
        _autoInstall = new CheckBox
        {
            Text = "发现新版本后自动下载",
            AutoSize = true,
            Checked = cfg.AutoInstallUpdate,
            Enabled = cfg.AutoCheckUpdate,
            Margin = new Padding(0, 2, 0, 1),
        };
        _autoCheck.CheckedChanged += (_, _) => SyncAutoInstall();

        var sequenceButton = new Button
        {
            Text = "编辑顺序模板…",
            AutoSize = true,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(0, 2, 0, 2),
            AccessibleName = "编辑封面内容输出顺序模板",
        };
        sequenceButton.Click += (_, _) => EditSequenceTemplates();
        var externalToolsButton = new Button
        {
            Text = "外部工具…",
            AutoSize = true,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(0, 2, 0, 2),
            AccessibleName = "配置外部工具",
        };
        externalToolsButton.Click += (_, _) => EditExternalTools();
        var logDirButton = new Button
        {
            Text = "打开日志目录…",
            AutoSize = true,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(0, 2, 0, 2),
            Enabled = openLogDirectory is not null,
            AccessibleName = "打开日志目录",
        };
        logDirButton.Click += (_, _) => openLogDirectory?.Invoke();
        var canShowPrinterDetails = openPrinterDetails is not null && printerDetailsAvailable;
        var printerDetailsButton = new Button
        {
            Text = "打印机详情…",
            AutoSize = true,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(8, 2, 0, 2),
            Enabled = canShowPrinterDetails,
            AccessibleName = "查看打印机详情",
        };
        printerDetailsButton.Click += (_, _) => openPrinterDetails?.Invoke(this);
        var toolFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0),
        };
        toolFlow.Controls.Add(externalToolsButton);
        toolFlow.Controls.Add(printerDetailsButton);
        var exportSettingsButton = new Button
        {
            Text = "导出全部设置…",
            AutoSize = true,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(0, 2, 8, 2),
            AccessibleName = "导出全部设置",
        };
        exportSettingsButton.Click += (_, _) => ExportAllSettings();
        var importSettingsButton = new Button
        {
            Text = "导入设置文件…",
            AutoSize = true,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(0, 2, 0, 2),
            AccessibleName = "导入设置文件",
        };
        importSettingsButton.Click += (_, _) => ImportSettingsFile();
        var transferFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0),
        };
        transferFlow.Controls.Add(exportSettingsButton);
        transferFlow.Controls.Add(importSettingsButton);

        TabPage MakePage(string title, params Control[] groups)
        {
            var page = new TabPage(title)
            {
                AutoScroll = true,
                BackColor = SystemColors.Control,
                Padding = new Padding(6, 4, 6, 4),
            };
            var host = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                Margin = new Padding(0),
                Padding = new Padding(0),
            };
            host.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            foreach (var group in groups)
            {
                host.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                host.Controls.Add(group);
            }
            page.Controls.Add(host);
            return page;
        }

        var printGroup = Group("打印与队列", new (string Label, Control Control, string Hint)[]
        {
            ("队列等待超时（秒）", _timeout,
                "每份送出后等待本机打印队列清空的最长时间；超时会提示并继续下一份。默认 180 秒。"),
            ("WPS 卡死判定（秒）", _hang,
                "单份多久没有进展就判定 WPS 卡死；会重启自己启动的 WPS 并重试当前这份。默认 120 秒。"),
            ("顺序模板每步间隔（毫秒）", _pairIntervalMs,
                "「封面/内容分打」选用顺序模板时（同一文档或两个文件）：每一步送印并等队列清空后，再等这么久才送下一步。默认 1000；0=不等待；范围 0–60000，步进 100。"),
            ("", _pairWaitDrain,
                "默认开启：每步送印后先等本机队列清空，再叠加上面的间隔；关闭仅供调试（会连续送印，可能再次堆积真机队列）。同一文档与两个文件通用。"),
            ("顺序模板", sequenceButton,
                "管理「封面/内容分打」的可选输出顺序（同一文档或两个文件通用）；例如 皮皮皮内皮皮内皮内 = 6 皮 3 内（3-2-1）。同一文档时皮=第 1 页、内=第 2 页起；两个文件时皮=封皮文件、内=内容文件。新建、编辑、删除、实时预览都在模板对话框里；不选模板时仍用默认规则。"),
            ("工具", toolFlow,
                canShowPrinterDetails
                    ? "外部工具… 自动检测并覆盖 Word / 表格 COM 与 PDF-XChange 路径；打印机详情… 只读查看当前打印机的状态、耗材/纸盒、驱动/端口与网络诊断；都不打印、不清队列、不改设置。"
                    : "外部工具… 自动检测并覆盖 Word / 表格 COM 与 PDF-XChange 路径；打印机详情… 当前没有打印机状态快照，请关闭设置、等状态刷新完成后再打开。"),
        });

        var logConfigGroup = Group("日志与配置", new (string Label, Control Control, string Hint)[]
        {
            ("日志保留（天）", _logDays,
                "0 表示永不清理；启动和保存设置时会清理过期日志。默认 30 天。"),
            ("日志目录", logDirButton,
                "打开当前日志文件所在目录（%LOCALAPPDATA%\\DocxPrint\\logs）；不会清理或修改日志。"),
            ("配置导入导出", transferFlow,
                "导出包含全部设置，并带上本页尚未保存的修改；导入会先校验 JSON、备份当前 settings.json，再原子替换为新设置，需重启程序后生效。"),
            ("", new Label
            {
                AutoSize = true,
                MaximumSize = new Size(480, 0),
                ForeColor = SystemColors.GrayText,
                Text = $"数据目录：{AppSettings.DataDir}（可用左下角链接打开）",
                Margin = new Padding(0, 0, 0, 6),
            }, ""),
        });

        var updateGroup = Group("更新", new (string Label, Control Control, string Hint)[]
        {
            ("", _autoCheck, "运行期间按「高级调度 → 更新检查间隔」复查；手动检查随时可用。默认开启。"),
            ("", _autoInstall, "只准备安装包，安装前仍会在弹窗中确认；关闭自动检查时此项不生效。默认开启。"),
        });

        var advancedGroup = Group("高级调度（通常不用改）", new (string Label, Control Control, string Hint)[]
        {
            ("队列空窗宽限（毫秒）", _queueGraceMs,
                "刚送印时打印队列可能还没出现作业；在这段宽限内看不到作业时先等一下再判定为空。默认 2500；0–10000，步进 100。"),
            ("队列轮询（毫秒）", _queuePollMs,
                "等待队列清空时的轮询间隔。默认 250；50–5000，步进 50；越小越灵敏、CPU 略高。"),
            ("状态刷新（秒）", _statusRefreshSec,
                "前台空闲时自动刷新打印机状态的间隔。默认 10 秒；3–3600。"),
            ("更新检查间隔（分钟）", _updateIntervalMin,
                "运行期间自动检查更新的间隔（启动时仍会检查一次）。默认 30 分钟；5–1440。"),
        });
        var profileGroup = Group("按打印机专属配置", new (string Label, Control Control, string Hint)[]
        {
            ("", _profileEnabled,
                "勾选后：本页的队列超时、卡死判定、顺序模板步间隔/每步等队列，以及队列空窗宽限/轮询会保存为当前打印机的专属配置；开始打印该打印机时自动覆盖全局值（其他打印机仍用全局值）。取消勾选并确定会删除此打印机的专属配置并恢复全局值。"),
        });

        var tabs = new TabControl
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
            Padding = new Point(10, 5),
        };
        tabs.TabPages.Add(MakePage("打印与队列", printGroup));
        tabs.TabPages.Add(MakePage("日志 · 更新 · 配置", logConfigGroup, updateGroup));
        tabs.TabPages.Add(MakePage("高级调度", advancedGroup, profileGroup));

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(12, 8, 12, 10),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // intro
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));   // tabs
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // status
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // footer

        var intro = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(520, 0),
            Text = "修改后点「确定」保存并立即生效，无需重启；「恢复默认」只重置字段，不会自动保存。导入设置文件后需重启。",
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, 6),
        };

        _status = new Label
        {
            AutoSize = false,
            Dock = DockStyle.Fill,
            Height = 20,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 2, 0, 4),
        };

        root.Controls.Add(intro, 0, 0);
        root.Controls.Add(tabs, 0, 1);

        // 底部：左边链接与恢复默认，右边取消/确定
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 4, 0, 0),
            AutoSize = true,
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var footerLeft = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0),
        };

        var dataLink = new LinkLabel
        {
            Text = "打开配置目录",
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(2, 8, 12, 0),
        };
        dataLink.LinkClicked += (_, _) => OpenDataDir();
        UiTheme.StyleLink(dataLink);

        var reset = new Button
        {
            Text = "恢复默认",
            AutoSize = true,
            Padding = new Padding(12, 2, 12, 2),
            Margin = new Padding(0),
        };
        reset.Click += (_, _) => ResetDefaults();
        footerLeft.Controls.Add(dataLink);
        footerLeft.Controls.Add(reset);

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        // 经典 Win32 顺序：确定在左、取消在右
        var ok = new Button { Text = "确定", AutoSize = true, Padding = new Padding(16, 2, 16, 2), DialogResult = DialogResult.OK, Margin = new Padding(0, 3, 8, 3) };
        var cancel = new Button { Text = "取消", AutoSize = true, Padding = new Padding(16, 2, 16, 2), DialogResult = DialogResult.Cancel, Margin = new Padding(0, 3, 0, 3) };
        buttons.Controls.Add(ok);
        buttons.Controls.Add(cancel);

        footer.Controls.Add(footerLeft, 0, 0);
        footer.Controls.Add(buttons, 1, 0);
        root.Controls.Add(_status, 0, 2);
        root.Controls.Add(footer, 0, 3);

        Controls.Add(root);
        AcceptButton = ok;
        CancelButton = cancel;
        UiTheme.PolishDialogButtons(this);
    }

    private void SyncAutoInstall()
    {
        _autoInstall.Enabled = _autoCheck.Checked;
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
                    Margin = new Padding(0, 0, 0, 7),
                    MaximumSize = new Size(480, 0),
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
        _syncingTuning = true;
        try
        {
            _timeout.Value = d.TimeoutSec;
            _hang.Value = d.HangSeconds;
            _pairIntervalMs.Value = d.CoverPairStepIntervalMs;
            _pairWaitDrain.Checked = d.CoverPairWaitDrainEachStep;
            _queueGraceMs.Value = d.QueueGraceMs;
            _queuePollMs.Value = d.QueuePollMs;
            _printerProfiles.Clear();
            _profileEnabled.Checked = false;
        }
        finally
        {
            _syncingTuning = false;
        }
        _statusRefreshSec.Value = d.StatusRefreshSec;
        _updateIntervalMin.Value = d.UpdateCheckIntervalMin;
        _sequenceTemplates.Clear();
        _sequenceTemplates.AddRange(CloneTemplates(d.CoverSequenceTemplates));
        _externalTools = ExternalToolSettings.From(d);
        _logDays.Value = d.LogRetentionDays;
        _autoCheck.Checked = d.AutoCheckUpdate;
        _autoInstall.Checked = d.AutoInstallUpdate;
        SyncAutoInstall();
        _status.ForeColor = SystemColors.GrayText;
        _status.Text = "已恢复默认值；点「确定」保存后生效。";
    }

    private void EditSequenceTemplates()
    {
        using var dlg = new CoverSequenceManagerForm(_sequenceTemplates);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        _sequenceTemplates.Clear();
        _sequenceTemplates.AddRange(dlg.CoverSequenceTemplates);
        _status.ForeColor = SystemColors.GrayText;
        _status.Text = $"顺序模板已更新为 {_sequenceTemplates.Count} 条；点「确定」保存后生效。";
    }

    private void EditExternalTools()
    {
        using var dlg = new ExternalToolsForm(_externalTools);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        _externalTools = dlg.Settings;
        _status.ForeColor = SystemColors.GrayText;
        _status.Text = "外部工具设置已更新；点「确定」保存后生效。";
    }

    private static List<CoverSequenceTemplate> CloneTemplates(IReadOnlyList<CoverSequenceTemplate>? source) =>
        (source ?? Array.Empty<CoverSequenceTemplate>())
            .Where(t => t is not null)
            .Select(t => new CoverSequenceTemplate { Id = t.Id ?? string.Empty, Name = t.Name ?? string.Empty, Pattern = t.Pattern ?? string.Empty })
            .ToList();

    private static Dictionary<string, PrinterProfile> CloneProfiles(IReadOnlyDictionary<string, PrinterProfile>? source)
    {
        var copy = new Dictionary<string, PrinterProfile>(StringComparer.OrdinalIgnoreCase);
        if (source is null) return copy;
        foreach (var pair in source)
        {
            if (string.IsNullOrWhiteSpace(pair.Key) || pair.Value is null) continue;
            var p = pair.Value;
            copy[pair.Key.Trim()] = new PrinterProfile
            {
                TimeoutSec = p.TimeoutSec,
                HangSeconds = p.HangSeconds,
                CoverPairStepIntervalMs = p.CoverPairStepIntervalMs,
                CoverPairWaitDrainEachStep = p.CoverPairWaitDrainEachStep,
                QueueGraceMs = p.QueueGraceMs,
                QueuePollMs = p.QueuePollMs,
            };
        }
        return copy;
    }

    private PrinterProfile GlobalTuning() => new()
    {
        TimeoutSec = _baseForExport.TimeoutSec,
        HangSeconds = _baseForExport.HangSeconds,
        CoverPairStepIntervalMs = _baseForExport.CoverPairStepIntervalMs,
        CoverPairWaitDrainEachStep = _baseForExport.CoverPairWaitDrainEachStep,
        QueueGraceMs = _baseForExport.QueueGraceMs,
        QueuePollMs = _baseForExport.QueuePollMs,
    };

    private PrinterProfile CurrentTuning() => new()
    {
        TimeoutSec = (int)_timeout.Value,
        HangSeconds = (int)_hang.Value,
        CoverPairStepIntervalMs = (int)_pairIntervalMs.Value,
        CoverPairWaitDrainEachStep = _pairWaitDrain.Checked,
        QueueGraceMs = (int)_queueGraceMs.Value,
        QueuePollMs = (int)_queuePollMs.Value,
    };

    private void SetTuningValues(PrinterProfile p)
    {
        _syncingTuning = true;
        try
        {
            _timeout.Value = Math.Clamp(p.TimeoutSec, 10, 3600);
            _hang.Value = Math.Clamp(p.HangSeconds, 10, 3600);
            _pairIntervalMs.Value = Math.Clamp(p.CoverPairStepIntervalMs, 0, 60000);
            _pairWaitDrain.Checked = p.CoverPairWaitDrainEachStep;
            _queueGraceMs.Value = Math.Clamp(p.QueueGraceMs, 0, 10000);
            _queuePollMs.Value = Math.Clamp(p.QueuePollMs, 50, 5000);
        }
        finally
        {
            _syncingTuning = false;
        }
    }

    private void OnProfileToggled()
    {
        if (_syncingTuning) return;
        if (_profileEnabled.Checked)
        {
            if (_printerProfiles.TryGetValue(_profilePrinter, out var existing)) SetTuningValues(existing);
            // 新配置：保留当前对话框里的数值作为草稿。
        }
        else
        {
            SetTuningValues(GlobalTuning());
        }
    }

    /// <summary>应用调度参数：启用专属配置时写 PrinterProfiles 并保留全局值；否则写全局值并移除此打印机配置档。</summary>
    public void ApplyTuningTo(AppSettings target)
    {
        if (_profileEnabled.Checked && _profilePrinter.Length > 0)
        {
            _printerProfiles[_profilePrinter] = CurrentTuning();
            target.TimeoutSec = _baseForExport.TimeoutSec;
            target.HangSeconds = _baseForExport.HangSeconds;
            target.CoverPairStepIntervalMs = _baseForExport.CoverPairStepIntervalMs;
            target.CoverPairWaitDrainEachStep = _baseForExport.CoverPairWaitDrainEachStep;
            target.QueueGraceMs = _baseForExport.QueueGraceMs;
            target.QueuePollMs = _baseForExport.QueuePollMs;
        }
        else
        {
            if (_profilePrinter.Length > 0) _printerProfiles.Remove(_profilePrinter);
            var current = CurrentTuning();
            target.TimeoutSec = current.TimeoutSec;
            target.HangSeconds = current.HangSeconds;
            target.CoverPairStepIntervalMs = current.CoverPairStepIntervalMs;
            target.CoverPairWaitDrainEachStep = current.CoverPairWaitDrainEachStep;
            target.QueueGraceMs = current.QueueGraceMs;
            target.QueuePollMs = current.QueuePollMs;
        }
        target.PrinterProfiles = CloneProfiles(_printerProfiles);
    }

    private void ApplyDialogValuesTo(AppSettings target)
    {
        ApplyTuningTo(target);
        target.StatusRefreshSec = (int)_statusRefreshSec.Value;
        target.UpdateCheckIntervalMin = (int)_updateIntervalMin.Value;
        target.CoverSequenceTemplates = CloneTemplates(_sequenceTemplates);
        _externalTools.ApplyTo(target);
        target.LogRetentionDays = (int)_logDays.Value;
        target.AutoCheckUpdate = _autoCheck.Checked;
        target.AutoInstallUpdate = _autoInstall.Checked;
    }

    private void ExportAllSettings()
    {
        using var dlg = new SaveFileDialog
        {
            Title = "导出 DocxPrint 设置",
            Filter = "DocxPrint 设置文件 (*.json)|*.json|所有文件 (*.*)|*.*",
            FileName = $"DocxPrint-settings-{DateTime.Now:yyyyMMdd-HHmmss}.json",
            DefaultExt = "json",
            AddExtension = true,
            OverwritePrompt = true,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var snapshot = SettingsTransfer.Clone(_baseForExport);
        ApplyDialogValuesTo(snapshot);
        if (!SettingsTransfer.Export(snapshot, dlg.FileName, out var error))
        {
            MessageBox.Show(this, error ?? "导出失败。", "导出设置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        _status.ForeColor = SystemColors.GrayText;
        _status.Text = $"已导出全部设置：{dlg.FileName}";
        MessageBox.Show(this, $"已导出全部设置（包含本页尚未保存的修改）：\r\n{dlg.FileName}", "导出设置",
            MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void ImportSettingsFile()
    {
        using var dlg = new OpenFileDialog
        {
            Title = "导入 DocxPrint 设置",
            Filter = "DocxPrint 设置文件 (*.json)|*.json|所有文件 (*.*)|*.*",
            CheckFileExists = true,
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        var imported = SettingsTransfer.ImportFile(dlg.FileName, out var error);
        if (imported is null)
        {
            MessageBox.Show(this, error ?? "设置文件无效。", "导入设置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (MessageBox.Show(this,
                "将用该文件覆盖当前的全部设置（打印模式/份数、顺序模板、外部工具、窗口位置、更新偏好等）。\r\n" +
                $"导入前会把现有 {AppSettings.FilePath} 复制为带时间戳的 .before-import-*.bak 备份。\r\n\r\n" +
                "导入后需要关闭并重新启动本程序才会生效；本页当前未保存的修改会被放弃。继续吗？",
                "导入设置", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;
        var backup = SettingsTransfer.InstallToFile(imported, AppSettings.FilePath, out var installError);
        if (installError is not null)
        {
            MessageBox.Show(this, installError, "导入设置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        SettingsImported = true;
        var backupText = backup is null ? "原设置文件不存在，无需备份。" : $"原设置已备份：{backup}";
        MessageBox.Show(this,
            $"设置已导入：{dlg.FileName}\r\n{backupText}\r\n\r\n请关闭并重新启动本程序后生效。",
            "导入设置", MessageBoxButtons.OK, MessageBoxIcon.Information);
        // 以 Cancel 关闭设置对话框，避免 MainForm 把导入前的旧控件值重新保存覆盖刚导入的文件。
        DialogResult = DialogResult.Cancel;
        Close();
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
    public int CoverPairStepIntervalMs => (int)_pairIntervalMs.Value;
    public bool CoverPairWaitDrainEachStep => _pairWaitDrain.Checked;
    public int QueueGraceMs => (int)_queueGraceMs.Value;
    public int QueuePollMs => (int)_queuePollMs.Value;
    public bool PrinterProfileEnabled => _profileEnabled.Checked;
    public string PrinterProfileName => _profilePrinter;
    public int StatusRefreshSec => (int)_statusRefreshSec.Value;
    public int UpdateCheckIntervalMin => (int)_updateIntervalMin.Value;
    public List<CoverSequenceTemplate> CoverSequenceTemplates => CloneTemplates(_sequenceTemplates);
    public ExternalToolSettings ExternalToolsSettings => _externalTools;
    public int LogRetentionDays => (int)_logDays.Value;
    public bool AutoCheckUpdate => _autoCheck.Checked;
    public bool AutoInstallUpdate => _autoInstall.Checked;
    public bool SettingsImported { get; private set; }
}
