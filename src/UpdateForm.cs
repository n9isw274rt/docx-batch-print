using System.Diagnostics;

namespace DocxPrint;

/// <summary>
/// 唯一的新版本确认窗口：查看更新说明、确认安装、下载进度、失败重试/手动下载。
/// 无论更新包是否已由后台自动下载，都必须经过这里由用户点「立即更新并重启」。
/// </summary>
public sealed class UpdateForm : Form
{
    private readonly UpdateInfo _info;
    private string? _preDownloadedPath;
    private readonly bool _preDownloadedFromGitee;
    private bool _printing;
    private System.Windows.Forms.Timer? _printWatch;
    private readonly Panel _barHost;
    private readonly ProgressBar _bar;
    private readonly Label _status;
    private readonly Button _btnInstall;
    private readonly Button _btnLater;
    private readonly Button _btnSkip;
    private readonly CancellationTokenSource _cts = new();

    private bool _installing;
    private bool _hasPreDownloaded;
    private bool _applied;

    public bool Skipped { get; private set; }
    public bool Applied => _applied;

    public UpdateForm(UpdateInfo info, string? preDownloadedPath = null, bool printing = false,
        bool preDownloadedFromGitee = false, Func<bool>? printingNow = null)
    {
        _info = info;
        _printing = printing;
        _preDownloadedFromGitee = preDownloadedFromGitee;
        _hasPreDownloaded = !string.IsNullOrWhiteSpace(preDownloadedPath) && File.Exists(preDownloadedPath);
        _preDownloadedPath = _hasPreDownloaded ? preDownloadedPath : null;

        Text = "发现新版本";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(540, 450), new Size(540, 450));

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 6,
            Padding = new Padding(14, 12, 14, 10),
            Margin = new Padding(0),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var header = new Label
        {
            AutoSize = true,
            Text = $"发现新版本 {_info.Tag}",
            Font = new Font(DefaultFont.FontFamily, DefaultFont.SizeInPoints + 3f, FontStyle.Bold),
            ForeColor = Color.FromArgb(20, 30, 45),
            Margin = new Padding(0, 0, 0, 2),
        };

        var sizeText = FormatSize(_info.AssetSize);
        var meta = new Label
        {
            AutoSize = true,
            Text = $"当前版本 {AppInfo.VersionText}  →  {_info.Tag}" +
                   (sizeText.Length > 0 ? $"    ·    更新包约 {sizeText}" : string.Empty),
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, 8),
        };

        var notes = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White,
            DetectUrls = false,
            WordWrap = true,
            HideSelection = false,
            TabStop = false,
            Margin = new Padding(0),
        };
        ReleaseNotesFormatter.Render(notes, _info.Notes);

        var notesHost = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0),
            Margin = new Padding(0, 0, 0, 6),
        };
        notesHost.Controls.Add(notes);

        _bar = new ProgressBar
        {
            Dock = DockStyle.Fill,
            Height = 14,
            Visible = false,
            Margin = new Padding(0),
        };
        _barHost = new Panel
        {
            Dock = DockStyle.Fill,
            Height = 22,
            Visible = false,
            Margin = new Padding(0, 2, 0, 2),
        };
        _barHost.Controls.Add(_bar);

        _status = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(500, 0),
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 6, 0, 8),
        };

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

        var lnkRelease = new LinkLabel
        {
            Text = "打开发布页",
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Margin = new Padding(0, 6, 0, 0),
        };
        lnkRelease.LinkClicked += (_, _) => OpenReleasePage();

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };

        _btnInstall = new Button
        {
            Text = "立即更新并重启",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            Enabled = _info.AssetUrl is not null && !_printing,
        };
        _btnInstall.Click += async (_, _) => await InstallAsync();

        _btnLater = new Button
        {
            Text = "稍后",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            DialogResult = DialogResult.Cancel,
        };

        _btnSkip = new Button
        {
            Text = "跳过此版本",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
        };
        _btnSkip.Click += (_, _) =>
        {
            if (_installing) return;
            Skipped = true;
            DialogResult = DialogResult.OK;
            Close();
        };

        buttons.Controls.Add(_btnInstall);
        buttons.Controls.Add(_btnLater);
        buttons.Controls.Add(_btnSkip);

        footer.Controls.Add(lnkRelease, 0, 0);
        footer.Controls.Add(buttons, 1, 0);

        root.Controls.Add(header, 0, 0);
        root.Controls.Add(meta, 0, 1);
        root.Controls.Add(notesHost, 0, 2);
        root.Controls.Add(_barHost, 0, 3);
        root.Controls.Add(_status, 0, 4);
        root.Controls.Add(footer, 0, 5);
        Controls.Add(root);

        AcceptButton = _btnInstall;
        CancelButton = _btnLater;
        UiTheme.PolishDialogButtons(this);

        ApplyIdleStatus(sizeText);

        // 打印中打开时可以看说明；批次结束后无需关掉重开弹窗，按钮和提示自动恢复可安装。
        if (_printing && printingNow is not null)
        {
            _printWatch = new System.Windows.Forms.Timer { Interval = 400 };
            _printWatch.Tick += (_, _) =>
            {
                if (_installing || printingNow()) return;
                _printWatch?.Stop();
                _printing = false;
                if (IsDisposed) return;
                _btnInstall.Enabled = _info.AssetUrl is not null;
                ApplyIdleStatus(sizeText);
            };
            _printWatch.Start();
        }

        FormClosing += (_, _) =>
        {
            // 下载中关闭窗口 → 取消下载，绝不能“窗口没了还把程序退掉去更新”
            if (_installing && !_applied)
            {
                try { _cts.Cancel(); } catch { }
            }
        };
    }

    private void SetStatus(string text, Color color)
    {
        _status.ForeColor = color;
        _status.Text = text;
    }

    private void ApplyIdleStatus(string sizeText)
    {
        if (_info.AssetUrl is null)
            SetStatus("该版本没有可自动安装的更新包，请打开「打开发布页」手动下载。", SystemColors.GrayText);
        else if (_printing)
            SetStatus(_hasPreDownloaded
                ? "当前正在打印，本批结束后才能更新（安装包已下载并校验）。"
                : "当前正在打印，本批结束后才能更新；可以先查看更新说明。", Color.FromArgb(180, 95, 0));
        else if (_hasPreDownloaded)
            SetStatus("更新包已下载并校验，点击「立即更新并重启」完成安装。", SystemColors.GrayText);
        else
            SetStatus("点击「立即更新并重启」开始下载" +
                      (sizeText.Length > 0 ? $"（约 {sizeText}）" : string.Empty) + "。", SystemColors.GrayText);
    }

    private async Task InstallAsync()
    {
        if (_installing || _printing || _info.AssetUrl is null) return;
        _installing = true;

        _btnInstall.Enabled = false;
        _btnSkip.Enabled = false;
        _btnLater.Enabled = false;
        _barHost.Visible = !(_preDownloadedPath is not null && File.Exists(_preDownloadedPath));
        _bar.Visible = _barHost.Visible;
        _bar.Value = 0;

        string? tempRoot = null;
        var fresh = false;
        try
        {
            string downloadPath;
            if (_preDownloadedPath is not null && File.Exists(_preDownloadedPath))
            {
                tempRoot = Path.GetDirectoryName(_preDownloadedPath)!;
                downloadPath = _preDownloadedPath;
                SetStatus("正在复核更新包…", SystemColors.ControlText);
                // 即使后台已校验过，安装前也必须按同一来源的清单重新确认，不能信任可被替换的预下载文件。
                var recheckSumsUrl = UpdateService.ChecksumUrlForSource(_info, _preDownloadedFromGitee);
                var recheck = await UpdateService.VerifyAsync(downloadPath, _info.AssetName, recheckSumsUrl, _cts.Token);
                if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }
                if (!recheck.Ok)
                {
                    _preDownloadedPath = null;
                    _hasPreDownloaded = false;
                    Cleanup(tempRoot);
                    Fail($"无法确认更新包完整性：{recheck.Message}。请重试。");
                    return;
                }
            }
            else
            {
                _preDownloadedPath = null;
                _hasPreDownloaded = false;
                tempRoot = UpdateInstaller.CreateTempRoot();
                Directory.CreateDirectory(tempRoot);
                downloadPath = Path.Combine(tempRoot, "update.bin");
                fresh = true;
                _barHost.Visible = true;
                _bar.Visible = true;

                SetStatus("正在下载…", SystemColors.ControlText);
                using var timeout = CancellationTokenSource.CreateLinkedTokenSource(_cts.Token);
                timeout.CancelAfter(_info.AssetSize >= 20L * 1024 * 1024
                    ? TimeSpan.FromMinutes(15)
                    : TimeSpan.FromMinutes(3));

                var progress = new Progress<long>(percent =>
                {
                    if (!IsDisposed) _bar.Value = Math.Clamp((int)percent, 0, _bar.Maximum);
                });

                var download = await UpdateService.DownloadUpdateAsync(_info, downloadPath, progress, timeout.Token);
                if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }
                if (!download.Ok)
                {
                    Cleanup(tempRoot);
                    Fail("下载失败，请重试，或点击「打开发布页」手动下载。");
                    return;
                }

                SetStatus("正在校验…", SystemColors.ControlText);
                var sumsUrl = UpdateService.ChecksumUrlForSource(_info, download.UsedGitee);
                var verification = await UpdateService.VerifyAsync(downloadPath, _info.AssetName, sumsUrl, timeout.Token);
                if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }
                if (!verification.Ok)
                {
                    Cleanup(tempRoot);
                    Fail($"无法确认更新包完整性：{verification.Message}。请重试。");
                    return;
                }
            }

            SetStatus("正在准备更新…", SystemColors.ControlText);
            var newExe = UpdateInstaller.Prepare(downloadPath, _info.AssetName, tempRoot);
            if (newExe is null)
            {
                Cleanup(tempRoot);
                _preDownloadedPath = null;
                _hasPreDownloaded = false;
                Fail("更新包无法解压或缺少可执行主程序，请重试。");
                return;
            }

            if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }

            SetStatus("准备重启更新…", SystemColors.ControlText);
            if (!UpdateInstaller.TryLaunchUpdater(newExe, tempRoot, out var error))
            {
                Cleanup(tempRoot);
                _preDownloadedPath = null;
                _hasPreDownloaded = false;
                Fail("无法启动更新程序：" + error);
                return;
            }

            _applied = true;
            DialogResult = DialogResult.OK;
            Application.Exit();
        }
        catch (OperationCanceledException)
        {
            // 用户关闭窗口取消了下载；Silent cleanup，不再弹错误
            if (tempRoot is not null) Cleanup(tempRoot);
        }
        catch (Exception ex)
        {
            if (tempRoot is not null) Cleanup(tempRoot);
            if (fresh)
            {
                _preDownloadedPath = null;
                _hasPreDownloaded = false;
            }
            Fail("更新失败：" + ex.Message);
        }
    }

    private void Fail(string message)
    {
        _installing = false;
        if (IsDisposed) return;

        _barHost.Visible = false;
        _btnInstall.Enabled = !_printing && _info.AssetUrl is not null;
        _btnInstall.Text = "重试";
        _btnSkip.Enabled = true;
        _btnLater.Enabled = true;
        SetStatus(message, Color.Firebrick);
    }

    private void OpenReleasePage()
    {
        try
        {
            Process.Start(new ProcessStartInfo(_info.PageUrl) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            if (!_installing) SetStatus("打开发布页失败：" + ex.Message, Color.Firebrick);
        }
    }

    private static void Cleanup(string? dir)
    {
        try { if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) Directory.Delete(dir, recursive: true); } catch { }
    }

    private static string FormatSize(long bytes)
    {
        if (bytes <= 0) return string.Empty;
        if (bytes < 1024) return $"{bytes} B";
        if (bytes < 1024 * 1024) return $"{Math.Max(1, bytes / 1024)} KB";
        return $"{bytes / 1024.0 / 1024.0:F1} MB";
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _printWatch?.Stop();
            _printWatch?.Dispose();
            _printWatch = null;
            try { _cts.Dispose(); } catch { }
        }
        base.Dispose(disposing);
    }
}
