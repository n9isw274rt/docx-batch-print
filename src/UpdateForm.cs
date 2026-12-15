namespace DocxPrint;

public sealed class UpdateForm : Form
{
    private readonly UpdateInfo _info;
    private readonly Panel _barHost;
    private readonly ProgressBar _bar;
    private readonly Label _status;
    private readonly Button _btnInstall;
    private readonly Button _btnLater;
    private readonly Button _btnSkip;
    private readonly CancellationTokenSource _cts = new();

    private bool _installing;

    public bool Skipped { get; private set; }
    public bool Applied { get; private set; }

    public UpdateForm(UpdateInfo info)
    {
        _info = info;

        Text = "发现新版本";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(480, 360);

        var header = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = false,
            Height = 46,
            Padding = new Padding(14, 12, 14, 0),
            Text = $"新版本 {_info.Tag}（当前 {AppInfo.VersionText}）",
            Font = new Font(DefaultFont.FontFamily, DefaultFont.SizeInPoints + 1.5f, FontStyle.Bold),
        };

        var notes = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White,
            Text = string.IsNullOrWhiteSpace(_info.Notes) ? "（这个版本没有写更新说明）" : _info.Notes,
            Margin = new Padding(0),
        };

        var notesHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(14, 0, 14, 8) };
        notesHost.Controls.Add(notes);

        _bar = new ProgressBar { Dock = DockStyle.Fill, Height = 14, Visible = false, Margin = new Padding(0) };
        _barHost = new Panel { Dock = DockStyle.Top, Height = 24, Padding = new Padding(14, 2, 14, 4), Visible = false };
        _barHost.Controls.Add(_bar);

        _status = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = false,
            Height = 22,
            TextAlign = ContentAlignment.MiddleLeft,
            Padding = new Padding(14, 0, 14, 0),
            ForeColor = SystemColors.GrayText,
            Text = _info.AssetUrl is null ? "该版本没有可自动安装的包，请到 Release 页面下载。" : string.Empty,
        };

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Padding = new Padding(8, 4, 12, 10),
        };

        _btnInstall = new Button
        {
            Text = "立即更新",
            AutoSize = true,
            Padding = new Padding(14, 2, 14, 2),
            Enabled = _info.AssetUrl is not null,
        };
        _btnInstall.Click += async (_, _) => await InstallAsync();

        _btnLater = new Button { Text = "稍后", AutoSize = true, Padding = new Padding(14, 2, 14, 2), DialogResult = DialogResult.Cancel };
        _btnSkip = new Button { Text = "跳过此版本", AutoSize = true, Padding = new Padding(14, 2, 14, 2) };
        _btnSkip.Click += (_, _) => { Skipped = true; DialogResult = DialogResult.OK; Close(); };

        buttons.Controls.Add(_btnInstall);
        buttons.Controls.Add(_btnLater);
        buttons.Controls.Add(_btnSkip);

        Controls.Add(notesHost);
        Controls.Add(_barHost);
        Controls.Add(_status);
        Controls.Add(header);
        Controls.Add(buttons);

        AcceptButton = _btnInstall;
        CancelButton = _btnLater;

        FormClosing += (_, _) =>
        {
            // 下载中关闭窗口 → 取消下载，绝不能"窗口没了还把程序退掉去更新"
            if (_installing && !Applied)
            {
                try { _cts.Cancel(); } catch { }
            }
        };
    }

    private async Task InstallAsync()
    {
        if (_installing || _info.AssetUrl is null) return;
        _installing = true;

        _btnInstall.Enabled = false;
        _btnSkip.Enabled = false;
        _btnLater.Enabled = false;
        _barHost.Visible = true;
        _bar.Visible = true;
        _status.ForeColor = SystemColors.ControlText;
        _status.Text = "正在下载…";

        var tempRoot = UpdateInstaller.CreateTempRoot();
        var zip = Path.Combine(tempRoot, "update.bin");

        try
        {
            Directory.CreateDirectory(tempRoot);
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(_cts.Token);
            timeout.CancelAfter(_info.AssetSize >= 20L * 1024 * 1024
                ? TimeSpan.FromMinutes(15)
                : TimeSpan.FromMinutes(3));

            var progress = new Progress<long>(percent =>
            {
                if (!IsDisposed) _bar.Value = (int)Math.Clamp(percent, 0, 100);
            });

            var ok = await UpdateService.DownloadAsync(_info.AssetUrl, zip, progress, timeout.Token);
            if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }

            if (!ok)
            {
                Cleanup(tempRoot);
                Fail("下载失败，请到 Release 页面手动下载。");
                return;
            }

            _status.Text = "正在校验…";
            var verified = await UpdateService.VerifyAsync(zip, _info.AssetName, _info.SumsUrl, timeout.Token);
            if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }
            if (verified == false)
            {
                Cleanup(tempRoot);
                Fail("校验失败：下载的文件与发布方提供的 SHA256 不一致。");
                return;
            }

            _status.Text = "正在准备…";
            var newExe = UpdateInstaller.Prepare(zip, _info.AssetName, tempRoot);
            if (newExe is null)
            {
                Cleanup(tempRoot);
                Fail("更新包无法解压或缺少可执行主程序。");
                return;
            }

            if (_cts.IsCancellationRequested || IsDisposed) { Cleanup(tempRoot); return; }

            _status.Text = "准备重启…";
            if (!UpdateInstaller.TryLaunchUpdater(newExe, tempRoot, out var error))
            {
                Cleanup(tempRoot);
                Fail("无法启动更新程序：" + error);
                return;
            }

            Applied = true;
            DialogResult = DialogResult.OK;
            Application.Exit();
        }
        catch (OperationCanceledException)
        {
            Cleanup(tempRoot);
        }
        catch (Exception ex)
        {
            Cleanup(tempRoot);
            Fail("更新失败：" + ex.Message);
        }
    }

    private void Fail(string message)
    {
        _installing = false;
        if (IsDisposed) return;

        _barHost.Visible = false;
        _btnInstall.Enabled = true;
        _btnSkip.Enabled = true;
        _btnLater.Enabled = true;
        _status.ForeColor = Color.Firebrick;
        _status.Text = message;
    }

    private static void Cleanup(string dir)
    {
        try { if (Directory.Exists(dir)) Directory.Delete(dir, recursive: true); } catch { }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _cts.Dispose();
        base.Dispose(disposing);
    }
}
