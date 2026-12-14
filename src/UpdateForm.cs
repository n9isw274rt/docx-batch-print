namespace DocxPrint;

public sealed class UpdateForm : Form
{
    private readonly UpdateInfo _info;
    private readonly ProgressBar _bar;
    private readonly Label _status;
    private readonly Button _btnInstall;
    private readonly Button _btnLater;
    private readonly Button _btnSkip;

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

        _bar = new ProgressBar { Dock = DockStyle.Top, Height = 14, Visible = false, Margin = new Padding(14, 0, 14, 4) };
        var barHost = new Panel { Dock = DockStyle.Top, Height = 24, Padding = new Padding(14, 0, 14, 4), Visible = false };
        barHost.Controls.Add(_bar);
        _barHost = barHost;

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
        Controls.Add(barHost);
        Controls.Add(_status);
        Controls.Add(header);
        Controls.Add(buttons);

        AcceptButton = _btnInstall;
        CancelButton = _btnLater;
    }

    private readonly Panel _barHost;

    private async Task InstallAsync()
    {
        if (_info.AssetUrl is null) return;

        _btnInstall.Enabled = false;
        _btnSkip.Enabled = false;
        _barHost.Visible = true;
        _bar.Visible = true;
        _status.ForeColor = SystemColors.ControlText;
        _status.Text = "正在下载…";

        var tempRoot = Path.Combine(Path.GetTempPath(), "DocxPrint-update-" + DateTime.Now.ToString("yyyyMMddHHmmss"));
        Directory.CreateDirectory(tempRoot);
        var zip = Path.Combine(tempRoot, "update.zip");

        var progress = new Progress<long>(percent => _bar.Value = (int)Math.Clamp(percent, 0, 100));
        var ok = await UpdateService.DownloadAsync(_info.AssetUrl, zip, progress, CancellationToken.None);
        if (!ok)
        {
            _barHost.Visible = false;
            _btnInstall.Enabled = true;
            _btnSkip.Enabled = true;
            _status.ForeColor = Color.Firebrick;
            _status.Text = "下载失败，请到 Release 页面手动下载。";
            return;
        }

        _status.Text = "正在解压…";
        var extracted = UpdateInstaller.Extract(zip, tempRoot);
        if (extracted is null)
        {
            _barHost.Visible = false;
            _btnInstall.Enabled = true;
            _btnSkip.Enabled = true;
            _status.ForeColor = Color.Firebrick;
            _status.Text = "更新包解压失败。";
            return;
        }

        _status.Text = "准备重启…";
        if (!UpdateInstaller.TryLaunchUpdater(extracted, tempRoot, out var error))
        {
            _barHost.Visible = false;
            _btnInstall.Enabled = true;
            _btnSkip.Enabled = true;
            _status.ForeColor = Color.Firebrick;
            _status.Text = "无法启动更新程序：" + error;
            return;
        }

        Applied = true;
        DialogResult = DialogResult.OK;
        Application.Exit();
    }
}

