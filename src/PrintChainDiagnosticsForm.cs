namespace DocxPrint;

/// <summary>打印链路诊断窗口（只读；不打印、不清队列、不改系统设置）。</summary>
public sealed class PrintChainDiagnosticsForm : Form
{
    private readonly PrinterEntry _printer;
    private readonly PrinterStatusSnapshot? _snapshot;
    private readonly TextBox _text;
    private readonly Button _reload;
    private readonly Label _status;
    private CancellationTokenSource? _cts;

    public PrintChainDiagnosticsForm(PrinterEntry printer, PrinterStatusSnapshot? snapshot)
    {
        _printer = printer;
        _snapshot = snapshot;

        Text = "打印链路诊断";
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(760, 600), new Size(600, 420));
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(12),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var header = new Label
        {
            Text = $"打印链路诊断 · {printer.Name}",
            AutoSize = true,
            Font = new Font(DefaultFont.FontFamily, DefaultFont.SizeInPoints + 2f, FontStyle.Bold),
            Margin = new Padding(0, 0, 0, 8),
        };
        _text = new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            Dock = DockStyle.Fill,
            ScrollBars = ScrollBars.Vertical,
            WordWrap = true,
            BackColor = Color.White,
            AccessibleName = "打印链路诊断报告",
            Margin = new Padding(0),
        };

        var bottom = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            WrapContents = false,
            Margin = new Padding(0, 8, 0, 0),
        };
        var close = new Button
        {
            Text = "关闭",
            AutoSize = true,
            MinimumSize = new Size(80, 0),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(6, 0, 0, 0),
        };
        var copy = new Button { Text = "复制报告", AutoSize = true, Margin = new Padding(6, 0, 0, 0) };
        copy.Click += (_, _) => CopyReport();
        _reload = new Button { Text = "重新检测", AutoSize = true, Margin = new Padding(6, 0, 0, 0) };
        _reload.Click += async (_, _) => await ReloadAsync();
        _status = new Label
        {
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Text = "准备检测…",
            Margin = new Padding(0, 6, 8, 0),
        };
        bottom.Controls.Add(close);
        bottom.Controls.Add(copy);
        bottom.Controls.Add(_reload);
        bottom.Controls.Add(_status);
        root.Controls.Add(header, 0, 0);
        root.Controls.Add(_text, 0, 1);
        root.Controls.Add(bottom, 0, 2);
        Controls.Add(root);
        AcceptButton = close;
        CancelButton = close;

        Shown += async (_, _) => await ReloadAsync();
        FormClosed += (_, _) =>
        {
            try { _cts?.Cancel(); } catch { }
        };
    }

    private async Task ReloadAsync()
    {
        _cts?.Cancel();
        _cts?.Dispose();
        var cts = new CancellationTokenSource();
        _cts = cts;
        _reload.Enabled = false;
        _status.Text = "正在检测（只读，不会打印）…";
        try
        {
            var report = await PrintChainDiagnostics.DiagnoseAsync(_printer, _snapshot, cts.Token);
            if (IsDisposed || cts.IsCancellationRequested) return;
            _text.Text = report;
            _text.SelectionStart = 0;
            _status.Text = $"检测完成 {DateTime.Now:HH:mm:ss}（只读）";
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) when (!IsDisposed && !cts.IsCancellationRequested)
        {
            _text.Text = "诊断失败：" + ex.Message;
            _status.Text = "检测失败";
        }
        finally
        {
            if (!IsDisposed) _reload.Enabled = true;
        }
    }

    private void CopyReport()
    {
        try
        {
            Clipboard.SetText(_text.Text);
            _status.Text = "已复制到剪贴板";
        }
        catch { _status.Text = "复制失败，请手动选择文本"; }
    }
}
