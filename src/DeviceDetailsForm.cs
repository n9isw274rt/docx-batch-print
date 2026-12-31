using System.Diagnostics;

namespace DocxPrint;

/// <summary>打印机状态详情（只读）。内容来自当前 PrinterStatusSnapshot 的完整 tooltip。</summary>
public sealed class DeviceDetailsForm : Form
{
    private readonly TextBox _text;
    private readonly Label _hint;

    public DeviceDetailsForm(string printerName, PrinterStatusSnapshot snapshot, PrinterEntry? printer = null)
    {
        Text = "打印机详情";
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        UiFormFit.Configure(this, new Size(700, 560), new Size(560, 400));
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
            Text = $"{printerName} · 状态详情",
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
            Text = snapshot.Tooltip,
            AccessibleName = "打印机状态详情",
            Margin = new Padding(0),
        };

        var buttonRow = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = new Padding(0),
        };
        var close = new Button
        {
            Text = "关闭",
            AutoSize = true,
            MinimumSize = new Size(80, 0),
            DialogResult = DialogResult.Cancel,
            Margin = new Padding(6, 0, 0, 0),
        };
        var openWeb = new Button
        {
            Text = "打开打印机网页",
            AutoSize = true,
            Enabled = !string.IsNullOrWhiteSpace(snapshot.WebUrl),
            Margin = new Padding(6, 0, 0, 0),
        };
        openWeb.Click += (_, _) => OpenWeb(snapshot.WebUrl);
        var copy = new Button
        {
            Text = "复制诊断信息",
            AutoSize = true,
            Margin = new Padding(6, 0, 0, 0),
        };
        copy.Click += (_, _) => CopyDetails();
        Button? diagnostics = null;
        if (printer is not null)
        {
            diagnostics = new Button
            {
                Text = "打印链路诊断…",
                AutoSize = true,
                Margin = new Padding(6, 0, 0, 0),
            };
            var targetPrinter = printer;
            diagnostics.Click += (_, _) =>
            {
                using var form = new PrintChainDiagnosticsForm(targetPrinter, snapshot);
                form.ShowDialog(this);
            };
        }
        _hint = new Label
        {
            Text = "只读探测；关闭后点“刷新”可重新获取。",
            AutoSize = false,
            AutoEllipsis = true,
            Dock = DockStyle.Fill,
            Height = 22,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 6, 0, 0),
        };

        buttonRow.Controls.Add(close);
        buttonRow.Controls.Add(openWeb);
        buttonRow.Controls.Add(copy);
        if (diagnostics is not null) buttonRow.Controls.Add(diagnostics);
        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 1,
            RowCount = 2,
            Margin = new Padding(0, 8, 0, 0),
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottom.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        bottom.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        bottom.Controls.Add(buttonRow, 0, 0);
        bottom.Controls.Add(_hint, 0, 1);
        root.Controls.Add(header, 0, 0);
        root.Controls.Add(_text, 0, 1);
        root.Controls.Add(bottom, 0, 2);
        Controls.Add(root);

        AcceptButton = close;
        CancelButton = close;
        Shown += (_, _) =>
        {
            _text.SelectionStart = 0;
            _text.SelectionLength = 0;
        };
    }

    private void CopyDetails()
    {
        try
        {
            Clipboard.SetText(_text.Text);
            _hint.Text = "已复制到剪贴板。";
        }
        catch
        {
            _hint.Text = "复制失败，请手动选择文本。";
        }
    }

    private void OpenWeb(string? url)
    {
        if (string.IsNullOrWhiteSpace(url)) return;
        try
        {
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"无法打开浏览器：{ex.Message}", "打印机详情",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
