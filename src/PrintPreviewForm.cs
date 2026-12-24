namespace DocxPrint;

/// <summary>规则/页数估算预览窗（只读文本，可复制）。</summary>
public sealed class PrintPreviewForm : Form
{
    private readonly TextBox _text;
    private readonly Label _status;

    public PrintPreviewForm(string report)
    {
        Text = "规则 / 页数预览";
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(760, 600);
        MinimumSize = new Size(600, 420);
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
            Text = "打印规则与页数估算（仅预览，不会打印）",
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
            Font = new Font(DefaultFont.FontFamily, 9f),
            Text = report,
            AccessibleName = "打印规则与页数预览",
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
        var copy = new Button { Text = "复制预览", AutoSize = true, Margin = new Padding(6, 0, 0, 0) };
        _status = new Label
        {
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Text = "估算基于文件属性/PDF 结构；最终以实际排版为准。",
            Margin = new Padding(0, 6, 8, 0),
        };
        copy.Click += (_, _) =>
        {
            try { Clipboard.SetText(_text.Text); _status.Text = "已复制到剪贴板"; }
            catch { _status.Text = "复制失败，请手动选择文本"; }
        };
        bottom.Controls.Add(close);
        bottom.Controls.Add(copy);
        bottom.Controls.Add(_status);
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
}
