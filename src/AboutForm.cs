using System.Diagnostics;

namespace DocxPrint;

public sealed class AboutForm : Form
{
    public AboutForm()
    {
        Text = "关于";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 7,
            Padding = new Padding(16, 14, 16, 12),
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var title = new Label
        {
            Text = "docx 批量打印",
            AutoSize = true,
            Font = new Font(DefaultFont.FontFamily, DefaultFont.SizeInPoints + 4f, FontStyle.Bold),
            Margin = new Padding(0, 0, 0, 2),
        };

        var version = new Label
        {
            Text = $"版本 {AppInfo.VersionText}    .NET {Environment.Version}",
            AutoSize = true,
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, 10),
        };

        var desc = new Label
        {
            Text = "批量打印 docx：串行送印、按打印队列判定完成。\r\n" +
                   "依赖 WPS Office（KWPS.Application）与 Windows 打印后台。",
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 10),
        };

        var link = new LinkLabel
        {
            Text = AppInfo.RepoUrl,
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4),
        };
        link.LinkClicked += (_, _) =>
        {
            try { Process.Start(new ProcessStartInfo(AppInfo.RepoUrl) { UseShellExecute = true }); }
            catch { }
        };

        var logLink = new LinkLabel
        {
            Text = "打开日志目录",
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 12),
        };
        logLink.LinkClicked += (_, _) =>
        {
            try
            {
                var dir = Path.Combine(AppSettings.DataDir, "logs");
                Directory.CreateDirectory(dir);
                Process.Start(new ProcessStartInfo("explorer.exe", dir) { UseShellExecute = true });
            }
            catch { }
        };

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Margin = new Padding(0),
        };
        var ok = new Button { Text = "确定", AutoSize = true, Padding = new Padding(14, 2, 14, 2), DialogResult = DialogResult.OK };
        buttons.Controls.Add(ok);

        layout.Controls.Add(title, 0, 0);
        layout.Controls.Add(version, 0, 1);
        layout.Controls.Add(desc, 0, 2);
        layout.Controls.Add(link, 0, 3);
        layout.Controls.Add(logLink, 0, 4);
        layout.Controls.Add(buttons, 0, 5);

        Controls.Add(layout);
        AcceptButton = ok;
        CancelButton = ok;

        ClientSize = new Size(430, 250);
    }
}
