using System.Text;

namespace DocxPrint;

/// <summary>
/// 把 Release 的 Markdown 说明排成可读的 RichTextBox 内容：
/// 标题加粗放大、列表转圆点、`行内代码` 换等宽字体、链接显示为「文字（URL）」。
/// 不引第三方 Markdown 库；只处理更新说明里实际会出现的简单语法。
/// </summary>
public static class ReleaseNotesFormatter
{
    private static readonly Color TextColor = Color.FromArgb(45, 50, 60);
    private static readonly Color HeadingColor = Color.FromArgb(25, 35, 50);
    private static readonly Color CodeColor = Color.FromArgb(125, 50, 25);
    private static readonly Color LinkColor = Color.FromArgb(0, 70, 160);

    public static void Render(RichTextBox box, string? markdown)
    {
        box.Clear();
        if (string.IsNullOrWhiteSpace(markdown))
        {
            box.ForeColor = SystemColors.GrayText;
            box.Text = "（这个版本没有写更新说明）";
            return;
        }

        var baseFont = box.Font;
        var codeFont = new Font("Consolas", Math.Max(8f, baseFont.SizeInPoints - 0.5f));
        var lines = markdown.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        var firstLine = true;
        var inCodeBlock = false;

        foreach (var raw in lines)
        {
            var line = raw.TrimEnd();
            if (line.TrimStart().StartsWith("```"))
            {
                inCodeBlock = !inCodeBlock;
                if (inCodeBlock && !firstLine) box.AppendText("\n");
                continue;
            }

            if (inCodeBlock)
            {
                box.SelectionIndent = 14;
                AppendRun(box, line.Length == 0 ? " " : line, codeFont, CodeColor);
                box.AppendText("\n");
                box.SelectionIndent = 0;
                firstLine = false;
                continue;
            }

            if (line.Length == 0)
            {
                box.AppendText("\n");
                firstLine = false;
                continue;
            }

            if (line.Trim() is "---" or "***" or "___")
            {
                box.AppendText("\n");
                continue;
            }

            if (line.StartsWith("> "))
            {
                box.SelectionIndent = 14;
                AppendInline(box, line[2..], baseFont, Color.FromArgb(80, 90, 105), baseFont);
                box.AppendText("\n");
                box.SelectionIndent = 0;
                firstLine = false;
                continue;
            }

            var heading = 0;
            while (heading < line.Length && line[heading] == '#') heading++;
            if (heading is >= 1 and <= 4 && heading < line.Length && line[heading] == ' ')
            {
                var text = line[(heading + 1)..].Trim();
                if (!firstLine) box.AppendText("\n");
                var extra = heading switch
                {
                    1 => 2.5f,
                    2 => 1.2f,
                    _ => 0.5f,
                };
                var headingFont = new Font(baseFont.FontFamily, Math.Max(8f, baseFont.SizeInPoints + extra), FontStyle.Bold);
                AppendInline(box, text, headingFont, HeadingColor, baseFont);
                box.AppendText("\n");
                firstLine = false;
                continue;
            }

            if (line.StartsWith("- ") || line.StartsWith("* "))
            {
                box.SelectionIndent = 14;
                box.SelectionHangingIndent = 12;
                AppendRun(box, "•  ", baseFont, HeadingColor);
                AppendInline(box, line[2..], baseFont, TextColor, baseFont);
                box.AppendText("\n");
                box.SelectionIndent = 0;
                box.SelectionHangingIndent = 0;
                firstLine = false;
                continue;
            }

            AppendInline(box, line, baseFont, TextColor, baseFont);
            box.AppendText("\n");
            firstLine = false;
        }

        box.SelectionStart = 0;
        box.SelectionLength = 0;
        if (box.IsHandleCreated) box.ScrollToCaret();
    }

    private static void AppendInline(RichTextBox box, string text, Font font, Color color, Font baseFont)
    {
        var normal = new StringBuilder();
        var i = 0;

        void Flush()
        {
            if (normal.Length == 0) return;
            AppendRun(box, normal.ToString(), font, color);
            normal.Clear();
        }

        while (i < text.Length)
        {
            if (i + 1 < text.Length && text[i] == '*' && text[i + 1] == '*')
            {
                var end = text.IndexOf("**", i + 2, StringComparison.Ordinal);
                if (end > i + 2)
                {
                    Flush();
                    var bold = new Font(font, FontStyle.Bold);
                    AppendRun(box, text[(i + 2)..end], bold, color);
                    i = end + 2;
                    continue;
                }
            }

            if (text[i] == '`')
            {
                var end = text.IndexOf('`', i + 1);
                if (end > i)
                {
                    Flush();
                    var code = new Font("Consolas", Math.Max(8f, baseFont.SizeInPoints - 0.5f));
                    AppendRun(box, text[(i + 1)..end], code, CodeColor);
                    i = end + 1;
                    continue;
                }
            }

            if (text[i] == '[')
            {
                var mid = text.IndexOf("](", i + 1, StringComparison.Ordinal);
                if (mid > i)
                {
                    var close = text.IndexOf(')', mid + 2);
                    if (close > mid)
                    {
                        Flush();
                        var label = text[(i + 1)..mid];
                        var url = text[(mid + 2)..close];
                        var link = new Font(font, FontStyle.Underline);
                        AppendRun(box, label, link, LinkColor);
                        AppendRun(box, $"（{url}）", font, SystemColors.GrayText);
                        i = close + 1;
                        continue;
                    }
                }
            }

            normal.Append(text[i]);
            i++;
        }

        Flush();
    }

    private static void AppendRun(RichTextBox box, string text, Font font, Color color)
    {
        box.SelectionFont = font;
        box.SelectionColor = color;
        box.AppendText(text);
    }
}
