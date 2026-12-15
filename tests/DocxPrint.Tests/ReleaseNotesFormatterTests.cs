using System.Threading;
using Xunit;

namespace DocxPrint.Tests;

public class ReleaseNotesFormatterTests
{
    [Fact]
    public void Render_FormatsCommonMarkdownForUpdateDialog()
    {
        const string markdown = """
            ## 标题一
            - 项 **加粗** 与 `code`
            - 第二项

            > 引用说明

            ```text
            1 1 1 1 | 2 2 2 2
            ```

            [发布页](https://example.com/release)
            """;

        var text = RenderOnSta(markdown);

        Assert.DoesNotContain("##", text);
        Assert.DoesNotContain("**", text);
        Assert.DoesNotContain("```", text);
        Assert.DoesNotContain("> 引用", text);
        Assert.Contains("标题一", text);
        Assert.Contains("•", text);
        Assert.Contains("加粗", text);
        Assert.Contains("1 1 1 1 | 2 2 2 2", text);
        Assert.Contains("发布页", text);
        Assert.Contains("https://example.com/release", text);
    }

    [Fact]
    public void Render_UsesFallbackWhenNotesEmpty()
    {
        var text = RenderOnSta("   ");
        Assert.Contains("没有写更新说明", text);
    }

    private static string RenderOnSta(string markdown)
    {
        string? text = null;
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try
            {
                using var box = new RichTextBox();
                ReleaseNotesFormatter.Render(box, markdown);
                text = box.Text;
            }
            catch (Exception ex)
            {
                error = ex;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        Assert.Null(error);
        return text ?? string.Empty;
    }
}
