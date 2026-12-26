using System.IO.Compression;
using Xunit;

namespace DocxPrint.Tests;

public class PrintPreviewTests
{
    private static string NewTempDir()
    {
        var dir = Path.Combine(Path.GetTempPath(), "DocxPrintPreview-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string MakeDocx(string dir, string name, int? pages)
    {
        var path = Path.Combine(dir, name);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        if (pages.HasValue)
        {
            var entry = zip.CreateEntry("docProps/app.xml");
            using var writer = new StreamWriter(entry.Open());
            writer.Write($"<?xml version=\"1.0\"?><Properties><Pages>{pages}</Pages></Properties>");
        }
        return path;
    }

    private static string MakeXlsx(string dir, string name, int sheets)
    {
        var path = Path.Combine(dir, name);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        var entry = zip.CreateEntry("xl/workbook.xml");
        using var writer = new StreamWriter(entry.Open());
        writer.Write("<workbook><sheets>" + string.Concat(Enumerable.Repeat("<sheet name=\"x\"/>", sheets)) + "</sheets></workbook>");
        return path;
    }

    private static string MakePdf(string dir, string name, int pages)
    {
        var path = Path.Combine(dir, name);
        File.WriteAllText(path, "%PDF-1.4\n" + string.Concat(Enumerable.Repeat("/Type /Page\n", pages)));
        return path;
    }

    private static PrintPreviewInput Daily(int copies, string pages = "") =>
        new(0, 0, 1, 1, null, null, 1, 1, 1, copies, pages, 0, true, 1000);

    [Fact]
    public void ReadFileInfo_ReadsDocxPropertyPagesXlsxSheetsAndPdfPages()
    {
        var dir = NewTempDir();
        try
        {
            var docx = MakeDocx(dir, "a.docx", 4);
            var noPages = MakeDocx(dir, "b.docx", null);
            var xlsx = MakeXlsx(dir, "c.xlsx", 3);
            var pdf = MakePdf(dir, "d.pdf", 2);

            Assert.Equal(4, PrintPreviewBuilder.ReadFileInfo(docx).Pages);
            Assert.Null(PrintPreviewBuilder.ReadFileInfo(noPages).Pages);
            Assert.Equal(3, PrintPreviewBuilder.ReadFileInfo(xlsx).Sheets);
            Assert.Equal(2, PrintPreviewBuilder.ReadFileInfo(pdf).Pages);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void DualFileTemplate_EstimatesPerPairAndTotalPages()
    {
        var dir = NewTempDir();
        try
        {
            var cover = MakeDocx(dir, "项目A-封皮.docx", 1);
            var content = MakeDocx(dir, "项目A-内容.docx", 4);
            var input = new PrintPreviewInput(1, 1, 6, 3, "6皮3内（3-2-1）", "皮皮皮内皮皮内皮内",
                1, 1, 1, 1, "", 0, true, 1000);

            var report = PrintPreviewBuilder.Build(new[] { cover, content }, input);

            Assert.Contains("配对：1 对", report);
            Assert.Contains("皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1", report);
            Assert.Contains("6×1 + 3×4 = 18 页", report);
            Assert.Contains("合计估算：18 页", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void SameDocDefaultRule_EstimatesAndFlagsTooShortDoc()
    {
        var dir = NewTempDir();
        try
        {
            var doc4 = MakeDocx(dir, "正文4页.docx", 4);
            var doc1 = MakeDocx(dir, "单页.docx", 1);
            var input = new PrintPreviewInput(1, 0, 6, 3, null, null, 1, 1, 1, 1, "", 0, true, 1000);

            var report = PrintPreviewBuilder.Build(new[] { doc4, doc1 }, input);

            Assert.Contains("先补 3 张封皮", report);
            Assert.Contains("6×1 + 3×3 = 15 页", report);
            Assert.Contains("不足 2 页，会失败", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void PageGroupedRule_EstimatesOrFlagsInsufficientPages()
    {
        var dir = NewTempDir();
        try
        {
            var doc4 = MakeDocx(dir, "a.docx", 4);
            var doc1 = MakeDocx(dir, "b.docx", 1);
            var input = new PrintPreviewInput(2, 0, 1, 1, null, null, 2, 2, 3, 1, "", 0, true, 1000);
            var report = PrintPreviewBuilder.Build(new[] { doc4, doc1 }, input);

            Assert.Contains("2×2 + 2×3 = 10 页", report);
            Assert.Contains("页数不足（需 > 2），会失败", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void DailyRule_EstimatesPdfAndListsSpreadsheetSheets()
    {
        var dir = NewTempDir();
        try
        {
            var pdf = MakePdf(dir, "a.pdf", 2);
            var report = PrintPreviewBuilder.Build(new[] { pdf }, Daily(3));
            Assert.Contains("全部页未裁剪的粗估：6 页", report);
            Assert.Contains("PDF：2 页", report);

            var xlsx = MakeXlsx(dir, "b.xlsx", 3);
            var sheetReport = PrintPreviewBuilder.Build(new[] { pdf, xlsx }, Daily(1));
            Assert.Contains("XLSX：3 个工作表", sheetReport);
            Assert.Contains("部分文件无法预览页数", sheetReport);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void InvalidTemplate_IsReportedWithoutThrowing()
    {
        var dir = NewTempDir();
        try
        {
            var doc = MakeDocx(dir, "a.docx", 4);
            var input = new PrintPreviewInput(1, 0, 6, 3, "坏模板", "皮A内", 1, 1, 1, 1, "", 0, true, 1000);
            var report = PrintPreviewBuilder.Build(new[] { doc }, input);
            Assert.Contains("无效", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void DualFilePreview_HonorsDualSwappedAndFlipsRolesAndEstimate()
    {
        var dir = NewTempDir();
        try
        {
            var cover = MakeDocx(dir, "封皮.docx", 1);
            var content = MakeDocx(dir, "内容.docx", 4);
            var input = new PrintPreviewInput(1, 1, 6, 3, "6皮3内（3-2-1）", "皮皮皮内皮皮内皮内",
                1, 1, 1, 1, "", 0, true, 1000, DualSwapped: true);
            var report = PrintPreviewBuilder.Build(new[] { cover, content }, input);

            Assert.Contains("封皮：内容.docx；内容：封皮.docx", report);
            Assert.Contains("6×4 + 3×1 = 27 页", report);
            Assert.DoesNotContain("6×1 + 3×4", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void Preview_CoverModeWithPdf_ReportsListWouldBeRejected()
    {
        var dir = NewTempDir();
        try
        {
            var doc = MakeDocx(dir, "正文.docx", 4);
            var pdf = MakePdf(dir, "附件.pdf", 2);
            var input = new PrintPreviewInput(1, 0, 6, 3, null, null, 1, 1, 1, 1, "", 0, true, 1000);
            var report = PrintPreviewBuilder.Build(new[] { doc, pdf }, input);

            Assert.Contains("无法按当前模式打印", report);
            Assert.Contains("附件.pdf", report);
            Assert.DoesNotContain("6×1 + 3×3 = 15 页", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void DailyPreview_PageRangeSelectsSubsetAndRejectsInvalidRange()
    {
        var dir = NewTempDir();
        try
        {
            var pdf = MakePdf(dir, "a.pdf", 3);
            var selected = PrintPreviewBuilder.Build(new[] { pdf }, Daily(2, "2-3"));
            Assert.Contains("按页范围「2-3」的估算：共 4 页", selected);
            Assert.DoesNotContain("全部页未裁剪的粗估", selected);

            var invalid = PrintPreviewBuilder.Build(new[] { pdf }, Daily(2, "9"));
            Assert.Contains("页范围无效", invalid);
            Assert.DoesNotContain("共 0 页", invalid);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void SetPrintPreview_MixedFormats_UsesPerItemRangesAndWholeSetCopies()
    {
        var dir = NewTempDir();
        try
        {
            var docx = MakeDocx(dir, "联络单.docx", 3);
            var pdf = MakePdf(dir, "图纸.pdf", 2);
            var xlsx = MakeXlsx(dir, "预算.xlsx", 2);
            var input = new PrintPreviewInput(3, 0, 1, 1, null, null, 1, 1, 1, 2, "", 0, true, 1000,
                false, new[] { "", "", "1" });

            var report = PrintPreviewBuilder.Build(new[] { docx, pdf, xlsx }, input);

            Assert.Contains("模式：成套打印", report);
            Assert.Contains("整套份数：2 套；每套 3 项", report);
            Assert.Contains("全部页：约 3 页/套 × 2 套 = 6 页", report);
            Assert.Contains("全部页：约 2 页/套 × 2 套 = 4 页", report);
            Assert.Contains("工作表 1：1 个工作表/套 × 2 套 = 2 个工作表", report);
            Assert.Contains("Word/PDF 估算合计：10 页", report);
            Assert.DoesNotContain("无法按当前模式打印", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }

    [Fact]
    public void SetPrintPreview_OutOfRangeWorksheet_IsReportedForThatItem()
    {
        var dir = NewTempDir();
        try
        {
            var xlsx = MakeXlsx(dir, "预算.xlsx", 2);
            var input = new PrintPreviewInput(3, 0, 1, 1, null, null, 1, 1, 1, 1, "", 0, true, 1000,
                false, new[] { "3" });

            var report = PrintPreviewBuilder.Build(new[] { xlsx }, input);

            Assert.Contains("工作表 3", report);
            Assert.Contains("工作表范围无效或超出", report);
        }
        finally { try { Directory.Delete(dir, true); } catch { } }
    }
}
