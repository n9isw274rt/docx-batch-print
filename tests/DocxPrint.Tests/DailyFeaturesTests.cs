using System.IO.Compression;
using System.Text;
using System.Text.Json;
using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class DailyFeaturesTests
{
    [Theory]
    [InlineData("a.DOCX", PrintFileKind.Word)]
    [InlineData("a.doc", PrintFileKind.Word)]
    [InlineData("a.xlsx", PrintFileKind.Spreadsheet)]
    [InlineData("a.XLS", PrintFileKind.Spreadsheet)]
    [InlineData("a.pdf", PrintFileKind.Pdf)]
    public void FileKinds_RecognizeSupportedExtensions(string file, PrintFileKind expected)
    {
        Assert.True(PrintFileKinds.TryGetKind(file, out var kind));
        Assert.Equal(expected, kind);
    }

    [Theory]
    [InlineData("a.csv")]
    [InlineData("a.txt")]
    [InlineData("a.docm")]
    [InlineData("a.pptx")]
    [InlineData("")]
    public void FileKinds_RejectUnsupported(string file)
    {
        Assert.False(PrintFileKinds.TryGetKind(file, out _));
    }

    [Theory]
    [InlineData("winspool,Ne01:", "Ne01:")]
    [InlineData("winspool,Ne00:", "Ne00:")]
    [InlineData(" winspool,Ne123: ", "Ne123:")]
    [InlineData("Ne12:", "Ne12:")]
    [InlineData("winspool,TS004", null)]
    [InlineData("winspool,", null)]
    [InlineData("winspool,Ne01:extra", null)]
    [InlineData("", null)]
    [InlineData(null, null)]
    public void WpsSpreadsheet_ParsesDevicePortAliases(string? deviceValue, string? expected)
    {
        Assert.Equal(expected, WpsSpreadsheetPrint.ParsePortAlias(deviceValue));
    }

    [Fact]
    public void WpsSpreadsheet_EmptyPrinterName_IsRejected()
    {
        Assert.False(WpsSpreadsheetPrint.TryGetActivePrinter("", out _, out var error));
        Assert.NotNull(error);
    }

    [Theory]
    [InlineData("Excel.Application", "HP on Ne01:")]
    [InlineData("Excel.Application.16", "HP on Ne01:")]
    [InlineData("My.Excel.Application", "HP on Ne01:")]
    [InlineData("KET.Application", "HP 在 Ne01:")]
    [InlineData(null, "HP 在 Ne01:")]
    public void WpsSpreadsheet_ActivePrinterAlias_UsesOnForAnyExcelProgId(string? progId, string expected)
    {
        Assert.Equal(expected, WpsSpreadsheetPrint.FormatActivePrinter("HP", "Ne01:", progId));
    }

    [Fact]
    public void WpsSpreadsheet_WorksheetJobs_UseSheetIndexesNotPrintPages()
    {
        var all = WpsSpreadsheetPrint.BuildWorksheetJobs(3, 1, "", out var error);
        Assert.Null(error);
        Assert.Equal(new[] { 1, 2, 3 }, all);

        Assert.Equal(new[] { 1, 3 }, WpsSpreadsheetPrint.BuildWorksheetJobs(3, 1, "1,3", out _));
        Assert.Equal(new[] { 2, 3 }, WpsSpreadsheetPrint.BuildWorksheetJobs(3, 1, "2-3", out _));
        // 多份时每一份内按工作表升序完整重复，而不是把所有份堆在某个工作表。
        Assert.Equal(new[] { 2, 3, 2, 3 }, WpsSpreadsheetPrint.BuildWorksheetJobs(3, 2, "3,2", out _));
        Assert.Equal(new[] { 1, 2, 3, 1, 2, 3 }, WpsSpreadsheetPrint.BuildWorksheetJobs(3, 2, "", out _));
        Assert.Equal(new[] { 1, 2, 3 }, WpsSpreadsheetPrint.BuildWorksheetJobs(3, 1, "3,1-2", out _));
        Assert.Equal(new[] { 2 }, WpsSpreadsheetPrint.BuildWorksheetJobs(3, 1, "2,2", out _));
    }

    [Theory]
    [InlineData(3, 1, "4")]
    [InlineData(3, 1, "0")]
    [InlineData(3, 1, "1-2-3")]
    [InlineData(3, 1, "abc")]
    [InlineData(3, 0, "")]
    [InlineData(0, 1, "")]
    public void WpsSpreadsheet_InvalidWorksheetJobs_AreRejected(int sheets, int copies, string pages)
    {
        Assert.Null(WpsSpreadsheetPrint.BuildWorksheetJobs(sheets, copies, pages, out var error));
        Assert.False(string.IsNullOrEmpty(error));
    }

    [Fact]
    public void WpsSpreadsheet_OutOfRangeError_MentionsWorksheets()
    {
        Assert.Null(WpsSpreadsheetPrint.BuildWorksheetJobs(3, 1, "4", out var error));
        Assert.Contains("工作表", error);
    }

    [Fact]
    public void Settings_DailyIntervalAndPages_RoundTripAndDefaultLegacy()
    {
        var defaults = new AppSettings();
        Assert.Equal(0, defaults.DailyIntervalSec);
        Assert.Equal(string.Empty, defaults.DailyPages);

        var json = JsonSerializer.Serialize(new AppSettings { DailyIntervalSec = 12, DailyPages = "1,3,5-7" });
        var back = JsonSerializer.Deserialize<AppSettings>(json)!;
        Assert.Equal(12, back.DailyIntervalSec);
        Assert.Equal("1,3,5-7", back.DailyPages);

        var old = JsonSerializer.Deserialize<AppSettings>("""{"Copies":2}""")!;
        Assert.Equal(0, old.DailyIntervalSec);
        Assert.Equal(string.Empty, old.DailyPages);
    }

    [Theory]
    [InlineData("1,3,5-7")]
    [InlineData("1,3,5-7,3")]
    [InlineData("5-7,3,1")]
    [InlineData("1,3,5~7")]
    [InlineData("1，3，5－7")]
    public void DailyPages_MultiRange_ParsesIntoThreeOrderedRanges(string pages)
    {
        var ranges = PrintPlanBuilder.ParsePageRanges(pages, totalPages: 10, out var error);
        Assert.Null(error);
        Assert.NotNull(ranges);
        Assert.Equal(new[] { PageRange.Exact(1, 1), PageRange.Exact(3, 3), PageRange.Exact(5, 7) }, ranges);
    }

    [Fact]
    public void DailyPages_NormalizesSpacesAndMergesOverlappingOrAdjacentRanges()
    {
        var ranges = PrintPlanBuilder.ParsePageRanges(" 3 ， 1-2 、 5～6 ; 4-5 ", totalPages: 6, out var error);
        Assert.Null(error);
        Assert.Equal(new[] { PageRange.Exact(1, 6) }, ranges);

        var dedup = PrintPlanBuilder.ParsePageRanges("2,2,3", totalPages: 5, out _);
        Assert.Equal(new[] { PageRange.Exact(2, 3) }, dedup);
    }

    [Theory]
    [InlineData("abc")]
    [InlineData("0")]
    [InlineData("5-2")]
    [InlineData("1-6")]
    [InlineData("1,,3")]
    [InlineData("1,")]
    [InlineData(",1")]
    [InlineData("1-2-3")]
    [InlineData("1-")]
    [InlineData("-3")]
    [InlineData("1, 9")]
    public void DailyPages_InvalidExpressions_AreRejected(string pages)
    {
        Assert.Null(PrintPlanBuilder.ParsePageRanges(pages, totalPages: 5, out var error));
        Assert.NotNull(error);
    }

    [Fact]
    public void DailyPages_EmptyMeansAll_AndUnknownTotalPagesStillValidatesSyntax()
    {
        var all = PrintPlanBuilder.ParsePageRanges("  ", 0, out var error);
        Assert.Null(error);
        Assert.Equal(new[] { PageRange.All }, all);

        // 页数未知时只做语法校验；实际页数由引擎打开文档/读取 PDF 后验证。
        Assert.NotNull(PrintPlanBuilder.ParsePageRanges("1-6", 0, out _));
        Assert.Null(PrintPlanBuilder.ParsePageRanges("abc", 0, out _));
    }

    [Fact]
    public void DailyPlan_SingleRangeWithoutInterval_KeepsOneJobWithCopies()
    {
        var plan = PrintPlanBuilder.Build(null, 5, 3, "2-5", out var error);
        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.False(plan!.PaceBetweenSegments);
        var seg = Assert.Single(plan.Segments);
        Assert.Equal(PageRange.Exact(2, 5), seg.Pages);
        Assert.Equal(3, seg.Copies);
    }

    [Fact]
    public void DailyPlan_MultiRangeWithCopies_PrintsEachCopyInOrder()
    {
        var plan = PrintPlanBuilder.Build(null, 6, 2, "1,3,5-6", out var error);
        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.False(plan!.PaceBetweenSegments);
        Assert.Equal(6, plan.Segments.Count);
        Assert.Equal(new[] { 1, 3, 5, 1, 3, 5 }, plan.Segments.Select(s => s.Pages.From));
        Assert.Equal(new[] { 1, 3, 6, 1, 3, 6 }, plan.Segments.Select(s => s.Pages.To));
        Assert.All(plan.Segments, s => Assert.Equal(1, s.Copies));
    }

    [Fact]
    public void DailyPlan_Interval_ExpandsCopiesIntoPacedOneCopyJobs()
    {
        var plan = PrintPlanBuilder.Build(null, 6, 3, "1,3,5-6", intervalSec: 4, perCopyJobs: false, out var error);
        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.True(plan!.PaceBetweenSegments);
        Assert.Equal(9, plan.Segments.Count);
        Assert.Equal(new[] { 1, 3, 5, 1, 3, 5, 1, 3, 5 }, plan.Segments.Select(s => s.Pages.From));
        Assert.All(plan.Segments, s => Assert.Equal(1, s.Copies));
        Assert.Null(plan.PhysicalPages);
    }

    [Fact]
    public void DailyPlan_IntervalWithWholeDocument_ExpandsCopiesAndKeepsPhysicalPageFormula()
    {
        var plan = PrintPlanBuilder.Build(null, 5, 2, "", intervalSec: 10, perCopyJobs: false, out var error);
        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.True(plan!.PaceBetweenSegments);
        Assert.Equal(2, plan.Segments.Count);
        Assert.All(plan.Segments, s => { Assert.Equal(PageRange.All, s.Pages); Assert.Equal(1, s.Copies); });
        Assert.Equal(10, plan.PhysicalPages);
    }

    [Fact]
    public void DailyPlan_PerCopyJobs_ExpandsEvenWithoutInterval()
    {
        var plan = PrintPlanBuilder.Build(null, 5, 3, "2-4", intervalSec: 0, perCopyJobs: true, out var error);
        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.False(plan!.PaceBetweenSegments);
        Assert.Equal(3, plan.Segments.Count);
        Assert.All(plan.Segments, s => { Assert.Equal(PageRange.Exact(2, 4), s.Pages); Assert.Equal(1, s.Copies); });
    }

    [Fact]
    public void DailyPlan_NegativeInterval_IsRejected()
    {
        Assert.Null(PrintPlanBuilder.Build(null, 5, 1, "", -1, false, out var error));
        Assert.NotNull(error);
    }

    [Fact]
    public void PdfPageCounter_CountsUncompressedPageObjects()
    {
        var path = Path.GetTempFileName();
        try
        {
            var pdf = "%PDF-1.4\n1 0 obj << /Type /Pages /Count 3 /Kids [] >> endobj\n" +
                      "2 0 obj << /Type /Page /Parent 1 0 R >> endobj\n" +
                      "3 0 obj << /Type /Page /Parent 1 0 R >> endobj\n" +
                      "4 0 obj << /Type /Page /Parent 1 0 R >> endobj\n%%EOF";
            File.WriteAllText(path, pdf, Encoding.ASCII);
            Assert.True(PdfPageCounter.TryGetPageCount(path, out var pages, out var error));
            Assert.Null(error);
            Assert.Equal(3, pages);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void PdfPageCounter_InflatesCompressedObjectStreamPages()
    {
        var path = Path.GetTempFileName();
        try
        {
            var objects = "1 0 2 0 << /Type /Page /Parent 9 0 R >> << /Type /Page /Parent 9 0 R >>";
            byte[] compressed;
            using (var ms = new MemoryStream())
            {
                using (var z = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true))
                {
                    var raw = Encoding.ASCII.GetBytes(objects);
                    z.Write(raw, 0, raw.Length);
                }
                compressed = ms.ToArray();
            }
            using (var file = File.Create(path))
            {
                var header = Encoding.ASCII.GetBytes("%PDF-1.5\n5 0 obj << /Type /ObjStm /N 2 /First 6 /Filter /FlateDecode /Length " + compressed.Length + " >>\nstream\n");
                var footer = Encoding.ASCII.GetBytes("\nendstream\nendobj\n%%EOF");
                file.Write(header, 0, header.Length);
                file.Write(compressed, 0, compressed.Length);
                file.Write(footer, 0, footer.Length);
            }
            Assert.True(PdfPageCounter.TryGetPageCount(path, out var pages, out var error));
            Assert.Null(error);
            Assert.Equal(2, pages);
        }
        finally { File.Delete(path); }
    }

    [Theory]
    [InlineData("")]
    [InlineData("not a pdf")]
    public void PdfPageCounter_RejectsGarbage(string content)
    {
        var path = Path.GetTempFileName();
        try
        {
            File.WriteAllText(path, content, Encoding.ASCII);
            Assert.False(PdfPageCounter.TryGetPageCount(path, out _, out var error));
            Assert.NotNull(error);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void PdfEditorStartInfo_UsesSilentDefaultsAndQuotedPrinterName()
    {
        var all = PdfXChangeCli.BuildStartInfo(@"D:\x\PDFXEdit.exe", @"D:\docs\a b.pdf", "Xerox GPD 资料室", 5, new[] { PageRange.All });
        Assert.Equal(@"D:\x\PDFXEdit.exe", all.FileName);
        Assert.False(all.UseShellExecute);
        Assert.True(all.CreateNoWindow);
        Assert.Equal("/print:default=no;showui=no;printer=\"Xerox GPD 资料室\";pages=1-5 \"D:\\docs\\a b.pdf\"", all.Arguments);

        var range = PdfXChangeCli.BuildStartInfo(@"D:\x\PDFXEdit.exe", "a.pdf", "priPrinter", 9, new[] { PageRange.Exact(3, 7) });
        Assert.Equal("/print:default=no;showui=no;printer=\"priPrinter\";pages=3-7 \"a.pdf\"", range.Arguments);

        var single = PdfXChangeCli.BuildStartInfo(@"D:\x\PDFXEdit.exe", "a.pdf", "priPrinter", 9, new[] { PageRange.Exact(4, 4) });
        Assert.Equal("/print:default=no;showui=no;printer=\"priPrinter\";pages=4 \"a.pdf\"", single.Arguments);

        var multi = PdfXChangeCli.BuildStartInfo(@"D:\x\PDFXEdit.exe", "a b.pdf", "priPrinter", 9,
            new[] { PageRange.Exact(1, 1), PageRange.Exact(3, 3), PageRange.Exact(5, 7) }, copies: 2);
        Assert.Equal("/print:default=no;showui=no;printer=\"priPrinter\";pages=1,3,5-7 \"a b.pdf\" \"a b.pdf\"", multi.Arguments);
    }
}
