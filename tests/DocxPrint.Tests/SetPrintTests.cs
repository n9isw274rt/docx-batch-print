using System.Text.Json;
using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class SetPrintTests
{
    private static readonly string[] MixedPaths =
    {
        @"C:\批次\联络单.docx",
        @"C:\批次\升版图纸.pdf",
        @"C:\批次\签证预算.xlsx",
    };

    [Fact]
    public void Build_MixedSet_RepeatsWholeSetInItemOrder()
    {
        var ranges = new[] { "", " ", "1" };
        var plan = SetPrintPlanBuilder.Build(MixedPaths, ranges, 2, out var error);

        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.Equal(2, plan!.Copies);
        Assert.Equal(6, plan.TotalOccurrences);
        Assert.Collection(plan.EnumerateOccurrences(),
            o => AssertOccurrence(o, 1, 1, PrintFileKind.Word, "全部页"),
            o => AssertOccurrence(o, 1, 2, PrintFileKind.Pdf, "全部页"),
            o => AssertOccurrence(o, 1, 3, PrintFileKind.Spreadsheet, "工作表 1"),
            o => AssertOccurrence(o, 2, 1, PrintFileKind.Word, "全部页"),
            o => AssertOccurrence(o, 2, 2, PrintFileKind.Pdf, "全部页"),
            o => AssertOccurrence(o, 2, 3, PrintFileKind.Spreadsheet, "工作表 1"));
    }

    private static void AssertOccurrence(SetPrintOccurrence occurrence, int set, int item, PrintFileKind kind, string scope)
    {
        Assert.Equal(set, occurrence.SetNumber);
        Assert.Equal(item, occurrence.ItemNumber);
        Assert.Equal(3, occurrence.ItemCount);
        Assert.Equal(kind, occurrence.Item.Kind);
        Assert.Equal(scope, occurrence.Item.Scope);
    }

    [Theory]
    [InlineData("a.docx", "", "全部页")]
    [InlineData("a.docx", " 1,3-5 ", "页 1,3-5")]
    [InlineData("a.pdf", "2", "页 2")]
    [InlineData("a.xlsx", "", "全部工作表")]
    [InlineData("a.xlsx", "1", "工作表 1")]
    [InlineData("a.xls", "1-2,4", "工作表 1-2,4")]
    public void DescribeScope_UsesUnitForFileKind(string file, string pages, string expected)
    {
        Assert.Equal(expected, SetPrintPlanBuilder.DescribeScope(file, pages));
        Assert.True(SetPrintPlanBuilder.ValidateItem(file, pages, out var error));
        Assert.Null(error);
    }

    [Theory]
    [InlineData("a.docx", "0")]
    [InlineData("a.docx", "3-2")]
    [InlineData("a.pdf", "1-2-3")]
    [InlineData("a.xlsx", "1..2")]
    [InlineData("a.xlsx", "abc")]
    public void Build_InvalidRange_ContainsFileAndKindUnit(string file, string pages)
    {
        var plan = SetPrintPlanBuilder.Build(new[] { file }, new[] { pages }, 1, out var error);

        Assert.Null(plan);
        Assert.NotNull(error);
        Assert.Contains(file, error);
        Assert.Contains(file.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ? "工作表" : "页码", error);
    }

    [Fact]
    public void Build_BlankOrNullRanges_DefaultToAll()
    {
        var paths = new[] { "a.docx", "b.xlsx" };
        foreach (var ranges in new[] { (IReadOnlyList<string>?)null, new[] { "", "  " } })
        {
            var plan = SetPrintPlanBuilder.Build(paths, ranges, 1, out var error);
            Assert.Null(error);
            Assert.NotNull(plan);
            Assert.Equal("全部页", plan!.Items[0].Scope);
            Assert.Equal("全部工作表", plan.Items[1].Scope);
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(1000)]
    public void Build_InvalidCopies_IsRejected(int copies)
    {
        var plan = SetPrintPlanBuilder.Build(new[] { "a.docx" }, null, copies, out var error);

        Assert.Null(plan);
        Assert.Contains("整套份数", error);
    }

    [Fact]
    public void Build_NoFiles_IsRejected()
    {
        Assert.Null(SetPrintPlanBuilder.Build(Array.Empty<string>(), null, 2, out var error));
        Assert.Contains("至少需要 1 个文件", error);
    }

    [Fact]
    public void Build_MismatchedRangeCount_IsRejected()
    {
        Assert.Null(SetPrintPlanBuilder.Build(new[] { "a.docx", "b.pdf" }, new[] { "1" }, 1, out var error));
        Assert.Contains("数量", error);
    }

    [Fact]
    public void Build_DuplicateAndUnsupportedFiles_AreRejected()
    {
        Assert.Null(SetPrintPlanBuilder.Build(new[] { @"C:\A\one.docx", @"c:\a\ONE.DOCX" }, null, 1, out var duplicate));
        Assert.Contains("重复", duplicate);

        Assert.Null(SetPrintPlanBuilder.Build(new[] { "notes.txt" }, null, 1, out var unsupported));
        Assert.Contains("不支持", unsupported);

        Assert.Null(SetPrintPlanBuilder.Build(new[] { " " }, null, 1, out var empty));
        Assert.Contains("为空", empty);
    }

    [Fact]
    public void ModeSet_RoundTripsInSettingsJson_AndIsNotSplitCoverRule()
    {
        var json = JsonSerializer.Serialize(new AppSettings { PrintMode = (int)PrintMode.SetPrint });
        var back = JsonSerializer.Deserialize<AppSettings>(json)!;

        Assert.Equal(3, back.PrintMode);
        Assert.Equal(PrintMode.SetPrint, Enum.Parse<PrintMode>("3"));
        Assert.False(new PrintRule(PrintMode.SetPrint, 1, 1, 1).SplitCover);
    }
}
