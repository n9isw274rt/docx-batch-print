using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public sealed class PrintPlanTests
{
    private static PrintPlan BuildCover(int cover, int content, int pages)
    {
        var plan = PrintPlanBuilder.Build(PrintRule.Cover(cover, content), pages, 1, string.Empty, out var error);
        Assert.NotNull(plan);
        Assert.Null(error);
        return plan!;
    }

    private static void AssertSegments(PrintPlan plan, params (PageRange Pages, int Copies)[] expected)
    {
        Assert.Equal(expected.Length, plan.Segments.Count);
        for (var i = 0; i < expected.Length; i++)
        {
            Assert.Equal(expected[i].Pages, plan.Segments[i].Pages);
            Assert.Equal(expected[i].Copies, plan.Segments[i].Copies);
        }
    }

    [Fact]
    public void FourCoversThreeContents_FivePages_PrintsExtraCoverThenThreeFullCopies()
    {
        var plan = BuildCover(4, 3, 5);

        AssertSegments(plan, (PageRange.Exact(1, 1), 1), (PageRange.All, 3));
        Assert.Equal(16, plan.PhysicalPages);   // 4 + 3 * (5 - 1)
    }

    [Fact]
    public void SixCoversThreeContents_FivePages_PrintsThreeExtraCoversThenThreeFullCopies()
    {
        var plan = BuildCover(6, 3, 5);

        AssertSegments(plan, (PageRange.Exact(1, 1), 3), (PageRange.All, 3));
        Assert.Equal(18, plan.PhysicalPages);   // 6 + 3 * 4
    }

    [Fact]
    public void EqualCoversAndContents_IsJustWholeCopies()
    {
        var plan = BuildCover(3, 3, 5);

        AssertSegments(plan, (PageRange.All, 3));
        Assert.Equal(15, plan.PhysicalPages);
    }

    [Fact]
    public void FiveCoversThreeContents_PrintsTwoExtraCovers()
    {
        var plan = BuildCover(5, 3, 5);

        AssertSegments(plan, (PageRange.Exact(1, 1), 2), (PageRange.All, 3));
        Assert.Equal(17, plan.PhysicalPages);
    }

    [Fact]
    public void CoverAndContent_OnePageDocument_IsRejected()
    {
        Assert.Null(PrintPlanBuilder.Build(PrintRule.Cover(4, 3), 1, 1, string.Empty, out var error));
        Assert.Contains("1 页", error);
    }

    [Fact]
    public void EqualCoversAndContents_OnePageDocument_IsAllowed()
    {
        var plan = BuildCover(3, 3, 1);

        AssertSegments(plan, (PageRange.All, 3));
        Assert.Equal(3, plan.PhysicalPages);
    }

    [Fact]
    public void FewerCoversThanContents_IsRejected()
    {
        Assert.Null(PrintPlanBuilder.Build(PrintRule.Cover(3, 4), 5, 1, string.Empty, out var error));
        Assert.Contains("不能小于", error);
    }

    [Theory]
    [InlineData(0, 3)]
    [InlineData(3, 0)]
    [InlineData(-1, 3)]
    public void NonPositiveCopies_AreRejected(int cover, int content)
    {
        Assert.Null(PrintPlanBuilder.Build(PrintRule.Cover(cover, content), 5, 1, string.Empty, out _));
    }

    [Fact]
    public void UnknownPageCount_IsRejectedForCoverMode()
    {
        Assert.Null(PrintPlanBuilder.Build(PrintRule.Cover(4, 3), 0, 1, string.Empty, out var error));
        Assert.NotNull(error);
    }

    [Fact]
    public void DifferentPageCounts_UseTheRightPhysicalPageFormula()
    {
        Assert.Equal(6, BuildCover(3, 3, 2).PhysicalPages);     // 3/3: 3 * 2
        Assert.Equal(4 + 2 * 1, BuildCover(4, 2, 2).PhysicalPages);
        Assert.Equal(4 + 3 * 9, BuildCover(4, 3, 10).PhysicalPages);
    }

    [Fact]
    public void DailyMode_UsesCopiesAndNoPageRange()
    {
        var plan = PrintPlanBuilder.Build(null, 5, 3, string.Empty, out var error);

        Assert.NotNull(plan);
        Assert.Null(error);
        AssertSegments(plan!, (PageRange.All, 3));
        Assert.Equal(15, plan!.PhysicalPages);
    }

    [Fact]
    public void DailyMode_WholeRuleBehavesLikeDefault()
    {
        var plan = PrintPlanBuilder.Build(PrintRule.Whole, 5, 2, string.Empty, out _);

        Assert.NotNull(plan);
        AssertSegments(plan!, (PageRange.All, 2));
    }

    [Theory]
    [InlineData("1", 1, 1, null)]
    [InlineData("2-5", 2, 5, null)]
    public void DailyMode_PageRangeString_IsParsedIntoRange(string pages, int from, int to, int? physical)
    {
        var plan = PrintPlanBuilder.Build(null, 5, 2, pages, out var error);

        Assert.NotNull(plan);
        Assert.Null(error);
        AssertSegments(plan!, (PageRange.Exact(from, to), 2));
        Assert.Equal(physical, plan!.PhysicalPages);
    }

    [Theory]
    [InlineData("abc")]
    [InlineData("0")]
    [InlineData("5-2")]
    [InlineData("1-6")]
    public void DailyMode_InvalidPageRange_IsRejected(string pages)
    {
        Assert.Null(PrintPlanBuilder.Build(null, 5, 1, pages, out var error));
        Assert.NotNull(error);
    }

    [Fact]
    public void DailyMode_ZeroCopies_IsRejected()
    {
        Assert.Null(PrintPlanBuilder.Build(null, 5, 0, string.Empty, out var error));
        Assert.NotNull(error);
    }
}
