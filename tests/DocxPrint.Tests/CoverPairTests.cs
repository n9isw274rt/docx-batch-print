using System.Text.Json;
using Xunit;

namespace DocxPrint.Tests;

public class CoverPairTests
{
    private static string Roles(CoverPairPlan plan) =>
        string.Concat(plan.Steps.SelectMany(s => Enumerable.Repeat(s.Role == CoverFileRole.Cover ? '皮' : '内', s.Copies)));

    [Fact]
    public void SixCoversThreeContents_KeepsOriginalInterleavedOrder()
    {
        var plan = CoverPairPlanBuilder.Build(6, 3, out var error);

        Assert.NotNull(plan);
        Assert.Null(error);
        Assert.Equal(3, plan!.ExtraCoverCopies);
        // 6 皮 3 内：封,封,封,封,内,封,内,封,内
        Assert.Equal(new string('皮', 4) + "内皮内皮内", Roles(plan));
        Assert.Equal(new[]
        {
            new CoverPairStep(CoverFileRole.Cover, 4),
            new CoverPairStep(CoverFileRole.Content, 1),
            new CoverPairStep(CoverFileRole.Cover, 1),
            new CoverPairStep(CoverFileRole.Content, 1),
            new CoverPairStep(CoverFileRole.Cover, 1),
            new CoverPairStep(CoverFileRole.Content, 1),
        }, plan.Steps);
        var total = plan.Steps.Where(s => s.Role == CoverFileRole.Cover).Sum(s => s.Copies);
        Assert.Equal(6, total);
        Assert.Equal(3, plan.Steps.Where(s => s.Role == CoverFileRole.Content).Sum(s => s.Copies));
    }

    [Fact]
    public void FourCoversThreeContents_MatchesOldCoverModeCovers()
    {
        var plan = CoverPairPlanBuilder.Build(4, 3, out _);
        Assert.NotNull(plan);
        // 旧规则四皮三内：封,封,内容,封,内容,封,内容
        Assert.Equal(new string('皮', 2) + "内皮内皮内", Roles(plan!));
        Assert.Equal(new[]
        {
            new CoverPairStep(CoverFileRole.Cover, 2),
            new CoverPairStep(CoverFileRole.Content, 1),
            new CoverPairStep(CoverFileRole.Cover, 1),
            new CoverPairStep(CoverFileRole.Content, 1),
            new CoverPairStep(CoverFileRole.Cover, 1),
            new CoverPairStep(CoverFileRole.Content, 1),
        }, plan.Steps);
    }

    [Fact]
    public void EqualCopies_AlternatesCoverAndContent()
    {
        var plan = CoverPairPlanBuilder.Build(3, 3, out _);
        Assert.NotNull(plan);
        Assert.Equal(new[] { new CoverPairStep(CoverFileRole.Cover, 1), new CoverPairStep(CoverFileRole.Content, 1),
            new CoverPairStep(CoverFileRole.Cover, 1), new CoverPairStep(CoverFileRole.Content, 1),
            new CoverPairStep(CoverFileRole.Cover, 1), new CoverPairStep(CoverFileRole.Content, 1) }, plan!.Steps);
        Assert.Equal("皮内皮内皮内", Roles(plan));
    }

    [Fact]
    public void SixCoversOneContent_PrintsAllSixCoversThenOneContent()
    {
        var plan = CoverPairPlanBuilder.Build(6, 1, out _);
        Assert.NotNull(plan);
        Assert.Equal(new[] { new CoverPairStep(CoverFileRole.Cover, 6), new CoverPairStep(CoverFileRole.Content, 1) }, plan!.Steps);
    }

    [Theory]
    [InlineData(3, 4)]
    [InlineData(0, 3)]
    [InlineData(3, 0)]
    [InlineData(-1, 3)]
    [InlineData(3, -1)]
    public void InvalidCopies_AreRejected(int coverCopies, int contentCopies)
    {
        var plan = CoverPairPlanBuilder.Build(coverCopies, contentCopies, out var error);
        Assert.Null(plan);
        Assert.False(string.IsNullOrWhiteSpace(error));
        if (coverCopies > 0 && contentCopies > 0)
            Assert.Contains("不能小于", error);
    }

    [Fact]
    public void PhysicalPages_UsesEachFileOwnPageCountAndCopies()
    {
        var plan = CoverPairPlanBuilder.Build(6, 3, out _)!;
        Assert.Equal(18, plan.PhysicalPages(1, 4));       // 6*1 + 3*4
        Assert.Equal(3 * 2 + 3 * 5, CoverPairPlanBuilder.Build(3, 3, out _)!.PhysicalPages(2, 5));
    }

    [Fact]
    public void Pairer_RecognizesCoverOrReportNameAsCoverInEitherListOrder()
    {
        var a = CoverFilePairer.Pair(@"D:\x\封皮.docx", @"D:\x\内容.docx");
        Assert.NotNull(a);
        Assert.EndsWith("封皮.docx", a!.CoverPath);
        Assert.EndsWith("内容.docx", a.ContentPath);
        Assert.Equal("按文件名识别", a.Basis);

        var b = CoverFilePairer.Pair(@"D:\x\内容.docx", @"D:\x\【封皮】42718.docx");
        Assert.NotNull(b);
        Assert.EndsWith("【封皮】42718.docx", b!.CoverPath);

        var c = CoverFilePairer.Pair(@"D:\x\报验资料.docx", @"D:\x\正文.docx");
        Assert.NotNull(c);
        Assert.EndsWith("报验资料.docx", c!.CoverPath);
        Assert.EndsWith("正文.docx", c.ContentPath);

        var d = CoverFilePairer.Pair(@"D:\x\内容.docx", @"D:\x\报验单.docx");
        Assert.NotNull(d);
        Assert.EndsWith("报验单.docx", d!.CoverPath);
        Assert.EndsWith("内容.docx", d.ContentPath);

        var e = CoverFilePairer.Pair(@"D:\x\内容.docx", @"D:\x\报审资料.docx");
        Assert.NotNull(e);
        Assert.EndsWith("报审资料.docx", e!.CoverPath);
        Assert.EndsWith("内容.docx", e.ContentPath);

        var f = CoverFilePairer.Pair(@"D:\x\【报审】仪表记录.docx", @"D:\x\正文.docx");
        Assert.NotNull(f);
        Assert.EndsWith("【报审】仪表记录.docx", f!.CoverPath);
        Assert.EndsWith("正文.docx", f.ContentPath);
    }

    [Fact]
    public void Pairer_ContentKeywordBreaksTieWhenBothNamesLookLikeCovers()
    {
        var pair = CoverFilePairer.Pair(@"D:\x\报验.docx", @"D:\x\报验内容.docx");
        Assert.NotNull(pair);
        Assert.EndsWith(@"报验.docx", pair!.CoverPath);
        Assert.EndsWith(@"报验内容.docx", pair.ContentPath);
    }

    [Fact]
    public void Pairer_FallsBackToListOrderAndCanBeManuallySwapped()
    {
        var first = CoverFilePairer.Pair(@"D:\x\aaa.docx", @"D:\x\bbb.docx");
        Assert.NotNull(first);
        Assert.EndsWith("aaa.docx", first!.CoverPath);
        Assert.Equal("按列表顺序", first.Basis);

        var swapped = CoverFilePairer.Pair(@"D:\x\aaa.docx", @"D:\x\bbb.docx", swapped: true);
        Assert.NotNull(swapped);
        Assert.EndsWith("bbb.docx", swapped!.CoverPath);
        Assert.Equal("已手动互换", swapped.Basis);

        Assert.Null(CoverFilePairer.Pair(@"D:\x\same.docx", @"D:\x\same.docx"));
    }

    [Fact]
    public void Pairer_KeywordsAreCaseInsensitive()
    {
        var pair = CoverFilePairer.Pair(@"D:\x\CONTENT.docx", @"D:\x\COVER.docx");
        Assert.NotNull(pair);
        Assert.EndsWith("COVER.docx", pair!.CoverPath);
    }

    [Fact]
    public void Settings_DefaultCoverSourceIsSameDocument()
    {
        Assert.Equal(0, new AppSettings().CoverSource);
    }

    [Fact]
    public void Settings_CoverSourceRoundTripsThroughJson()
    {
        var json = JsonSerializer.Serialize(new AppSettings { CoverSource = 1 });
        var loaded = JsonSerializer.Deserialize<AppSettings>(json);
        Assert.NotNull(loaded);
        Assert.Equal(1, loaded!.CoverSource);
    }

    [Fact]
    public void Settings_DefaultCoverPairPacing_IsOneSecondAfterQueueDrain()
    {
        var s = new AppSettings();
        Assert.Equal(1000, s.CoverPairStepIntervalMs);
        Assert.True(s.CoverPairWaitDrainEachStep);

        var opt = new PrintOptions("printer", string.Empty, 1, string.Empty, 180, 120);
        Assert.Equal(1000, opt.CoverPairStepIntervalMs);
        Assert.True(opt.CoverPairWaitDrainEachStep);
    }

    [Fact]
    public void Settings_CoverPairPacing_RoundTripsThroughJson()
    {
        var json = JsonSerializer.Serialize(new AppSettings
        {
            CoverPairStepIntervalMs = 1500,
            CoverPairWaitDrainEachStep = false,
        });
        var loaded = JsonSerializer.Deserialize<AppSettings>(json);
        Assert.NotNull(loaded);
        Assert.Equal(1500, loaded!.CoverPairStepIntervalMs);
        Assert.False(loaded.CoverPairWaitDrainEachStep);
    }
}
