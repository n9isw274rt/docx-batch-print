using System.Text.Json;
using Xunit;

namespace DocxPrint.Tests;

public class CoverSequenceTests
{
    private static readonly CoverPairStep Cover3 = new(CoverFileRole.Cover, 3);
    private static readonly CoverPairStep Cover2 = new(CoverFileRole.Cover, 2);
    private static readonly CoverPairStep Cover1 = new(CoverFileRole.Cover, 1);
    private static readonly CoverPairStep Content1 = new(CoverFileRole.Content, 1);

    [Fact]
    public void NewRule_SixCoversThreeContents_ThreeTwoOne()
    {
        var plan = CoverSequenceParser.Parse("皮皮皮内皮皮内皮内", out var error);

        Assert.NotNull(plan);
        Assert.Null(error);
        Assert.Equal(6, plan!.CoverCopies);
        Assert.Equal(3, plan.ContentCopies);
        Assert.Equal(0, plan.ExtraCoverCopies);
        Assert.Equal(new[] { Cover3, Content1, Cover2, Content1, Cover1, Content1 }, plan.Steps);
        Assert.Equal("皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1", CoverSequenceParser.DescribeSteps(plan.Steps));
    }

    [Theory]
    [InlineData("皮3 内 皮2 内 皮 内")]
    [InlineData("皮×3、内、皮×2、内、皮、内")]
    [InlineData("皮*3, 内1，皮*2；内1；皮 内")]
    [InlineData("皮３ 内 皮２ 内 皮 内")]
    public void ShorthandAndPunctuation_AreEquivalent(string pattern)
    {
        var plan = CoverSequenceParser.Parse(pattern, out var error);

        Assert.NotNull(plan);
        Assert.Null(error);
        Assert.Equal(6, plan!.CoverCopies);
        Assert.Equal(3, plan.ContentCopies);
        Assert.Equal(new[] { Cover3, Content1, Cover2, Content1, Cover1, Content1 }, plan.Steps);
    }

    [Fact]
    public void GroupRepetition_AndAliases_Work()
    {
        var plan = CoverSequenceParser.Parse("(C2 N)×3", out var error);

        Assert.NotNull(plan);
        Assert.Null(error);
        Assert.Equal(6, plan!.CoverCopies);
        Assert.Equal(3, plan.ContentCopies);
        Assert.Equal(new[] { new CoverPairStep(CoverFileRole.Cover, 2), Content1,
            new CoverPairStep(CoverFileRole.Cover, 2), Content1,
            new CoverPairStep(CoverFileRole.Cover, 2), Content1 }, plan.Steps);

        var fullWidth = CoverSequenceParser.Parse("（皮2内）3", out var error2);
        Assert.NotNull(fullWidth);
        Assert.Null(error2);
        Assert.Equal(plan.Steps, fullWidth!.Steps);

        var adjacent = CoverSequenceParser.Parse("CCNN", out var error3);
        Assert.NotNull(adjacent);
        Assert.Null(error3);
        Assert.Equal(2, adjacent!.CoverCopies);
        Assert.Equal(2, adjacent.ContentCopies);
        Assert.Equal(new[] { new CoverPairStep(CoverFileRole.Cover, 2), new CoverPairStep(CoverFileRole.Content, 2) }, adjacent.Steps);
    }

    [Fact]
    public void DefaultRulePattern_CompilesToSameStepsAsHardCodedDefault()
    {
        var oldPlan = CoverPairPlanBuilder.Build(6, 3, out _)!;
        var templatePlan = CoverSequenceParser.Parse("皮皮皮皮内皮内皮内", out var error)!;

        Assert.Null(error);
        Assert.Equal(oldPlan.Steps, templatePlan.Steps);
        Assert.Equal(oldPlan.CoverCopies, templatePlan.CoverCopies);
        Assert.Equal(oldPlan.ContentCopies, templatePlan.ContentCopies);
        Assert.Equal(3, oldPlan.ExtraCoverCopies);
    }

    [Fact]
    public void MaximumCopies_IsAllowed_AndOverflowRejected()
    {
        var max = CoverSequenceParser.Parse("皮999内999", out var error);
        Assert.NotNull(max);
        Assert.Null(error);
        Assert.Equal(999, max!.CoverCopies);
        Assert.Equal(999, max.ContentCopies);

        var tooMuch = CoverSequenceParser.Parse("(皮999内)×3", out var error2);
        Assert.Null(tooMuch);
        Assert.False(string.IsNullOrWhiteSpace(error2));
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData(",，、")]
    [InlineData("皮")]
    [InlineData("内")]
    [InlineData("皮A内")]
    [InlineData("皮×内")]
    [InlineData("皮*")]
    [InlineData("皮0内")]
    [InlineData("皮1000内")]
    [InlineData("(皮内")]
    [InlineData("皮内)")]
    [InlineData("()内")]
    [InlineData("皮内()×2")]
    public void InvalidPatterns_AreRejectedWithMessage(string pattern)
    {
        var plan = CoverSequenceParser.Parse(pattern, out var error);

        Assert.Null(plan);
        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public void Settings_SeedNewRulePreset_ButKeepDefaultRuleSelected()
    {
        var settings = new AppSettings();

        Assert.Equal(string.Empty, settings.CoverSequenceTemplateId);
        var preset = Assert.Single(settings.CoverSequenceTemplates);
        Assert.Equal("builtin-6c3n-321", preset.Id);
        Assert.Equal("6皮3内（3-2-1）", preset.Name);
        Assert.Equal("皮皮皮内皮皮内皮内", preset.Pattern);
        var plan = CoverSequenceParser.Parse(preset.Pattern, out var error);
        Assert.NotNull(plan);
        Assert.Null(error);
        Assert.Equal(6, plan!.CoverCopies);
        Assert.Equal(3, plan.ContentCopies);
    }

    [Fact]
    public void Settings_SequenceTemplates_RoundTripThroughJson()
    {
        var original = new AppSettings
        {
            CoverSequenceTemplateId = "custom-1",
            CoverSequenceTemplates = new List<CoverSequenceTemplate>
            {
                new() { Id = "custom-1", Name = "自定义顺序", Pattern = "皮3 内 皮2 内 皮 内" },
            },
        };

        var json = JsonSerializer.Serialize(original);
        var loaded = JsonSerializer.Deserialize<AppSettings>(json)!;

        Assert.Equal("custom-1", loaded.CoverSequenceTemplateId);
        var template = Assert.Single(loaded.CoverSequenceTemplates);
        Assert.Equal("自定义顺序", template.Name);
        Assert.Equal("皮3 内 皮2 内 皮 内", template.Pattern);
    }

    [Fact]
    public void RemoveSentPrefix_AfterCompleteSteps_ComputesExactRemainder()
    {
        var plan = CoverSequenceParser.Parse("皮皮皮内皮皮内皮内", out _)!;

        var remainder = CoverSequenceParser.RemoveSentPrefix(plan, 3, 1, out var error);

        Assert.Null(error);
        Assert.NotNull(remainder);
        Assert.Equal(3, remainder!.CoverCopies);
        Assert.Equal(2, remainder.ContentCopies);
        Assert.Equal("皮×2 → 内×1 → 皮×1 → 内×1", CoverSequenceParser.DescribeSteps(remainder.Steps));
        Assert.Equal(0, remainder.ExtraCoverCopies);
    }

    [Fact]
    public void RemoveSentPrefix_AfterAllSteps_LeavesEmptyRemainder()
    {
        var plan = CoverSequenceParser.Parse("皮皮皮内皮皮内皮内", out _)!;

        var remainder = CoverSequenceParser.RemoveSentPrefix(plan, 6, 3, out var error);

        Assert.Null(error);
        Assert.NotNull(remainder);
        Assert.Equal(0, remainder!.CoverCopies);
        Assert.Equal(0, remainder.ContentCopies);
        Assert.Empty(remainder.Steps);
    }

    [Theory]
    [InlineData(2, 0)]   // 皮×3 步骤中间
    [InlineData(0, 1)]   // 不是从计划开头开始
    [InlineData(7, 3)]   // 超出计划
    [InlineData(-1, 0)]
    public void RemoveSentPrefix_ImpossibleCounts_AreRejected(int coverSent, int contentSent)
    {
        var plan = CoverSequenceParser.Parse("皮皮皮内皮皮内皮内", out _)!;
        var remainder = CoverSequenceParser.RemoveSentPrefix(plan, coverSent, contentSent, out var error);
        Assert.Null(remainder);
        Assert.False(string.IsNullOrWhiteSpace(error));
    }
}
