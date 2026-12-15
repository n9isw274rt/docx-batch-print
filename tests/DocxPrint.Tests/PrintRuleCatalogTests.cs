using Xunit;

namespace DocxPrint.Tests;

public class PrintRuleCatalogTests
{
    [Fact]
    public void Daily_Defaults_ProducesWholePrintWithCopies()
    {
        var def = PrintRuleCatalog.Find(PrintRuleCatalog.DailyId)!;
        var applied = def.ApplyValues(null);

        Assert.Null(applied.Error);
        Assert.Null(applied.Rule);
        Assert.Equal(1, applied.Copies);
        Assert.Equal("份数 1 份", applied.Summary);
        Assert.Equal("整份文档按当前份数打印。", def.FormatHint(null));
        Assert.Null(def.PlanNote?.Invoke(def.Normalize(null), 5));
    }

    [Fact]
    public void Cover_Valid_ProducesCoverRuleAndSummary()
    {
        var def = PrintRuleCatalog.Find(PrintRuleCatalog.CoverId)!;
        var values = new Dictionary<string, int> { ["coverCopies"] = 4, ["contentCopies"] = 3 };
        var applied = def.ApplyValues(values);

        Assert.Null(applied.Error);
        Assert.NotNull(applied.Rule);
        Assert.Equal(PrintMode.CoverContent, applied.Rule!.Mode);
        Assert.Equal(1, applied.Rule.CoverPages);
        Assert.Equal(4, applied.Rule.CoverCopies);
        Assert.Equal(3, applied.Rule.ContentCopies);
        Assert.Equal("封皮 4 份 + 内容 3 份", applied.Summary);
        Assert.Equal(1, applied.Copies);
        Assert.Equal("封皮 4 + 内容 3×4 = 16 页", def.PlanNote!(def.Normalize(values), 5));
    }

    [Fact]
    public void Cover_CoverCopiesLessThanContent_ReturnsError()
    {
        var def = PrintRuleCatalog.Find(PrintRuleCatalog.CoverId)!;
        var applied = def.ApplyValues(new Dictionary<string, int> { ["coverCopies"] = 2, ["contentCopies"] = 3 });

        Assert.NotNull(applied.Error);
        Assert.Contains("不能小于", applied.Error);
        Assert.Null(applied.Rule);
        Assert.Equal("封皮 2 份 + 内容 3 份", applied.Summary);
    }

    [Fact]
    public void PageGrouped_ProducesRuleSummaryHintAndPlanNote()
    {
        var def = PrintRuleCatalog.Find(PrintRuleCatalog.PageGroupedId)!;
        var values = new Dictionary<string, int> { ["coverPages"] = 3, ["coverCopies"] = 4, ["contentCopies"] = 1 };
        var applied = def.ApplyValues(values);

        Assert.Null(applied.Error);
        Assert.NotNull(applied.Rule);
        Assert.Equal(PrintMode.PageGroupedCover, applied.Rule!.Mode);
        Assert.Equal(3, applied.Rule.CoverPages);
        Assert.Equal(4, applied.Rule.CoverCopies);
        Assert.Equal(1, applied.Rule.ContentCopies);
        Assert.Equal("封皮 3 页 × 4 份 + 内容 1 份", applied.Summary);
        Assert.Equal("前 3 页为封皮，每页按页分组；其余为内容；请使用单面打印。", def.FormatHint(values));
        Assert.Equal("封皮 4×3 + 内容 1×2 = 14 页", def.PlanNote!(def.Normalize(values), 5));
        Assert.Null(def.PlanNote!(def.Normalize(values), 3));
    }

    [Fact]
    public void Normalize_ClampsOutOfRangeAndFillsDefaults()
    {
        var def = PrintRuleCatalog.Find(PrintRuleCatalog.PageGroupedId)!;

        var values = def.Normalize(new Dictionary<string, int> { ["coverPages"] = 0, ["coverCopies"] = 5000 });

        Assert.Equal(1, values["coverPages"]);
        Assert.Equal(999, values["coverCopies"]);
        Assert.Equal(1, values["contentCopies"]);   // 缺省字段用规则默认值
    }

    [Fact]
    public void LegacyMode_MapsToRuleIdsAndBack()
    {
        Assert.Equal(PrintRuleCatalog.DailyId, PrintRuleCatalog.RuleIdForLegacyMode(0));
        Assert.Equal(PrintRuleCatalog.CoverId, PrintRuleCatalog.RuleIdForLegacyMode(1));
        Assert.Equal(PrintRuleCatalog.PageGroupedId, PrintRuleCatalog.RuleIdForLegacyMode(2));
        Assert.Equal(0, PrintRuleCatalog.LegacyModeForRule(PrintRuleCatalog.DailyId));
        Assert.Equal(1, PrintRuleCatalog.LegacyModeForRule(PrintRuleCatalog.CoverId));
        Assert.Equal(2, PrintRuleCatalog.LegacyModeForRule(PrintRuleCatalog.PageGroupedId));
    }
}
