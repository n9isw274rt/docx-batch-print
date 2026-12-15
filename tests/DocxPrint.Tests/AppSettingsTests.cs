using System.Text.Json;
using Xunit;

namespace DocxPrint.Tests;

public class AppSettingsTests
{
    [Fact]
    public void DefaultPrintMode_IsDaily()
    {
        Assert.Equal(0, new AppSettings().PrintMode);
    }

    [Fact]
    public void PrintMode_RoundTripsThroughJson()
    {
        var json = JsonSerializer.Serialize(new AppSettings { PrintMode = 2 });
        var back = JsonSerializer.Deserialize<AppSettings>(json)!;
        Assert.Equal(2, back.PrintMode);
    }

    [Fact]
    public void OldSettingsWithoutPrintMode_DefaultToDaily()
    {
        var back = JsonSerializer.Deserialize<AppSettings>("""{"Printer":"HP","Copies":3}""")!;
        Assert.Equal(0, back.PrintMode);
        Assert.Equal("HP", back.Printer);
    }

    [Fact]
    public void EnsureSchemes_MigratesLegacyModeAndParameters()
    {
        var s = new AppSettings
        {
            PrintMode = 2,
            Copies = 3,
            CoverCopies = 4,
            ContentCopies = 1,
            PageCoverPages = 3,
            PageCoverCopies = 4,
            PageContentCopies = 1,
        };

        s.EnsureSchemes();

        Assert.Equal(3, s.Schemes.Count);
        Assert.Equal(PrintRuleCatalog.PageGroupedId, s.SelectedSchemeId);
        Assert.All(s.Schemes, x => Assert.True(x.BuiltIn));

        var daily = s.Schemes.Single(x => x.Id == PrintRuleCatalog.DailyId);
        Assert.Equal(3, daily.Values["copies"]);
        var cover = s.Schemes.Single(x => x.Id == PrintRuleCatalog.CoverId);
        Assert.Equal(4, cover.Values["coverCopies"]);
        Assert.Equal(1, cover.Values["contentCopies"]);
        var page = s.Schemes.Single(x => x.Id == PrintRuleCatalog.PageGroupedId);
        Assert.Equal(3, page.Values["coverPages"]);
        Assert.Equal(4, page.Values["coverCopies"]);
        Assert.Equal(1, page.Values["contentCopies"]);
    }

    [Fact]
    public void EnsureSchemes_KeepsCustomSchemeAndSelection()
    {
        var s = new AppSettings();
        s.Schemes.Add(new PrintSchemeSettings
        {
            Id = "custom-1",
            Name = "四皮一内",
            RuleId = PrintRuleCatalog.CoverId,
            Values = new Dictionary<string, int> { ["coverCopies"] = 4, ["contentCopies"] = 1 },
        });
        s.SelectedSchemeId = "custom-1";

        s.EnsureSchemes();

        Assert.Equal(4, s.Schemes.Count);
        Assert.Equal("custom-1", s.SelectedSchemeId);
        var custom = s.Schemes.Single(x => x.Id == "custom-1");
        Assert.False(custom.BuiltIn);
        Assert.Equal(4, custom.Values["coverCopies"]);
        Assert.Equal(1, custom.Values["contentCopies"]);
        // 自定义方案排在内置方案之后
        Assert.Equal(PrintRuleCatalog.PageGroupedId, s.Schemes[2].Id);
        Assert.Equal("custom-1", s.Schemes[3].Id);
    }

    [Fact]
    public void EnsureSchemes_ClampsValuesAndDropsUnknownRules()
    {
        var s = new AppSettings
        {
            Schemes = new List<PrintSchemeSettings>
            {
                new() { Id = "bad", Name = "坏规则", RuleId = "not-a-rule" },
                new() { Id = "custom-2", Name = "日常很多份", RuleId = PrintRuleCatalog.DailyId, Values = new Dictionary<string, int> { ["copies"] = 5000 } },
            },
            SelectedSchemeId = "missing",
        };

        s.EnsureSchemes();

        Assert.Equal(4, s.Schemes.Count);
        Assert.DoesNotContain(s.Schemes, x => x.Id == "bad");
        Assert.Equal(999, s.Schemes.Single(x => x.Id == "custom-2").Values["copies"]);
        // 选中的方案不存在时按旧 PrintMode（默认日常）回落
        Assert.Equal(PrintRuleCatalog.DailyId, s.SelectedSchemeId);
    }

    [Fact]
    public void SyncLegacy_WritesRuleFieldsAndSelectedId()
    {
        var s = new AppSettings();
        s.EnsureSchemes();
        var custom = new PrintSchemeSettings
        {
            Id = "custom-x",
            Name = "四皮一内",
            RuleId = PrintRuleCatalog.CoverId,
            Values = new Dictionary<string, int> { ["coverCopies"] = 4, ["contentCopies"] = 1 },
        };

        s.SyncLegacy(custom);

        Assert.Equal("custom-x", s.SelectedSchemeId);
        Assert.Equal(1, s.PrintMode);
        Assert.Equal(4, s.CoverCopies);
        Assert.Equal(1, s.ContentCopies);
    }
}
