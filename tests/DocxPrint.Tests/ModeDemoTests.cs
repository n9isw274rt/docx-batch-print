using Xunit;

namespace DocxPrint.Tests;

public class ModeDemoTests
{
    private static ModeDemoResult Build(ModeDemoRequest request) => ModeDemoBuilder.Build(request);

    private static string AllText(ModeDemoResult result)
    {
        var parts = new List<string?> { result.Rule, result.Explanation, result.Summary, result.Warning };
        foreach (var group in result.Groups)
        {
            parts.Add(group.Title);
            foreach (var block in group.Blocks)
            {
                parts.Add(block.Label);
                parts.Add(block.Detail);
            }
        }
        return string.Join("\n", parts.OfType<string>());
    }

    private static (string? Title, string Label, string Detail, ModeDemoTone Tone)[] Flatten(ModeDemoResult result) =>
        result.Groups
            .SelectMany(group => group.Blocks.Select(block => (group.Title, block.Label, block.Detail, block.Tone)))
            .ToArray();

    [Fact]
    public void Daily_Default_ShowsThreeFilesInOrderAndEstimatesTwelvePages()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Daily));

        Assert.Null(result.Warning);
        var group = Assert.Single(result.Groups);
        Assert.Equal("示例文件（按列表顺序）", group.Title);
        Assert.Equal(new[] { "合同.docx", "图纸.pdf", "预算.xlsx" }, group.Blocks.Select(b => b.Label));
        Assert.Equal(new[] { ModeDemoTone.Word, ModeDemoTone.Pdf, ModeDemoTone.Sheet }, group.Blocks.Select(b => b.Tone));
        Assert.Equal("全部 3 页 · 2 份", group.Blocks[0].Detail);
        Assert.Equal("全部 3 页 · 2 份", group.Blocks[1].Detail);
        Assert.Equal("全部工作表 · 2 份（整表）", group.Blocks[2].Detail);
        Assert.Contains("按打印页", result.Rule);
        Assert.Contains("按工作表序号", result.Rule);
        Assert.Contains("整表", result.Rule);
        Assert.Contains("约 12 页", result.Summary);
        Assert.Contains("不含表格物理页", result.Summary);
    }

    [Fact]
    public void Daily_PartialPages_UsesSameRangeForPagesAndSheets()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Daily, PartialPages: true));

        Assert.Null(result.Warning);
        var group = Assert.Single(result.Groups);
        Assert.Equal(3, group.Blocks.Count);
        Assert.Equal("第 2–3 页 · 2 份", group.Blocks[0].Detail);
        Assert.Equal("第 2–3 页 · 2 份", group.Blocks[1].Detail);
        Assert.Equal("工作表 2–3 · 2 份（整表）", group.Blocks[2].Detail);
        Assert.Equal(new[] { ModeDemoTone.Word, ModeDemoTone.Pdf, ModeDemoTone.Sheet }, group.Blocks.Select(b => b.Tone));
        Assert.Contains("同一个“2-3”", result.Explanation);
        Assert.Contains("对 Excel 指第 2–3 个工作表", result.Explanation);
        Assert.Contains("整表打印", result.Explanation);
        Assert.Contains("约 8 页", result.Summary);
        Assert.Contains("不含表格物理页", result.Summary);
    }

    [Theory]
    [InlineData(0, 1, 6)]
    [InlineData(1, 1, 6)]
    [InlineData(3, 3, 18)]
    [InlineData(99, 4, 24)]
    public void Daily_NormalizesCopies_AndKeepsThreeBlocks(int inputCopies, int expectedCopies, int expectedPages)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Daily, Copies: inputCopies));

        var group = Assert.Single(result.Groups);
        Assert.Equal(3, group.Blocks.Count);
        Assert.All(group.Blocks, block => Assert.Contains($"· {expectedCopies} 份", block.Detail));
        Assert.Contains($"约 {expectedPages} 页", result.Summary);
    }

    [Fact]
    public void Cover_Default_ExtraCoverThenRepeats_EstimatesSixteenPages()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, Copies: 4, ContentCopies: 3, DocumentPages: 5));

        Assert.Null(result.Warning);
        Assert.Equal(4, result.Groups.Count);
        Assert.Equal(7, result.Groups.Sum(g => g.Blocks.Count));

        var first = result.Groups[0];
        Assert.Equal("先补封皮", first.Title);
        Assert.Equal(new ModeDemoBlock("封皮", "第 1 页 × 1 份", ModeDemoTone.Cover), Assert.Single(first.Blocks));

        for (var i = 1; i < result.Groups.Count; i++)
        {
            var group = result.Groups[i];
            Assert.Equal($"第 {i} 遍", group.Title);
            Assert.Equal(2, group.Blocks.Count);
            Assert.Equal(new ModeDemoBlock("封皮", "第 1 页 × 1 份", ModeDemoTone.Cover), group.Blocks[0]);
            Assert.Equal(new ModeDemoBlock("内容", "第 2–5 页 × 1 份", ModeDemoTone.Content), group.Blocks[1]);
        }

        Assert.Contains("先多打 1 张封皮，再完整重复 3 遍", result.Explanation);
        Assert.Contains("同一文档时，封皮 = 第 1 页，内容 = 第 2 页到末页", result.Explanation);
        Assert.Contains("默认规则", result.Rule);
        Assert.Contains("顺序模板", result.Rule);
        Assert.Contains("单面打印", result.Rule);
        Assert.Contains("单面打印", result.Explanation);
        Assert.Contains("约 16 页", result.Summary);
        Assert.Contains("7 个送印块", result.Summary);
    }

    [Fact]
    public void Cover_Default_EqualCopies_OmitsExtraGroup()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, Copies: 3, ContentCopies: 3, DocumentPages: 5));

        Assert.Null(result.Warning);
        Assert.Equal(3, result.Groups.Count);
        Assert.DoesNotContain(result.Groups, g => g.Title == "先补封皮");
        Assert.Equal(new[] { "第 1 遍", "第 2 遍", "第 3 遍" }, result.Groups.Select(g => g.Title));
        Assert.Equal(6, result.Groups.Sum(g => g.Blocks.Count));
        Assert.All(result.Groups, group =>
        {
            Assert.Equal(2, group.Blocks.Count);
            Assert.Equal(new ModeDemoBlock("封皮", "第 1 页 × 1 份", ModeDemoTone.Cover), group.Blocks[0]);
            Assert.Equal(new ModeDemoBlock("内容", "第 2–5 页 × 1 份", ModeDemoTone.Content), group.Blocks[1]);
        });
        Assert.Contains("不需要先补封皮", result.Explanation);
        Assert.Contains("完整重复 3 遍", result.Explanation);
        Assert.DoesNotContain("先多打", result.Explanation);
        Assert.Contains("约 15 页", result.Summary);
        Assert.Contains("6 个送印块", result.Summary);
    }

    [Fact]
    public void Cover_Default_TwoFiles_UsesFileLabelsAndSameOrder()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, Copies: 4, ContentCopies: 2, TwoFiles: true, DocumentPages: 5));

        Assert.Null(result.Warning);
        Assert.Equal(3, result.Groups.Count);
        var extraGroup = result.Groups[0];
        Assert.Equal("先补封皮", extraGroup.Title);
        Assert.Equal(new ModeDemoBlock("封皮.docx", "整份 1 页 × 2 份", ModeDemoTone.Cover), Assert.Single(extraGroup.Blocks));

        foreach (var group in result.Groups.Skip(1))
        {
            Assert.Equal(2, group.Blocks.Count);
            Assert.Equal(new ModeDemoBlock("封皮.docx", "整份 1 页 × 1 份", ModeDemoTone.Cover), group.Blocks[0]);
            Assert.Equal(new ModeDemoBlock("内容.docx", "整份 4 页 × 1 份", ModeDemoTone.Content), group.Blocks[1]);
        }
        Assert.Equal(5, result.Groups.Sum(g => g.Blocks.Count));
        Assert.Contains("先多打 2 张封皮，再完整重复 2 遍", result.Explanation);
        Assert.Contains("封皮.docx", result.Explanation);
        Assert.Contains("内容.docx", result.Explanation);
        Assert.Contains("约 12 页", result.Summary);
        Assert.Contains("5 个送印块", result.Summary);
    }

    [Theory]
    [InlineData(2, 3, 2)]
    [InlineData(3, 5, 3)]
    [InlineData(4, 5, 4)]
    [InlineData(99, 10, 4)]
    public void Cover_Default_ContentMoreThanCover_ClampsToCoverAndWarns(int inputCopies, int inputContentCopies, int expectedCopies)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, Copies: inputCopies, ContentCopies: inputContentCopies, DocumentPages: 5));

        var warning = result.Warning;
        Assert.NotNull(warning);
        Assert.Contains($"内容份数（{inputContentCopies}）", warning!);
        Assert.Contains($"封皮份数（{expectedCopies}）", warning!);
        Assert.Contains($"已按内容 {expectedCopies} 份（等于封皮份数）计算", warning!);

        Assert.Equal(expectedCopies, result.Groups.Count);
        Assert.DoesNotContain(result.Groups, g => g.Title == "先补封皮");
        Assert.Equal(expectedCopies * 2, result.Groups.Sum(g => g.Blocks.Count));
        Assert.All(result.Groups, group => Assert.Equal(2, group.Blocks.Count));
        Assert.Contains($"完整重复 {expectedCopies} 遍", result.Explanation);
        Assert.DoesNotContain($"{inputContentCopies} 遍", result.Explanation);
        Assert.Contains($"约 {expectedCopies * 5} 页", result.Summary);
        Assert.Contains($"{expectedCopies * 2} 个送印块", result.Summary);
    }

    [Fact]
    public void Cover_Default_NonPositiveContentCopies_IsRaisedToOne()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, Copies: 4, ContentCopies: 0, DocumentPages: 5));

        Assert.Null(result.Warning);
        Assert.Equal(2, result.Groups.Count);
        Assert.Equal("先补封皮", result.Groups[0].Title);
        Assert.Equal(new ModeDemoBlock("封皮", "第 1 页 × 3 份", ModeDemoTone.Cover), Assert.Single(result.Groups[0].Blocks));
        Assert.Equal("第 1 遍", result.Groups[1].Title);
        Assert.Equal(2, result.Groups[1].Blocks.Count);
        Assert.Contains("先多打 3 张封皮，再完整重复 1 遍", result.Explanation);
        Assert.Contains("约 8 页", result.Summary);
        Assert.Contains("3 个送印块", result.Summary);
    }

    [Fact]
    public void Cover_CustomSequence_SingleDocument_UsesTemplateSteps()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, UseCustomSequence: true, DocumentPages: 5));

        Assert.Null(result.Warning);
        var group = Assert.Single(result.Groups);
        Assert.Equal("按示例模板「6皮3内（3-2-1）」", group.Title);
        Assert.Equal(new[]
        {
            new ModeDemoBlock("封皮", "第 1 页，×3 份", ModeDemoTone.Cover),
            new ModeDemoBlock("内容", "第 2–5 页，×1 份", ModeDemoTone.Content),
            new ModeDemoBlock("封皮", "第 1 页，×2 份", ModeDemoTone.Cover),
            new ModeDemoBlock("内容", "第 2–5 页，×1 份", ModeDemoTone.Content),
            new ModeDemoBlock("封皮", "第 1 页，×1 份", ModeDemoTone.Cover),
            new ModeDemoBlock("内容", "第 2–5 页，×1 份", ModeDemoTone.Content),
        }, group.Blocks);
        Assert.Contains("皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1", result.Rule);
        Assert.Contains("默认规则", result.Explanation);
        Assert.Contains("6 步", result.Summary);
        Assert.Contains("约 18 页", result.Summary);
        Assert.Contains("6×1 + 3×4 = 18 页", result.Summary);
        Assert.Contains("单面打印", result.Rule);
        Assert.Contains("单面打印", result.Explanation);
    }

    [Fact]
    public void Cover_CustomSequence_TwoFiles_UsesFileLabels()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Cover, UseCustomSequence: true, TwoFiles: true, DocumentPages: 5));

        Assert.Null(result.Warning);
        var group = Assert.Single(result.Groups);
        Assert.Equal(6, group.Blocks.Count);
        Assert.Equal(new[]
        {
            new ModeDemoBlock("封皮.docx", "整份 ×3 份", ModeDemoTone.Cover),
            new ModeDemoBlock("内容.docx", "整份 ×1 份", ModeDemoTone.Content),
            new ModeDemoBlock("封皮.docx", "整份 ×2 份", ModeDemoTone.Cover),
            new ModeDemoBlock("内容.docx", "整份 ×1 份", ModeDemoTone.Content),
            new ModeDemoBlock("封皮.docx", "整份 ×1 份", ModeDemoTone.Cover),
            new ModeDemoBlock("内容.docx", "整份 ×1 份", ModeDemoTone.Content),
        }, group.Blocks);
        Assert.Contains("封皮.docx", result.Explanation);
        Assert.Contains("内容.docx", result.Explanation);
        Assert.Contains("约 18 页", result.Summary);
        Assert.Contains("6 步", result.Summary);
    }

    [Theory]
    [InlineData(2, "第 2 页，×1 份", 9)]
    [InlineData(3, "第 2–3 页，×1 份", 12)]
    [InlineData(8, "第 2–8 页，×1 份", 27)]
    public void Cover_CustomSequence_IgnoresCopiesInput_AndScalesWithDocumentPages(int documentPages, string expectedContentDetail, int expectedPages)
    {
        var baseline = Build(new ModeDemoRequest(ModeDemoKind.Cover, UseCustomSequence: true, DocumentPages: documentPages));
        var differentCounts = Build(new ModeDemoRequest(ModeDemoKind.Cover, Copies: 4, ContentCopies: 4, UseCustomSequence: true, DocumentPages: documentPages));

        Assert.Equal(Flatten(baseline), Flatten(differentCounts));
        Assert.Equal(baseline.Summary, differentCounts.Summary);
        var group = Assert.Single(differentCounts.Groups);
        Assert.Equal(6, group.Blocks.Count);
        Assert.Equal(3, group.Blocks.Count(b => b.Tone == ModeDemoTone.Cover));
        Assert.Equal(3, group.Blocks.Count(b => b.Tone == ModeDemoTone.Content));
        Assert.Equal(expectedContentDetail, group.Blocks[1].Detail);
        Assert.Contains("6 步", differentCounts.Summary);
        Assert.Contains($"约 {expectedPages} 页", differentCounts.Summary);
        Assert.Contains($"6×1 + 3×{documentPages - 1} = {expectedPages} 页", differentCounts.Summary);
    }

    [Fact]
    public void PageGrouped_Default_ShowsCoverPagesThenWholeContent()
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.PageGrouped, Copies: 4, DocumentPages: 5, ContentCopies: 1, CoverPageCount: 3));

        Assert.Null(result.Warning);
        Assert.Equal(2, result.Groups.Count);
        var covers = result.Groups[0];
        Assert.Equal("前 3 页封皮：每页各自 4 份", covers.Title);
        Assert.Equal(3, covers.Blocks.Count);
        Assert.Equal(new[] { "第 1 页", "第 2 页", "第 3 页" }, covers.Blocks.Select(b => b.Label));
        Assert.All(covers.Blocks, block =>
        {
            Assert.Equal("封皮 × 4 份", block.Detail);
            Assert.Equal(ModeDemoTone.Cover, block.Tone);
        });

        var content = result.Groups[1];
        Assert.Equal("内容：整份 × 1 份", content.Title);
        var block = Assert.Single(content.Blocks);
        Assert.Equal("内容", block.Label);
        Assert.Equal("第 4–5 页 × 1 份", block.Detail);
        Assert.Equal(ModeDemoTone.Content, block.Tone);

        Assert.Equal(4, result.Groups.Sum(g => g.Blocks.Count));
        Assert.Contains("按页分组", result.Rule);
        Assert.Contains("整份", result.Rule);
        Assert.Contains("单面打印", result.Rule);
        Assert.Contains("按页分组", result.Explanation);
        Assert.Contains("整份（第 4–5 页）重复 1 遍", result.Explanation);
        Assert.Contains("按页各自凑份数", result.Explanation);
        Assert.Contains("按整份逐份重复", result.Explanation);
        Assert.Contains("单面打印", result.Explanation);
        Assert.Contains("4 个送印块", result.Summary);
        Assert.Contains("约 14 页", result.Summary);
        Assert.Contains("3×4 + 内容 2×1 = 14 页", result.Summary);
    }

    [Theory]
    [InlineData(5, 1, 4, 1)]
    [InlineData(5, 4, 4, 1)]
    [InlineData(8, 7, 2, 3)]
    [InlineData(3, 2, 3, 2)]
    [InlineData(5, 2, 4, 2)]
    public void PageGrouped_VaryingCoverPagesAndContentCopies_FollowFormula(int documentPages, int coverPages, int coverCopies, int contentCopies)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.PageGrouped, Copies: coverCopies, DocumentPages: documentPages, ContentCopies: contentCopies, CoverPageCount: coverPages));

        Assert.Null(result.Warning);
        Assert.Equal(2, result.Groups.Count);
        var coverGroup = result.Groups[0];
        Assert.Equal($"前 {coverPages} 页封皮：每页各自 {coverCopies} 份", coverGroup.Title);
        Assert.Equal(coverPages, coverGroup.Blocks.Count);
        for (var i = 0; i < coverPages; i++)
        {
            var block = coverGroup.Blocks[i];
            Assert.Equal($"第 {i + 1} 页", block.Label);
            Assert.Equal($"封皮 × {coverCopies} 份", block.Detail);
            Assert.Equal(ModeDemoTone.Cover, block.Tone);
        }

        var contentGroup = result.Groups[1];
        Assert.Equal($"内容：整份 × {contentCopies} 份", contentGroup.Title);
        var content = Assert.Single(contentGroup.Blocks);
        Assert.Equal("内容", content.Label);
        Assert.Equal(ModeDemoTone.Content, content.Tone);
        var expectedRange = coverPages + 1 == documentPages ? $"第 {documentPages} 页" : $"第 {coverPages + 1}–{documentPages} 页";
        Assert.Equal($"{expectedRange} × {contentCopies} 份", content.Detail);

        var total = coverPages * coverCopies + (documentPages - coverPages) * contentCopies;
        Assert.Contains($"{coverPages + 1} 个送印块", result.Summary);
        Assert.Contains($"约 {total} 页", result.Summary);
        Assert.Contains($"{coverPages}×{coverCopies}", result.Summary);
        Assert.Contains($"{documentPages - coverPages}×{contentCopies}", result.Summary);
    }

    [Theory]
    [InlineData(5, 0, 1)]
    [InlineData(5, -3, 1)]
    [InlineData(5, 99, 4)]
    [InlineData(3, 3, 2)]
    public void PageGrouped_OutOfRangeCoverPages_ClampsWithWarning(int documentPages, int requestedCoverPages, int expectedCoverPages)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.PageGrouped, Copies: 4, DocumentPages: documentPages, ContentCopies: 1, CoverPageCount: requestedCoverPages));

        var warning = result.Warning;
        Assert.NotNull(warning);
        Assert.Contains($"封皮页数（{requestedCoverPages}）", warning!);
        Assert.Contains($"需在 1–{documentPages - 1} 页之间", warning!);
        Assert.Contains($"已按 {expectedCoverPages} 页封皮计算", warning!);
        Assert.Equal($"前 {expectedCoverPages} 页封皮：每页各自 4 份", result.Groups[0].Title);
        Assert.Equal(expectedCoverPages, result.Groups[0].Blocks.Count);
        var contentRange = expectedCoverPages + 1 == documentPages
            ? $"第 {documentPages} 页"
            : $"第 {expectedCoverPages + 1}–{documentPages} 页";
        Assert.Equal($"{contentRange} × 1 份", Assert.Single(result.Groups[1].Blocks).Detail);
        var total = expectedCoverPages * 4 + (documentPages - expectedCoverPages) * 1;
        Assert.Contains($"约 {total} 页", result.Summary);
    }

    [Theory]
    [InlineData(0, 0, 1, 1)]
    [InlineData(99, 0, 4, 1)]
    [InlineData(0, 99, 1, 99)]
    public void PageGrouped_NormalizesCopiesAndContentCopies(int inputCopies, int inputContentCopies, int expectedCoverCopies, int expectedContentCopies)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.PageGrouped, Copies: inputCopies, DocumentPages: 4, ContentCopies: inputContentCopies, CoverPageCount: 2));

        Assert.Null(result.Warning);
        Assert.Equal($"前 2 页封皮：每页各自 {expectedCoverCopies} 份", result.Groups[0].Title);
        Assert.All(result.Groups[0].Blocks, block => Assert.Equal($"封皮 × {expectedCoverCopies} 份", block.Detail));
        Assert.Equal($"内容：整份 × {expectedContentCopies} 份", result.Groups[1].Title);
        Assert.Equal($"第 3–4 页 × {expectedContentCopies} 份", Assert.Single(result.Groups[1].Blocks).Detail);
        var total = 2 * expectedCoverCopies + 2 * expectedContentCopies;
        Assert.Contains($"约 {total} 页", result.Summary);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void Set_EachSetHasThreeItemsInOrder_AndCountsJobs(int copies)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Set, Copies: copies));

        Assert.Null(result.Warning);
        Assert.Equal(copies, result.Groups.Count);
        Assert.Equal(copies * 3, result.Groups.Sum(g => g.Blocks.Count));
        for (var i = 0; i < copies; i++)
        {
            var group = result.Groups[i];
            Assert.Equal($"第 {i + 1} 套", group.Title);
            Assert.Equal(3, group.Blocks.Count);
            Assert.Equal(new[] { "Word 文档", "PDF 文档", "Excel 表格" }, group.Blocks.Select(b => b.Label));
            Assert.Equal(new[] { ModeDemoTone.Word, ModeDemoTone.Pdf, ModeDemoTone.Sheet }, group.Blocks.Select(b => b.Tone));
            Assert.Equal("全部 3 页 · 1 份", group.Blocks[0].Detail);
            Assert.Equal("全部 2 页 · 1 份", group.Blocks[1].Detail);
            Assert.Equal("工作表 1 · 1 份（整表）", group.Blocks[2].Detail);
        }
        Assert.Contains($"每套 3 项 × {copies} 套 = {copies * 3} 个打印作业", result.Summary);
        Assert.Contains("逐项送印、人工装订，不会合并成一个作业", result.Summary);
        Assert.Contains($"约 {copies * 5} 页", result.Summary);
        Assert.Contains("不含 Excel 物理页", result.Summary);
        Assert.Contains("Word", result.Explanation);
        Assert.Contains("PDF", result.Explanation);
        Assert.Contains("Excel", result.Explanation);
        Assert.Contains("成套清单…", result.Explanation);
        Assert.Contains("华锦签证", result.Explanation);
        Assert.Contains("工作表 1", result.Explanation);
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(-5, 1)]
    [InlineData(4, 3)]
    [InlineData(99, 3)]
    public void Set_NormalizesCopiesToAtMostThreeSets(int inputCopies, int expectedSets)
    {
        var result = Build(new ModeDemoRequest(ModeDemoKind.Set, Copies: inputCopies));

        Assert.Equal(expectedSets, result.Groups.Count);
        Assert.Equal(expectedSets * 3, result.Groups.Sum(g => g.Blocks.Count));
        Assert.Contains($"每套 3 项 × {expectedSets} 套 = {expectedSets * 3} 个打印作业", result.Summary);
    }

    [Fact]
    public void AllModes_ProducePlainTextWithoutInternalTerms()
    {
        var requests = new[]
        {
            new ModeDemoRequest(ModeDemoKind.Daily),
            new ModeDemoRequest(ModeDemoKind.Daily, PartialPages: true),
            new ModeDemoRequest(ModeDemoKind.Cover, Copies: 4, ContentCopies: 3),
            new ModeDemoRequest(ModeDemoKind.Cover, Copies: 2, ContentCopies: 5),
            new ModeDemoRequest(ModeDemoKind.Cover, Copies: 4, ContentCopies: 2, TwoFiles: true),
            new ModeDemoRequest(ModeDemoKind.Cover, UseCustomSequence: true),
            new ModeDemoRequest(ModeDemoKind.Cover, UseCustomSequence: true, TwoFiles: true),
            new ModeDemoRequest(ModeDemoKind.PageGrouped, Copies: 4, ContentCopies: 1),
            new ModeDemoRequest(ModeDemoKind.PageGrouped, Copies: 4, CoverPageCount: 99),
            new ModeDemoRequest(ModeDemoKind.Set, Copies: 2),
        };
        var forbidden = new[] { "PrintPreviewBuilder", "PrintPlanBuilder", "CoverSequenceParser", "SetPrintPlanBuilder", "Collate", "COM", "NeXX", "D:\\", "C:\\" };

        foreach (var request in requests)
        {
            var result = Build(request);
            var text = AllText(result);

            Assert.False(string.IsNullOrWhiteSpace(result.Rule));
            Assert.False(string.IsNullOrWhiteSpace(result.Explanation));
            Assert.False(string.IsNullOrWhiteSpace(result.Summary));
            Assert.NotEmpty(result.Groups);
            Assert.All(result.Groups, group =>
            {
                Assert.NotEmpty(group.Blocks);
                Assert.All(group.Blocks, block =>
                {
                    Assert.False(string.IsNullOrWhiteSpace(block.Label));
                    Assert.False(string.IsNullOrWhiteSpace(block.Detail));
                    Assert.NotEqual(ModeDemoTone.Neutral, block.Tone);
                });
            });
            foreach (var term in forbidden)
                Assert.DoesNotContain(term, text);
        }
    }
}
