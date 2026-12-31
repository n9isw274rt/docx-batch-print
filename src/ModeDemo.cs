namespace DocxPrint;

public enum ModeDemoKind { Daily, Cover, PageGrouped, Set }
public enum ModeDemoTone { Neutral, Word, Pdf, Sheet, Cover, Content }

public sealed record ModeDemoRequest(
    ModeDemoKind Kind,
    int Copies = 2,
    bool PartialPages = false,
    bool UseCustomSequence = false,
    bool TwoFiles = false,
    int DocumentPages = 5,
    int ContentCopies = 3,
    int CoverPageCount = 3);

public sealed record ModeDemoBlock(string Label, string Detail, ModeDemoTone Tone = ModeDemoTone.Neutral);
public sealed record ModeDemoGroup(string? Title, IReadOnlyList<ModeDemoBlock> Blocks);
public sealed record ModeDemoResult(
    string Rule,
    string Explanation,
    string Summary,
    IReadOnlyList<ModeDemoGroup> Groups,
    string? Warning = null);

/// <summary>
/// 「说明 → 模式演示」的纯计算：不读文件、不访问设置/网络/注册表，也不启动打印或 WPS/PDF。
/// 演示中的范围、顺序和数量都来自现有纯规则解析器（PrintPlanBuilder、CoverPairPlanBuilder、
/// CoverSequenceParser、SetPrintPlanBuilder），与真实送印规则保持一致。
/// </summary>
public static class ModeDemoBuilder
{
    private const int WordPages = 3;
    private const int PdfPages = 3;
    private const int SheetCount = 3;
    private const int SetWordPages = 3;
    private const int SetPdfPages = 2;
    private const string DemoPageRange = "2-3";
    private const string SequencePattern = "皮皮皮内皮皮内皮内";
    private const string SequenceName = "6皮3内（3-2-1）";
    private const string DailyGroupTitle = "示例文件（按列表顺序）";

    public static ModeDemoResult Build(ModeDemoRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        return request.Kind switch
        {
            ModeDemoKind.Daily => BuildDaily(request),
            ModeDemoKind.Cover => BuildCover(request),
            ModeDemoKind.PageGrouped => BuildPageGrouped(request),
            ModeDemoKind.Set => BuildSet(request),
            _ => throw new ArgumentOutOfRangeException(nameof(request), request.Kind, "未知的模式演示类型。"),
        };
    }

    private static ModeDemoResult BuildDaily(ModeDemoRequest request)
    {
        var copies = NormalizeCopies(request.Copies);
        var rangeText = request.PartialPages ? DemoPageRange : string.Empty;

        // 与真实规则的解析入口一致：Word/PDF 按页解析，Excel 按工作表序号解析。
        var wordRanges = PrintPlanBuilder.ParsePageRanges(rangeText, WordPages, out var wordError);
        var pdfRanges = PrintPlanBuilder.ParsePageRanges(rangeText, PdfPages, out var pdfError);
        var sheetRanges = PrintPlanBuilder.ParsePageRanges(rangeText, SheetCount, out var sheetError, "工作表");
        if (wordRanges is null || pdfRanges is null || sheetRanges is null)
            throw new InvalidOperationException(wordError ?? pdfError ?? sheetError ?? "日常打印示例范围无效。");

        var blocks = new[]
        {
            new ModeDemoBlock("合同.docx", $"{DescribePageRange(wordRanges, WordPages)} · {copies} 份", ModeDemoTone.Word),
            new ModeDemoBlock("图纸.pdf", $"{DescribePageRange(pdfRanges, PdfPages)} · {copies} 份", ModeDemoTone.Pdf),
            new ModeDemoBlock("预算.xlsx", $"{DescribeSheetRange(sheetRanges)} · {copies} 份（整表）", ModeDemoTone.Sheet),
        };
        var groups = new[] { new ModeDemoGroup(DailyGroupTitle, blocks) };

        var pages = (CountSelectedPages(wordRanges, WordPages) + CountSelectedPages(pdfRanges, PdfPages)) * copies;
        const string rule = "日常打印：列表里的每个文件都按顺序处理，每个文件打印相同份数。Word、PDF 按打印页选择范围，不填范围就是全部页；Excel 不按打印页，而是按工作表序号选择范围，并把选中的工作表整表打印。";
        var explanation = request.PartialPages
            ? $"示例固定为 3 个文件，按列表顺序依次送印：合同.docx（3 页）→ 图纸.pdf（3 页）→ 预算.xlsx（3 个工作表）。范围填“2-3”时，同一个“2-3”对 Word、PDF 指第 2–3 页，对 Excel 指第 2–3 个工作表；每份文件打印 {copies} 份，Excel 选中的工作表按整表打印。"
            : $"示例固定为 3 个文件，按列表顺序依次送印：合同.docx（3 页）→ 图纸.pdf（3 页）→ 预算.xlsx（3 个工作表）。不填范围时，Word、PDF 打印全部页，Excel 打印全部 3 个工作表（整表）；每份文件打印 {copies} 份。";
        var summary = $"Word、PDF 合计约 {pages} 页（不含表格物理页）。";
        return new ModeDemoResult(rule, explanation, summary, groups);
    }

    private static ModeDemoResult BuildCover(ModeDemoRequest request)
    {
        var documentPages = Math.Max(2, request.DocumentPages);
        var contentPages = documentPages - 1;
        var twoFiles = request.TwoFiles;
        var coverLabel = twoFiles ? "封皮.docx" : "封皮";
        var contentLabel = twoFiles ? "内容.docx" : "内容";
        var coverScope = twoFiles ? "整份 1 页" : "第 1 页";
        var contentScope = twoFiles ? $"整份 {contentPages} 页" : FormatPageSpan(2, documentPages);
        var groups = new List<ModeDemoGroup>();
        string rule;
        string explanation;
        string summary;

        if (request.UseCustomSequence)
        {
            // 模板演示忽略 Copies/ContentCopies，必须按真实解析器展开的步骤生成。
            var plan = CoverSequenceParser.Parse(SequencePattern, out var sequenceError);
            if (plan is null)
                throw new InvalidOperationException("示例顺序模板无效：" + sequenceError);

            var blocks = new List<ModeDemoBlock>(plan.Steps.Count);
            foreach (var step in plan.Steps)
            {
                var isCover = step.Role == CoverFileRole.Cover;
                blocks.Add(new ModeDemoBlock(
                    isCover ? coverLabel : contentLabel,
                    twoFiles ? $"整份 ×{step.Copies} 份" : $"{(isCover ? coverScope : contentScope)}，×{step.Copies} 份",
                    isCover ? ModeDemoTone.Cover : ModeDemoTone.Content));
            }
            groups.Add(new ModeDemoGroup($"按示例模板「{SequenceName}」", blocks));

            var totalPages = plan.PhysicalPages(1, contentPages);
            rule = "封面/内容分打（顺序模板）：使用固定示例模板「6皮3内（3-2-1）」= 皮皮皮内皮皮内皮内，完全按模板展开的步骤送印：皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1。模板里一个“皮”是 1 份封皮，一个“内”是 1 份完整内容；它不要求封皮多于内容，也不先补封皮，封皮份数和内容份数输入都不参与计算。同一文档：皮 = 第 1 页，内 = 第 2 页到末页；两个文件：皮 = 封皮.docx 整份，内 = 内容.docx 整份。只支持单面打印。";
            explanation = $"本页按示例顺序模板“6皮3内（3-2-1）”计算，不使用封皮份数、内容份数输入；这是它与默认规则“先补封皮，再完整重复”的区别。模板展开为 {plan.Steps.Count} 步：{CoverSequenceParser.DescribeSteps(plan.Steps)}，即共 {plan.CoverCopies} 份封皮、{plan.ContentCopies} 份内容，按 3-2-1 分批送印。" +
                          (twoFiles
                              ? $"两个文件时，皮 = 封皮.docx（整份 1 页），内 = 内容.docx（整份 {contentPages} 页）。"
                              : $"同一文档时，皮 = 第 1 页（每份 1 页），内 = 第 2 页到末页（每份 {contentPages} 页）。") +
                          $"按 {documentPages} 页文档估算：{plan.CoverCopies}×1 + {plan.ContentCopies}×{contentPages} = {totalPages} 页。所有纸张请使用单面打印。";
            summary = $"模板共 {plan.Steps.Count} 步（{plan.Steps.Count} 个送印块）：皮 {plan.CoverCopies} 份 + 内 {plan.ContentCopies} 份；按 {documentPages} 页文档估算约 {totalPages} 页（{plan.CoverCopies}×1 + {plan.ContentCopies}×{contentPages} = {totalPages} 页）。";
            return new ModeDemoResult(rule, explanation, summary, groups);
        }

        var covers = NormalizeCopies(request.Copies);
        var contents = Math.Max(1, request.ContentCopies);
        string? warning = null;
        if (contents > covers)
        {
            warning = $"内容份数（{contents}）大于封皮份数（{covers}），默认规则要求封皮份数不少于内容份数；已按内容 {covers} 份（等于封皮份数）计算。";
            contents = covers;
        }

        // 默认规则复用真实的分套计划器：先补 P-N 份封皮，再完整重复 N 遍（封皮 → 内容）。
        var defaultPlan = CoverPairPlanBuilder.Build(covers, contents, out var pairError);
        if (defaultPlan is null)
            throw new InvalidOperationException("封面/内容示例参数无效：" + pairError);

        var extra = defaultPlan.ExtraCoverCopies;
        if (extra > 0)
        {
            groups.Add(new ModeDemoGroup("先补封皮", new[]
            {
                new ModeDemoBlock(coverLabel, $"{coverScope} × {extra} 份", ModeDemoTone.Cover),
            }));
        }
        for (var round = 1; round <= defaultPlan.ContentCopies; round++)
        {
            groups.Add(new ModeDemoGroup($"第 {round} 遍", new[]
            {
                new ModeDemoBlock(coverLabel, $"{coverScope} × 1 份", ModeDemoTone.Cover),
                new ModeDemoBlock(contentLabel, $"{contentScope} × 1 份", ModeDemoTone.Content),
            }));
        }

        var total = defaultPlan.PhysicalPages(1, contentPages);
        var blockCount = (extra > 0 ? 1 : 0) + defaultPlan.ContentCopies * 2;
        rule = "封面/内容分打（默认规则）：封皮份数 P 必须不少于内容份数 N；先补足 P-N 张封皮，再完整重复 N 遍「封皮 → 内容」，每遍封皮 1 份、内容 1 份。同一文档：封皮 = 第 1 页，内容 = 第 2 页到末页；两个文件：封皮.docx 整份作封皮，内容.docx 整份作内容。若改用顺序模板，则不再按本规则，而是完全按模板顺序送印。只支持单面打印。";
        var extraText = extra > 0
            ? $"先多打 {extra} 张封皮，再完整重复 {defaultPlan.ContentCopies} 遍「封皮 → 内容」，每遍封皮 1 份、内容 1 份。"
            : $"封皮和内容份数相同，不需要先补封皮，直接完整重复 {defaultPlan.ContentCopies} 遍「封皮 → 内容」，每遍封皮 1 份、内容 1 份。";
        var sourceText = twoFiles
            ? $"两个文件时，封皮.docx 整份（1 页）作封皮，内容.docx 整份（{contentPages} 页）作内容。"
            : $"同一文档时，封皮 = 第 1 页，内容 = 第 2 页到末页（每份 {contentPages} 页）。";
        explanation = $"示例文档共 {documentPages} 页，封皮份数 {defaultPlan.CoverCopies} 份、内容份数 {defaultPlan.ContentCopies} 份。默认规则下，{extraText}{sourceText}若改用顺序模板，封皮份数和内容份数输入不再生效，而是完全按模板顺序打印。所有纸张请使用单面打印。";
        summary = $"共 {blockCount} 个送印块，按 {documentPages} 页文档估算约 {total} 页（封皮 {defaultPlan.CoverCopies}×1 + 内容 {defaultPlan.ContentCopies}×{contentPages} = {total} 页）。";
        return new ModeDemoResult(rule, explanation, summary, groups, warning);
    }

    private static ModeDemoResult BuildPageGrouped(ModeDemoRequest request)
    {
        var documentPages = Math.Max(2, request.DocumentPages);
        var maxCoverPages = documentPages - 1;
        var rawCoverPages = request.CoverPageCount;
        var coverPages = Math.Clamp(rawCoverPages, 1, maxCoverPages);
        var coverCopies = NormalizeCopies(request.Copies);
        var contentCopies = Math.Max(1, request.ContentCopies);
        string? warning = rawCoverPages < 1 || rawCoverPages > maxCoverPages
            ? $"封皮页数（{rawCoverPages}）需在 1–{maxCoverPages} 页之间（至少留 1 页作内容），已按 {coverPages} 页封皮计算。"
            : null;

        // 复用真实计划：前 K 页按页分组（不逐份），其余页按整份重复 N 遍。
        var plan = PrintPlanBuilder.Build(
            PrintRule.PageGrouped(coverPages, coverCopies, contentCopies),
            documentPages,
            defaultCopies: 1,
            defaultPages: null,
            out var planError);
        if (plan is null || plan.Segments.Count != 2)
            throw new InvalidOperationException("封皮按页分打示例参数无效：" + (planError ?? "无法生成分段计划。"));

        var contentSegment = plan.Segments[1];
        var total = plan.PhysicalPages ?? coverPages * coverCopies + (documentPages - coverPages) * contentCopies;

        var coverBlocks = new List<ModeDemoBlock>(coverPages);
        for (var page = 1; page <= coverPages; page++)
            coverBlocks.Add(new ModeDemoBlock($"第 {page} 页", $"封皮 × {coverCopies} 份", ModeDemoTone.Cover));

        var contentRange = contentSegment.Pages;
        var contentScope = contentRange.Kind == PageRangeKind.All
            ? $"全部 {documentPages} 页"
            : FormatPageSpan(contentRange.From, contentRange.To);
        var contentBlock = new ModeDemoBlock("内容", $"{contentScope} × {contentCopies} 份", ModeDemoTone.Content);
        var groups = new[]
        {
            new ModeDemoGroup($"前 {coverPages} 页封皮：每页各自 {coverCopies} 份", coverBlocks),
            new ModeDemoGroup($"内容：整份 × {contentCopies} 份", new[] { contentBlock }),
        };

        var pageList = string.Join("、", Enumerable.Range(1, coverPages).Select(p => $"第 {p} 页 {coverCopies} 份"));
        const string rule = "封皮按页分打：前几页（封皮页数）都作为封皮，每一页各自打印“封皮每页份数”那么多份，同一页的份数连续出纸（第 1 页的份数打完，再打第 2 页的份数……），按页分组，不按整套排列；其余页作为内容，不拆页，按整份连续重复“内容份数”那么多遍，每一遍都按页顺序完整打印。请使用单面打印。";
        var explanation = $"示例文档共 {documentPages} 页，前 {coverPages} 页为封皮，剩余 {documentPages - coverPages} 页为内容。封皮按页分组：每页各自打印 {coverCopies} 份，也就是{pageList}；内容不拆页，整份（{contentScope}）重复 {contentCopies} 遍，每一遍都是完整的一份内容。封皮“按页各自凑份数”和内容“按整份逐份重复”是两种不同排法。共 {coverPages + 1} 个送印块，估算 {coverPages}×{coverCopies} + {documentPages - coverPages}×{contentCopies} = {total} 页。所有纸张请使用单面打印。";
        var summary = $"共 {coverPages + 1} 个送印块，估算约 {total} 页（封皮 {coverPages}×{coverCopies} + 内容 {documentPages - coverPages}×{contentCopies} = {total} 页）。";
        return new ModeDemoResult(rule, explanation, summary, groups, warning);
    }

    private static ModeDemoResult BuildSet(ModeDemoRequest request)
    {
        var copies = Math.Clamp(request.Copies, 1, 3);

        // 复用真实成套计划：套 → 项顺序展开，每套固定 Word → PDF → Excel。
        var plan = SetPrintPlanBuilder.Build(
            new[] { "Word 文档.docx", "PDF 文档.pdf", "Excel 表格.xlsx" },
            new[] { string.Empty, string.Empty, "1" },
            copies,
            out var planError);
        if (plan is null)
            throw new InvalidOperationException("成套打印示例参数无效：" + planError);

        var occurrences = plan.EnumerateOccurrences().ToList();
        var groups = new List<ModeDemoGroup>(plan.Copies);
        for (var set = 1; set <= plan.Copies; set++)
        {
            var blocks = new List<ModeDemoBlock>(plan.Items.Count);
            foreach (var occurrence in occurrences.Where(o => o.SetNumber == set))
            {
                var item = occurrence.Item;
                blocks.Add(item.Kind switch
                {
                    PrintFileKind.Word => new ModeDemoBlock("Word 文档", $"全部 {SetWordPages} 页 · 1 份", ModeDemoTone.Word),
                    PrintFileKind.Pdf => new ModeDemoBlock("PDF 文档", $"全部 {SetPdfPages} 页 · 1 份", ModeDemoTone.Pdf),
                    PrintFileKind.Spreadsheet => new ModeDemoBlock("Excel 表格", $"{item.Scope} · 1 份（整表）", ModeDemoTone.Sheet),
                    _ => throw new InvalidOperationException("未知的成套打印文件类型。"),
                });
            }
            groups.Add(new ModeDemoGroup($"第 {set} 套", blocks));
        }

        var knownPages = (SetWordPages + SetPdfPages) * plan.Copies;
        const string rule = "成套打印：每套按 Word 文档 → PDF 文档 → Excel 表格 的顺序逐项送印，一套完成后才开始下一套。Word（3 页）打印全部页；PDF（2 页）打印全部页；Excel 只打印工作表 1，整表打印，不按物理页估算。每项都是独立的打印作业，逐项出纸，不会合并成一个作业，需要人工装订成一套。";
        var explanation = $"示例每套 3 项：Word 文档（全部 3 页）→ PDF 文档（全部 2 页）→ Excel 表格（工作表 1，整表）。本示例打印 {plan.Copies} 套：每一套都先 Word、再 PDF、最后 Excel，一整套打完后才从 Word 开始下一套，整套重复 {plan.Copies} 次；每套内部顺序不变。Excel 只打印工作表 1 且整表打印，工作表数不能当作物理页数。实际使用时，清单和每项的打印范围由“成套清单…”里选定的方案决定；内置默认方案“华锦签证”的顺序也是 Word → PDF → Excel，Excel 默认工作表 1。";
        var summary = $"每套 {plan.Items.Count} 项 × {plan.Copies} 套 = {plan.TotalOccurrences} 个打印作业；逐项送印、人工装订，不会合并成一个作业。Word、PDF 估算约 {knownPages} 页（不含 Excel 物理页）。";
        return new ModeDemoResult(rule, explanation, summary, groups);
    }

    private static int NormalizeCopies(int copies) => Math.Clamp(copies, 1, 4);

    private static int CountSelectedPages(IReadOnlyList<PageRange> ranges, int totalPages) =>
        ranges.Sum(r => r.Kind == PageRangeKind.All ? totalPages : r.To - r.From + 1);

    private static string DescribePageRange(IReadOnlyList<PageRange> ranges, int totalPages)
    {
        if (ranges.Count == 1 && ranges[0].Kind == PageRangeKind.All)
            return $"全部 {totalPages} 页";
        return string.Join("、", ranges.Select(r =>
            r.Kind == PageRangeKind.All ? $"全部 {totalPages} 页" : FormatPageSpan(r.From, r.To)));
    }

    private static string DescribeSheetRange(IReadOnlyList<PageRange> ranges)
    {
        if (ranges.Count == 1 && ranges[0].Kind == PageRangeKind.All)
            return "全部工作表";
        return "工作表 " + string.Join("、", ranges.Select(r => r.Kind == PageRangeKind.All ? "全部" : FormatRange(r)));
    }

    private static string FormatRange(PageRange range) =>
        range.From == range.To ? range.From.ToString() : $"{range.From}–{range.To}";

    private static string FormatPageSpan(int from, int to) =>
        from == to ? $"第 {from} 页" : $"第 {from}–{to} 页";
}
