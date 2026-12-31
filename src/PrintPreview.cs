using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace DocxPrint;

public sealed record PreviewFileInfo(string Path, string Kind, int? Pages, int? Sheets, string? Note);

public sealed record PrintPreviewInput(
    int ModeIndex,
    int CoverSourceIndex,
    int CoverCopies,
    int ContentCopies,
    string? TemplateName,
    string? TemplatePattern,
    int PageCoverPages,
    int PageCoverCopies,
    int PageContentCopies,
    int DailyCopies,
    string DailyPages,
    int DailyIntervalSec,
    bool WaitDrainEachStep,
    int StepIntervalMs,
    bool DualSwapped = false,
    IReadOnlyList<string>? SetItemPages = null);

/// <summary>只读打印规则/页数估算预览；不会启动 WPS/PDF 工具，也不打印。</summary>
public static class PrintPreviewBuilder
{
    public static PreviewFileInfo ReadFileInfo(string path)
    {
        var ext = (Path.GetExtension(path) ?? string.Empty).ToLowerInvariant();
        if (ext == ".pdf")
        {
            if (PdfPageCounter.TryGetPageCount(path, out var pages, out var error))
                return new PreviewFileInfo(path, "PDF", pages, null, null);
            return new PreviewFileInfo(path, "PDF", null, null, "页数读取失败：" + error);
        }
        if (ext == ".docx")
        {
            var pages = ReadDocxPropertyPages(path);
            return new PreviewFileInfo(path, "DOCX", pages, null,
                pages.HasValue ? "页数来自文件属性，可能不是最新" : "页数未知（文件属性没有 Pages）");
        }
        if (ext == ".doc")
            return new PreviewFileInfo(path, "DOC", null, null, "旧版 .doc 无法轻量预览页数，以 WPS 打开为准");
        if (ext == ".xlsx")
        {
            var sheets = ReadXlsxSheetCount(path);
            return new PreviewFileInfo(path, "XLSX", null, sheets,
                sheets.HasValue ? "工作表数来自预览；每表页数打印时决定" : "工作表数未知");
        }
        if (ext == ".xls")
            return new PreviewFileInfo(path, "XLS", null, null, "旧版 .xls 无法轻量预览工作表数");
        return new PreviewFileInfo(path, ext.TrimStart('.').ToUpperInvariant(), null, null, null);
    }

    public static string Build(IReadOnlyList<string> paths, PrintPreviewInput input)
    {
        var infos = paths.Select(ReadFileInfo).ToList();
        var sb = new StringBuilder();
        sb.AppendLine($"DocxPrint 本次打印核对（估算）· {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        sb.AppendLine($"模式：{ModeName(input.ModeIndex)}；列表：{paths.Count} 个文件");
        sb.AppendLine();
        sb.AppendLine("【文件页数估算】");
        for (var i = 0; i < infos.Count; i++)
        {
            var info = infos[i];
            var extras = new List<string>();
            if (info.Pages.HasValue) extras.Add($"{info.Pages} 页");
            if (info.Sheets.HasValue) extras.Add($"{info.Sheets} 个工作表");
            if (!string.IsNullOrWhiteSpace(info.Note)) extras.Add(info.Note!);
            sb.AppendLine($"{i + 1}. {Path.GetFileName(info.Path)} — {info.Kind}" + (extras.Count > 0 ? "：" + string.Join("；", extras) : string.Empty));
        }
        sb.AppendLine();

        var blockers = input.ModeIndex is 1 or 2 ? infos.Where(i => !PrintFileKinds.IsWord(i.Path)).ToList() : new List<PreviewFileInfo>();
        if (blockers.Count > 0)
        {
            sb.AppendLine("【无法按当前模式打印】");
            sb.AppendLine($"当前模式「{ModeName(input.ModeIndex)}」只支持 .docx / .doc；以下文件不支持，点「开始打印」会直接拒绝整个列表：");
            foreach (var blocker in blockers)
                sb.AppendLine($"  · {Path.GetFileName(blocker.Path)}（{blocker.Kind}）");
            sb.AppendLine("未生成规则与页数估算。请改用「日常打印」或移除这些文件。");
            sb.AppendLine();
        }
        else if (input.ModeIndex == 0)
            BuildDaily(sb, infos, input);
        else if (input.ModeIndex == 1)
            BuildCover(sb, infos, input);
        else if (input.ModeIndex == 2)
            BuildPageGrouped(sb, infos, input);
        else if (input.ModeIndex == 3)
            BuildSet(sb, infos, input);
        else
            sb.AppendLine("未知打印模式。");

        sb.AppendLine();
        sb.AppendLine("说明：PDF 页数为实际读取；DOCX 页数来自文件属性（可能不是最新/不准确）；表格不按页估算。实际页数/排版以 WPS/Excel 打开后的结果为准。");
        sb.AppendLine("本预览为只读：不会启动打印、不会打开 WPS/PDF，也不会修改设置或文件。");
        return sb.ToString();
    }

    private static void BuildDaily(StringBuilder sb, List<PreviewFileInfo> infos, PrintPreviewInput input)
    {
        sb.AppendLine("【规则】日常打印");
        sb.AppendLine($"每份文件 {input.DailyCopies} 份；页范围 {(string.IsNullOrWhiteSpace(input.DailyPages) ? "全部" : input.DailyPages)}；间隔 {input.DailyIntervalSec} 秒/份。");
        sb.AppendLine("Word/PDF 按页范围打印；表格按所选工作表整表打印（页范围按工作表序号解析）。");
        var pagesText = (input.DailyPages ?? string.Empty).Trim();
        if (pagesText.Length > 0)
        {
            var known = infos.Where(i => i.Pages.HasValue).ToList();
            if (known.Count == 0)
            {
                sb.AppendLine("页范围估算：当前文件无法轻量读取页数（表格/旧格式），以实际打印为准。");
                return;
            }
            var total = 0;
            var anyUnknown = false;
            foreach (var info in infos)
            {
                if (info.Pages is not int pages) { anyUnknown = true; continue; }
                var ranges = PrintPlanBuilder.ParsePageRanges(pagesText, pages, out var error);
                if (ranges is null)
                {
                    sb.AppendLine($"页范围无效（{Path.GetFileName(info.Path)}，按 {pages} 页估算）：{error}");
                    return;
                }
                total += ranges.Sum(r => r.Kind == PageRangeKind.All ? pages : r.To - r.From + 1) * input.DailyCopies;
            }
            sb.AppendLine($"按页范围「{pagesText}」的估算：共 {total} 页" +
                          (anyUnknown ? "（不含无法读取页数的文件/表格）" : "（DOCX 按文件属性页数，仅估算）") + "。");
            return;
        }
        if (infos.Count > 0 && infos.All(i => i.Pages.HasValue && i.Kind is "PDF" or "DOCX"))
            sb.AppendLine($"全部页未裁剪的粗估：{infos.Sum(i => i.Pages!.Value) * input.DailyCopies} 页。");
        else
            sb.AppendLine("页数估算：部分文件无法预览页数（表格或页数未知），以实际打印为准。");
    }

    private static void BuildCover(StringBuilder sb, List<PreviewFileInfo> infos, PrintPreviewInput input)
    {
        var plan = ParsePlan(input, sb);
        if (input.CoverSourceIndex == 1)
        {
            sb.AppendLine("【规则】封面/内容分打 · 来源：两个文件");
            IReadOnlyList<CoverFilePair>? pairs;
            string? pairError;
            if (infos.Count == 2)
            {
                var pair = CoverFilePairer.Pair(infos[0].Path, infos[1].Path, input.DualSwapped);
                pairError = pair is null ? "无法自动配成封皮/内容（需要两个不同的 Word 文档）。" : null;
                pairs = pair is null ? null : new[] { pair };
            }
            else
            {
                pairs = CoverFilePairer.PairMany(infos.Select(i => i.Path).ToList(), input.DualSwapped, out pairError);
            }
            if (pairs is null)
            {
                sb.AppendLine($"当前列表无法自动配对：{pairError}");
                return;
            }
            sb.AppendLine($"配对：{pairs.Count} 对（多对按顺序逐对打印）");
            var order = 0;
            foreach (var pair in pairs)
                sb.AppendLine($"  {++order}) 封皮：{Path.GetFileName(pair.CoverPath)}；内容：{Path.GetFileName(pair.ContentPath)}");
            if (plan is null) return;
            var map = infos.ToDictionary(i => i.Path, i => i, StringComparer.OrdinalIgnoreCase);
            double total = 0;
            var allKnown = true;
            foreach (var pair in pairs)
            {
                map.TryGetValue(pair.CoverPath, out var cp);
                map.TryGetValue(pair.ContentPath, out var np);
                if (cp?.Pages is int cPages && np?.Pages is int nPages)
                {
                    var physical = plan.CoverCopies * cPages + plan.ContentCopies * nPages;
                    sb.AppendLine($"  {Path.GetFileName(pair.CoverPath)} + {Path.GetFileName(pair.ContentPath)}：{plan.CoverCopies}×{cPages} + {plan.ContentCopies}×{nPages} = {physical} 页");
                    total += physical;
                }
                else
                {
                    allKnown = false;
                    sb.AppendLine($"  {Path.GetFileName(pair.CoverPath)} + {Path.GetFileName(pair.ContentPath)}：页数未知，无法估算实物页数");
                }
            }
            if (allKnown) sb.AppendLine($"合计估算：{total:0.##} 页（仅估算，以实际排版为准）");
            AppendPacing(sb, input);
        }
        else
        {
            sb.AppendLine("【规则】封面/内容分打 · 来源：同一文档");
            sb.AppendLine("皮=第 1 页；内=第 2 页到末页。每个文档至少需要 2 页，否则该文件会失败。");
            if (plan is null) return;
            foreach (var info in infos)
            {
                if (info.Pages is int pages)
                {
                    if (pages < 2)
                        sb.AppendLine($"  {Path.GetFileName(info.Path)}：{pages} 页 — 不足 2 页，会失败");
                    else
                        sb.AppendLine($"  {Path.GetFileName(info.Path)}：{plan.CoverCopies}×1 + {plan.ContentCopies}×{pages - 1} = {plan.CoverCopies + plan.ContentCopies * (pages - 1)} 页（按 {pages} 页估算）");
                }
                else
                    sb.AppendLine($"  {Path.GetFileName(info.Path)}：页数未知，无法估算（仍需至少 2 页）");
            }
            AppendPacing(sb, input);
        }
    }

    private static void BuildPageGrouped(StringBuilder sb, List<PreviewFileInfo> infos, PrintPreviewInput input)
    {
        sb.AppendLine("【规则】封皮按页分打");
        sb.AppendLine($"前 {input.PageCoverPages} 页为封皮（每页 {input.PageCoverCopies} 份）；其余每页 {input.PageContentCopies} 份。要求文档页数 > {input.PageCoverPages}，否则该文件会失败。");
        foreach (var info in infos)
        {
            if (info.Pages is not int pages) { sb.AppendLine($"  {Path.GetFileName(info.Path)}：页数未知，无法估算"); continue; }
            if (pages <= input.PageCoverPages) { sb.AppendLine($"  {Path.GetFileName(info.Path)}：{pages} 页，页数不足（需 > {input.PageCoverPages}），会失败"); continue; }
            var est = input.PageCoverPages * input.PageCoverCopies + (pages - input.PageCoverPages) * input.PageContentCopies;
            sb.AppendLine($"  {Path.GetFileName(info.Path)}：{input.PageCoverPages}×{input.PageCoverCopies} + {pages - input.PageCoverPages}×{input.PageContentCopies} = {est} 页（按 {pages} 页估算）");
        }
    }

    private static void BuildSet(StringBuilder sb, List<PreviewFileInfo> infos, PrintPreviewInput input)
    {
        sb.AppendLine("【规则】成套打印");
        var paths = infos.Select(i => i.Path).ToList();
        var ranges = input.SetItemPages?.ToList();
        var plan = SetPrintPlanBuilder.Build(paths, ranges, input.DailyCopies, out var error);
        if (plan is null)
        {
            sb.AppendLine("成套规则无效：" + error);
            return;
        }
        sb.AppendLine($"整套份数：{plan.Copies} 套；每套 {plan.Items.Count} 项，逐套按下列顺序打印（每项用自己的范围）。");
        sb.AppendLine("每项是独立打印作业：整套每一项均完成且无告警，并且全部套数成功，才会自动清空列表。");
        double knownPages = 0;
        var anyUnknown = false;
        for (var i = 0; i < infos.Count; i++)
        {
            var info = infos[i];
            var item = plan.Items[i];
            string estimate;
            if (info.Kind is "PDF" or "DOCX")
            {
                if (info.Pages is int pages)
                {
                    var selected = PrintPlanBuilder.ParsePageRanges(item.Pages, pages, out var rangeError);
                    if (selected is null)
                    {
                        estimate = $"范围无效或超出文档页数（共 {pages} 页）：{rangeError}";
                        anyUnknown = true;
                    }
                    else
                    {
                        var selectedPages = selected.Sum(r => r.Kind == PageRangeKind.All ? pages : r.To - r.From + 1);
                        var total = selectedPages * plan.Copies;
                        knownPages += total;
                        estimate = $"约 {selectedPages} 页/套 × {plan.Copies} 套 = {total} 页";
                    }
                }
                else
                {
                    estimate = "页数未知，按实际打印为准";
                    anyUnknown = true;
                }
            }
            else if (info.Kind is "XLSX" or "XLS")
            {
                if (info.Sheets is int sheets)
                {
                    var selected = PrintPlanBuilder.ParsePageRanges(item.Pages, sheets, out var rangeError, "工作表");
                    if (selected is null)
                    {
                        estimate = $"工作表范围无效或超出（共 {sheets} 个工作表）：{rangeError}";
                    }
                    else
                    {
                        var selectedSheets = selected.Sum(r => r.Kind == PageRangeKind.All ? sheets : r.To - r.From + 1);
                        estimate = $"{selectedSheets} 个工作表/套 × {plan.Copies} 套 = {selectedSheets * plan.Copies} 个工作表（物理页数未知）";
                    }
                }
                else
                {
                    estimate = "工作表数未知，按实际打印为准";
                }
                anyUnknown = true;
            }
            else
            {
                estimate = "页数未知，按实际打印为准";
                anyUnknown = true;
            }
            sb.AppendLine($"  {i + 1}. {Path.GetFileName(info.Path)} — {item.Scope}：{estimate}");
        }
        sb.AppendLine(knownPages > 0
            ? $"Word/PDF 估算合计：{knownPages:0.##} 页" + (anyUnknown ? "（未含页数未知或表格的物理页；DOCX 属性页数可能滞后）。" : "（DOCX 属性页数可能滞后，仅估算）。")
            : "估算合计：无法根据现有属性估算物理页数，以实际打印为准。");
        sb.AppendLine("中途停止或失败时不再送后续项/后续套；当前版本不自动补打成套剩余，请核对已送内容后手动补打。");
    }

    private static CoverPairPlan? ParsePlan(PrintPreviewInput input, StringBuilder sb)
    {
        if (!string.IsNullOrWhiteSpace(input.TemplatePattern))
        {
            var plan = CoverSequenceParser.Parse(input.TemplatePattern, out var error);
            if (plan is null)
            {
                sb.AppendLine($"顺序模板「{input.TemplateName ?? "未命名"}」无效：{error}");
                return null;
            }
            sb.AppendLine($"顺序模板：「{input.TemplateName ?? "未命名"}」→ {CoverSequenceParser.DescribeSteps(plan.Steps)}");
            sb.AppendLine($"每份：封皮 {plan.CoverCopies} 份、内容 {plan.ContentCopies} 份；不分套时的份数以模板统计为准。");
            return plan;
        }
        var defaultPlan = CoverPairPlanBuilder.Build(input.CoverCopies, input.ContentCopies, out var defaultError);
        if (defaultPlan is null)
        {
            sb.AppendLine("默认分套参数无效：" + defaultError);
            return null;
        }
        sb.AppendLine($"默认规则：先补 {input.CoverCopies - input.ContentCopies} 张封皮，再（封皮 → 内容）×{input.ContentCopies}；每份：封皮 {input.CoverCopies}、内容 {input.ContentCopies}。");
        return defaultPlan;
    }

    private static void AppendPacing(StringBuilder sb, PrintPreviewInput input)
    {
        sb.AppendLine($"节流：每步等队列清空 {(input.WaitDrainEachStep ? "开启" : "关闭（仅调试）")}；步间隔 {input.StepIntervalMs} ms；仅单面打印。");
    }

    private static string ModeName(int mode) => mode switch
    {
        0 => "日常打印",
        1 => "封面/内容分打",
        2 => "封皮按页分打",
        3 => "成套打印",
        _ => $"未知（{mode}）",
    };

    private static int? ReadDocxPropertyPages(string path)
    {
        try
        {
            using var zip = ZipFile.OpenRead(path);
            var entry = zip.GetEntry("docProps/app.xml");
            if (entry is null) return null;
            using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
            var text = reader.ReadToEnd();
            var match = Regex.Match(text, @"<Pages>\s*(\d+)\s*</Pages>");
            return match.Success && int.TryParse(match.Groups[1].Value, out var pages) && pages > 0 ? pages : null;
        }
        catch { return null; }
    }

    private static int? ReadXlsxSheetCount(string path)
    {
        try
        {
            using var zip = ZipFile.OpenRead(path);
            var entry = zip.GetEntry("xl/workbook.xml");
            if (entry is null) return null;
            using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
            var text = reader.ReadToEnd();
            var count = Regex.Matches(text, @"<sheet\b").Count;
            return count > 0 ? count : null;
        }
        catch { return null; }
    }
}
