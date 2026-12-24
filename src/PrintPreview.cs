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
    int StepIntervalMs);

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
        sb.AppendLine($"DocxPrint 打印规则预览 · {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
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

        if (input.ModeIndex == 0)
            BuildDaily(sb, infos, input);
        else if (input.ModeIndex == 1)
            BuildCover(sb, infos, input);
        else if (input.ModeIndex == 2)
            BuildPageGrouped(sb, infos, input);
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
        if (infos.Count > 0 && infos.All(i => i.Pages.HasValue && i.Kind is "PDF" or "DOCX"))
            sb.AppendLine($"全部页未裁剪的粗估：{infos.Sum(i => i.Pages!.Value) * input.DailyCopies} 页（有限定页范围时以实际选择为准）。");
        else
            sb.AppendLine("页数估算：部分文件无法预览页数（表格或页数未知），以实际打印为准。");
    }

    private static void BuildCover(StringBuilder sb, List<PreviewFileInfo> infos, PrintPreviewInput input)
    {
        var plan = ParsePlan(input, sb);
        if (input.CoverSourceIndex == 1)
        {
            sb.AppendLine("【规则】封面/内容分打 · 来源：两个文件");
            var pairs = CoverFilePairer.PairMany(infos.Select(i => i.Path).ToList(), false, out var pairError);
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
