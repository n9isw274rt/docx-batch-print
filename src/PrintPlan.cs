namespace DocxPrint;

/// <summary>打印模式：日常整份 / 封面内容分打（皮内打印）。</summary>
public enum PrintMode
{
    Daily,
    CoverContent,
}

/// <summary>用户意图：日常整份，或封皮 P 份 + 内容 N 份。</summary>
public sealed record PrintRule(bool SplitCover, int CoverCopies, int ContentCopies)
{
    public static readonly PrintRule Whole = new(false, 0, 0);

    public static PrintRule Cover(int coverCopies, int contentCopies) => new(true, coverCopies, contentCopies);
}

public enum PageRangeKind
{
    All,
    FromTo,
}

/// <summary>
/// 页码范围。WPS 的 PrintOut.Pages 参数不生效，必须用 Range=3(wdPrintFromTo) + From/To；
/// 由打印引擎把 PageRange 映射成对应参数。
/// </summary>
public sealed record PageRange(PageRangeKind Kind, int From = 0, int To = 0)
{
    public static readonly PageRange All = new(PageRangeKind.All);

    public static PageRange Exact(int from, int to) => new(PageRangeKind.FromTo, from, to);
}

/// <summary>一段实际送印：页码范围 + 份数。</summary>
public sealed record PrintSegment(PageRange Pages, int Copies);

/// <summary>一个文件本次的完整打印计划。PhysicalPages 仅用于提示实际出纸页数。</summary>
public sealed record PrintPlan(IReadOnlyList<PrintSegment> Segments, int? PhysicalPages);

/// <summary>
/// 把「日常整份 / 封皮 P 份 + 内容 N 份」编译成按顺序送印的分段计划。
/// 纯逻辑、不依赖 WinForms/WPS，便于单测。
/// </summary>
public static class PrintPlanBuilder
{
    /// <summary>
    /// rule == null 或 SplitCover == false：按普通整份打印（defaultCopies / defaultPages）。
    /// 失败返回 null，error 给出用户可读原因。
    /// </summary>
    public static PrintPlan? Build(PrintRule? rule, int totalPages, int defaultCopies, string? defaultPages,
        out string? error)
    {
        error = null;
        if (rule is { SplitCover: true }) return BuildCover(rule, totalPages, out error);

        if (defaultCopies < 1)
        {
            error = "份数必须大于 0。";
            return null;
        }

        var range = ParsePages(defaultPages, totalPages, out error);
        if (range is null) return null;

        var segments = new[] { new PrintSegment(range, defaultCopies) };
        int? physical = range.Kind == PageRangeKind.All && totalPages > 0 ? defaultCopies * totalPages : null;
        return new PrintPlan(segments, physical);
    }

    private static PrintPlan? BuildCover(PrintRule rule, int totalPages, out string? error)
    {
        error = null;
        var cover = rule.CoverCopies;
        var content = rule.ContentCopies;
        if (cover < 1 || content < 1)
        {
            error = "封皮份数和内容份数都必须大于 0。";
            return null;
        }
        if (cover < content)
        {
            error = $"封皮份数（{cover}）不能小于内容份数（{content}）。";
            return null;
        }
        if (totalPages <= 0)
        {
            error = "无法读取文档页数，不能按封面/内容分打。";
            return null;
        }

        // 三皮三内：与普通整份打印等价，不拆页。
        if (cover == content)
        {
            return new PrintPlan(new[] { new PrintSegment(PageRange.All, content) }, content * totalPages);
        }

        if (totalPages < 2)
        {
            error = $"文档只有 {totalPages} 页，无法区分封皮和内容。";
            return null;
        }

        // 四皮三内：先加印 (P-N) 张第 1 页，再整份打 N 份。
        var segments = new List<PrintSegment>(2)
        {
            new(PageRange.Exact(1, 1), cover - content),
            new(PageRange.All, content),
        };
        var physical = cover + content * (totalPages - 1);
        return new PrintPlan(segments, physical);
    }

    /// <summary>解析现有 --selftest 的页码范围："" / "1" / "2-5"。</summary>
    private static PageRange? ParsePages(string? pages, int totalPages, out string? error)
    {
        error = null;
        var text = (pages ?? string.Empty).Trim();
        if (text.Length == 0) return PageRange.All;

        int from;
        int to;
        var dash = text.IndexOf('-');
        if (dash < 0)
        {
            if (!int.TryParse(text, out from))
            {
                error = $"页码范围格式无效：{text}";
                return null;
            }
            to = from;
        }
        else
        {
            if (!int.TryParse(text[..dash], out from) || !int.TryParse(text[(dash + 1)..], out to))
            {
                error = $"页码范围格式无效：{text}";
                return null;
            }
        }

        if (from < 1 || to < from || (totalPages > 0 && to > totalPages))
        {
            error = $"页码范围超出文档页数：{text}";
            return null;
        }

        return PageRange.Exact(from, to);
    }
}
