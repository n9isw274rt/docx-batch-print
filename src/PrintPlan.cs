namespace DocxPrint;

/// <summary>打印模式：日常整份 / 封面内容分打（皮内穿插） / 封皮按页分打（多页封皮）。</summary>
public enum PrintMode
{
    Daily,
    CoverContent,
    PageGroupedCover,
}

/// <summary>
/// 用户意图。
/// - CoverContent：封皮（第 1 页）P 份 + 内容 N 份；P >= N，先加印 P-N 份封皮，再整份 N 份（旧皮内穿插）。
/// - PageGroupedCover：前 K 页封皮，每页各打 P 份并按页分组，然后其余内容打 N 份（新按页分打）。
/// </summary>
public sealed record PrintRule(PrintMode Mode, int CoverPages, int CoverCopies, int ContentCopies)
{
    public bool SplitCover => Mode != PrintMode.Daily;

    public static readonly PrintRule Whole = new(PrintMode.Daily, 1, 0, 0);

    public static PrintRule Cover(int coverCopies, int contentCopies) =>
        new(PrintMode.CoverContent, 1, coverCopies, contentCopies);

    public static PrintRule PageGrouped(int coverPages, int coverCopies, int contentCopies) =>
        new(PrintMode.PageGroupedCover, coverPages, coverCopies, contentCopies);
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

/// <summary>
/// 一段实际送印：页码范围 + 份数 + 是否逐份排列。
/// Collate=false 用于“封皮按页分打”：同一范围的多份按页分组（1-3 页 ×4 份 → 1111 2222 3333），
/// 而不是按套（123 123 123 123）。Phase 0 已验证 WPS 第 12 个参数 Collate 生效。
/// </summary>
public sealed record PrintSegment(PageRange Pages, int Copies, bool Collate = true);

/// <summary>一个文件本次的完整打印计划。PhysicalPages 仅用于提示实际出纸页数。</summary>
public sealed record PrintPlan(IReadOnlyList<PrintSegment> Segments, int? PhysicalPages);

/// <summary>
/// 把三种打印模式编译成按顺序送印的分段计划。纯逻辑、不依赖 WinForms/WPS，便于单测。
/// </summary>
public static class PrintPlanBuilder
{
    /// <summary>
    /// rule == null 或 Daily：按普通整份打印（defaultCopies / defaultPages）。
    /// 失败返回 null，error 给出用户可读原因。
    /// </summary>
    public static PrintPlan? Build(PrintRule? rule, int totalPages, int defaultCopies, string? defaultPages,
        out string? error)
    {
        error = null;
        if (rule is { Mode: PrintMode.PageGroupedCover }) return BuildPageGrouped(rule, totalPages, out error);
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

    /// <summary>旧“皮内穿插”：第 1 页封皮，P >= N；先加印 P-N 张第 1 页，再整份打 N 份。</summary>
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

        var segments = new List<PrintSegment>(2)
        {
            new(PageRange.Exact(1, 1), cover - content),
            new(PageRange.All, content),
        };
        var physical = cover + content * (totalPages - 1);
        return new PrintPlan(segments, physical);
    }

    /// <summary>
    /// 新“封皮按页分打”：前 K 页封皮，每页各打 P 份（按页分组：1×P、2×P、…、K×P），
    /// 然后第 K+1～L 页内容打 N 份（整份重复，逐份排列）。
    /// </summary>
    private static PrintPlan? BuildPageGrouped(PrintRule rule, int totalPages, out string? error)
    {
        error = null;
        var coverPages = rule.CoverPages;
        var coverCopies = rule.CoverCopies;
        var contentCopies = rule.ContentCopies;

        if (coverPages < 1)
        {
            error = "封皮页数必须大于 0。";
            return null;
        }
        if (coverCopies < 1 || contentCopies < 1)
        {
            error = "封皮每页份数和内容份数都必须大于 0。";
            return null;
        }
        if (totalPages <= 0)
        {
            error = "无法读取文档页数，不能按封皮/内容分打。";
            return null;
        }
        if (coverPages > totalPages)
        {
            error = $"封皮页数（{coverPages}）不能超过文档页数（{totalPages}）。";
            return null;
        }
        if (coverPages == totalPages)
        {
            error = $"前 {coverPages} 页都是封皮，没有内容页；请减少封皮页数或取消该模式。";
            return null;
        }

        // 页范围 1..K × P 份，不逐份：得到 1111 2222 3333；
        // 内容范围 K+1..L × N 份，逐份：得到 内容完整重复 N 次。
        var segments = new List<PrintSegment>(2)
        {
            new(PageRange.Exact(1, coverPages), coverCopies, Collate: false),
            new(PageRange.Exact(coverPages + 1, totalPages), contentCopies, Collate: true),
        };
        var physical = coverCopies * coverPages + contentCopies * (totalPages - coverPages);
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
