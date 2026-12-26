namespace DocxPrint;

/// <summary>打印模式：日常整份 / 封面内容分打（皮内穿插） / 封皮按页分打（多页封皮） / 成套打印（多项依次成组重复）。</summary>
public enum PrintMode
{
    Daily,
    CoverContent,
    PageGroupedCover,
    SetPrint,
}

/// <summary>
/// 用户意图。
/// - CoverContent：封皮（第 1 页）P 份 + 内容 N 份；P >= N，先加印 P-N 份封皮，再整份 N 份（旧皮内穿插）。
/// - PageGroupedCover：前 K 页封皮，每页各打 P 份并按页分组，然后其余内容打 N 份（新按页分打）。
/// </summary>
public sealed record PrintRule(PrintMode Mode, int CoverPages, int CoverCopies, int ContentCopies)
{
    public bool SplitCover => Mode is PrintMode.CoverContent or PrintMode.PageGroupedCover;

    public static readonly PrintRule Whole = new(PrintMode.Daily, 1, 0, 0);

    public static PrintRule Cover(int coverCopies, int contentCopies) =>
        new(PrintMode.CoverContent, 1, coverCopies, contentCopies);

    public static PrintRule PageGrouped(int coverPages, int coverCopies, int contentCopies) =>
        new(PrintMode.PageGroupedCover, coverPages, coverCopies, contentCopies);
}

/// <summary>封面/内容分打：封皮的来源（同一文档第 1 页 / 两个独立文件）。</summary>
public enum CoverInputSource
{
    SameDocument = 0,
    TwoFiles = 1,
}

public enum CoverFileRole
{
    Cover,
    Content,
}

/// <summary>顺序模板的一个连续送印段：整份封皮/内容单元 × Copies 份（如 皮×3 / 内×1）。</summary>
public sealed record CoverPairStep(CoverFileRole Role, int Copies);

/// <summary>
/// 双文件「封皮 + 内容」的输出计划；与旧的同一文档封面模式保持相同的实物顺序：
/// 先补 P−N 份封皮，再循环 N 次（封皮→内容），即 P=6,N=3 时为
/// 封×4、内容、封皮、内容、封皮、内容（等价于 封,封,封,封,内,封,内,封,内）。
/// </summary>
public sealed record CoverPairPlan(
    int CoverCopies,
    int ContentCopies,
    int ExtraCoverCopies,
    IReadOnlyList<CoverPairStep> Steps)
{
    public int PhysicalPages(int coverPages, int contentPages) =>
        CoverCopies * coverPages + ContentCopies * contentPages;
}

public static class CoverPairPlanBuilder
{
    /// <summary>
    /// 校验并生成双文件分套计划：要求 P、N 都 ≥1 且 P ≥ N；
    /// 相邻同角色份数合并（减少 PrintOut 调用但保持物理顺序不变）。
    /// </summary>
    public static CoverPairPlan? Build(int coverCopies, int contentCopies, out string? error)
    {
        error = null;
        if (coverCopies < 1 || contentCopies < 1)
        {
            error = "封皮份数和内容份数都必须大于 0。";
            return null;
        }
        if (coverCopies < contentCopies)
        {
            error = $"封皮份数（{coverCopies}）不能小于内容份数（{contentCopies}）。";
            return null;
        }

        var extra = coverCopies - contentCopies;
        var steps = new List<CoverPairStep>();
        void Add(CoverFileRole role, int copies)
        {
            if (steps.Count > 0 && steps[^1].Role == role)
                steps[^1] = steps[^1] with { Copies = steps[^1].Copies + copies };
            else
                steps.Add(new CoverPairStep(role, copies));
        }

        if (extra > 0) Add(CoverFileRole.Cover, extra);
        for (var i = 0; i < contentCopies; i++)
        {
            Add(CoverFileRole.Cover, 1);
            Add(CoverFileRole.Content, 1);
        }
        return new CoverPairPlan(coverCopies, contentCopies, extra, steps);
    }
}

/// <summary>用户可编辑的封面/内容输出顺序模板（保存在 settings.json；不是每种规则写死一个分支）。</summary>
public sealed class CoverSequenceTemplate
{
    public string Id { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string Pattern { get; set; } = string.Empty;
}

/// <summary>
/// 封面/内容输出顺序模板解析器。用「皮」或「封」/C 表示 1 份封皮（同一文档第 1 页 / 两个文件的封皮文件），
/// 「内」或 N 表示 1 份内容（其余页 / 内容文件）；
/// 可用 皮3 / 皮×3 表示重复，也可用 (皮皮内皮)×3 表示分组重复。
/// 份数直接由模板统计，编译成现有 CoverPairStep[]（相邻同角色合并为一个 PrintOut 步骤）。
/// </summary>
public static class CoverSequenceParser
{
    public const int MaxCopiesPerRole = 999;
    private const int MaxUnits = MaxCopiesPerRole * 2;

    public static CoverPairPlan? Parse(string? pattern, out string? error)
    {
        error = null;
        if (string.IsNullOrWhiteSpace(pattern))
        {
            error = "顺序模板不能为空；用「皮」或「C」表示 1 份封皮、「内」或「N」表示 1 份内容。";
            return null;
        }

        var text = Normalize(pattern);
        var roles = new List<CoverFileRole>();
        var pos = 0;
        try
        {
            ParseSequence(text, ref pos, roles, 0, insideGroup: false);
            SkipIgnorable(text, ref pos);
            if (pos < text.Length)
                throw new SequenceFormatException($"顺序模板第 {pos + 1} 个字符「{text[pos]}」无法识别；用「皮/封/C」表示封皮、「内/N」表示内容。");
        }
        catch (SequenceFormatException ex)
        {
            error = ex.Message;
            return null;
        }

        var coverCopies = roles.Count(r => r == CoverFileRole.Cover);
        var contentCopies = roles.Count(r => r == CoverFileRole.Content);
        if (coverCopies < 1)
        {
            error = "顺序模板至少需要 1 份封皮（皮/封/C）。";
            return null;
        }
        if (contentCopies < 1)
        {
            error = "顺序模板至少需要 1 份内容（内/N）。";
            return null;
        }
        if (coverCopies > MaxCopiesPerRole)
        {
            error = $"封皮份数（{coverCopies}）超过上限 {MaxCopiesPerRole}。";
            return null;
        }
        if (contentCopies > MaxCopiesPerRole)
        {
            error = $"内容份数（{contentCopies}）超过上限 {MaxCopiesPerRole}。";
            return null;
        }

        var steps = new List<CoverPairStep>();
        foreach (var role in roles)
        {
            if (steps.Count > 0 && steps[^1].Role == role)
                steps[^1] = steps[^1] with { Copies = steps[^1].Copies + 1 };
            else
                steps.Add(new CoverPairStep(role, 1));
        }
        return new CoverPairPlan(coverCopies, contentCopies, 0, steps);
    }

    /// <summary>例：皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1。</summary>
    public static string DescribeSteps(IEnumerable<CoverPairStep> steps) =>
        string.Join(" → ", steps.Select(s => $"{(s.Role == CoverFileRole.Cover ? "皮" : "内")}×{s.Copies}"));

    /// <summary>
    /// 根据已送出的封皮/内容份数，计算还差哪些步骤（只能跳过从计划开头开始的完整步骤）。
    /// 返回的 plan 的 CoverCopies/ContentCopies 是剩余份数；全部送完时 Steps 为空。数量不是完整前缀时返回 null。
    /// </summary>
    public static CoverPairPlan? RemoveSentPrefix(CoverPairPlan plan, int coverSent, int contentSent, out string? error)
    {
        error = null;
        if (coverSent < 0 || contentSent < 0 || coverSent > plan.CoverCopies || contentSent > plan.ContentCopies)
        {
            error = "已发送份数超出了原顺序计划。";
            return null;
        }
        var coverLeft = coverSent;
        var contentLeft = contentSent;
        var remaining = new List<CoverPairStep>();
        var started = false;
        foreach (var step in plan.Steps)
        {
            if (started)
            {
                remaining.Add(step);
                continue;
            }
            if (step.Role == CoverFileRole.Cover)
            {
                if (coverLeft >= step.Copies) { coverLeft -= step.Copies; continue; }
                if (coverLeft != 0) { error = "已发送份数停在某个步骤中间，无法安全推算剩余顺序。"; return null; }
            }
            else
            {
                if (contentLeft >= step.Copies) { contentLeft -= step.Copies; continue; }
                if (contentLeft != 0) { error = "已发送份数停在某个步骤中间，无法安全推算剩余顺序。"; return null; }
            }
            started = true;
            remaining.Add(step);
        }
        if (coverLeft != 0 || contentLeft != 0)
        {
            error = "已发送份数不是从计划开头开始的完整步骤，无法安全推算剩余顺序。";
            return null;
        }
        return new CoverPairPlan(plan.CoverCopies - coverSent, plan.ContentCopies - contentSent, 0, remaining);
    }

    private static string Normalize(string pattern)
    {
        var chars = pattern.ToCharArray();
        for (var i = 0; i < chars.Length; i++)
        {
            chars[i] = chars[i] switch
            {
                '（' => '(',
                '）' => ')',
                '＊' => '*',
                'ｘ' => 'x',
                'Ｘ' => 'X',
                >= '０' and <= '９' => (char)('0' + (chars[i] - '０')),
                _ => chars[i],
            };
        }
        return new string(chars);
    }

    private static void ParseSequence(string text, ref int pos, List<CoverFileRole> output, int depth, bool insideGroup)
    {
        while (true)
        {
            SkipIgnorable(text, ref pos);
            if (pos >= text.Length)
            {
                if (insideGroup) throw new SequenceFormatException("顺序模板的括号未闭合（缺少「)」）。");
                return;
            }

            var ch = text[pos];
            if (ch == ')')
            {
                if (!insideGroup) throw new SequenceFormatException("顺序模板有多余的右括号「)」。");
                pos++;
                return;
            }
            if (ch == '(')
            {
                if (depth >= 16) throw new SequenceFormatException("顺序模板的括号嵌套过深。");
                pos++;
                var inner = new List<CoverFileRole>();
                ParseSequence(text, ref pos, inner, depth + 1, insideGroup: true);
                var groupTimes = ReadMultiplier(text, ref pos);
                Append(output, inner, groupTimes, "括号内");
                continue;
            }
            if (TryRole(ch, out var role))
            {
                pos++;
                var times = ReadMultiplier(text, ref pos);
                Append(output, new[] { role }, times, "角色");
                continue;
            }
            throw new SequenceFormatException($"顺序模板第 {pos + 1} 个字符「{ch}」无法识别；用「皮/封/C」表示封皮、「内/N」表示内容。");
        }
    }

    private static int ReadMultiplier(string text, ref int pos)
    {
        SkipIgnorable(text, ref pos);
        if (pos >= text.Length) return 1;
        var ch = text[pos];
        if (ch is '×' or '*' or 'x' or 'X')
        {
            pos++;
            SkipIgnorable(text, ref pos);
            if (pos >= text.Length || !char.IsAsciiDigit(text[pos]))
                throw new SequenceFormatException("「×」后面需要写重复次数，例如 皮×3 或 (皮皮内皮)×3。");
            return ReadCount(text, ref pos);
        }
        if (char.IsAsciiDigit(ch)) return ReadCount(text, ref pos);
        return 1;
    }

    private static int ReadCount(string text, ref int pos)
    {
        long value = 0;
        while (pos < text.Length && char.IsAsciiDigit(text[pos]))
        {
            value = value * 10 + (text[pos] - '0');
            pos++;
            if (value > MaxCopiesPerRole)
                throw new SequenceFormatException($"重复次数不能超过 {MaxCopiesPerRole}。");
        }
        if (value < 1)
            throw new SequenceFormatException($"重复次数必须是 1–{MaxCopiesPerRole} 的整数。");
        return (int)value;
    }

    private static void Append(List<CoverFileRole> output, IReadOnlyList<CoverFileRole> items, int times, string what)
    {
        if (items.Count == 0)
            throw new SequenceFormatException($"{what}不能为空。");
        if (times < 1 || times > MaxCopiesPerRole)
            throw new SequenceFormatException($"重复次数必须是 1–{MaxCopiesPerRole} 的整数。");
        if ((long)output.Count + (long)items.Count * times > MaxUnits)
            throw new SequenceFormatException($"顺序模板展开后过长；封皮、内容各最多 {MaxCopiesPerRole} 份。");
        for (var i = 0; i < times; i++)
            for (var j = 0; j < items.Count; j++)
                output.Add(items[j]);
    }

    private static bool TryRole(char ch, out CoverFileRole role)
    {
        switch (ch)
        {
            case '皮':
            case '封':
            case 'C':
            case 'c':
                role = CoverFileRole.Cover;
                return true;
            case '内':
            case 'N':
            case 'n':
                role = CoverFileRole.Content;
                return true;
            default:
                role = default;
                return false;
        }
    }

    private static void SkipIgnorable(string text, ref int pos)
    {
        while (pos < text.Length && IsIgnorable(text[pos])) pos++;
    }

    private static bool IsIgnorable(char ch) =>
        char.IsWhiteSpace(ch) || ch is ',' or '，' or '、' or ';' or '；';

    private sealed class SequenceFormatException : Exception
    {
        public SequenceFormatException(string message) : base(message) { }
    }
}

public sealed record CoverFilePair(string CoverPath, string ContentPath, string Basis);

/// <summary>
/// 双文件角色识别：文件名带「封皮」「报验」「报审」「封面」或 cover 的认作封皮；
/// 带「内容」「正文」「内文」或 content/body 的可作反推；都识别不出时按列表顺序（第 1 个封皮）。
/// 用户可点「互换」覆盖自动结果。
/// </summary>
public static class CoverFilePairer
{
    private static readonly string[] CoverKeywords = { "封皮", "报验", "报审", "封面", "cover" };
    private static readonly string[] ContentKeywords = { "内容", "正文", "内文", "content", "body" };

    public static bool IsCoverFileName(string path) =>
        ContainsAny(Path.GetFileNameWithoutExtension(path ?? string.Empty), CoverKeywords);

    public static bool IsContentFileName(string path) =>
        ContainsAny(Path.GetFileNameWithoutExtension(path ?? string.Empty), ContentKeywords);

    public static CoverFilePair? Pair(string firstPath, string secondPath, bool swapped = false)
    {
        if (string.IsNullOrWhiteSpace(firstPath) || string.IsNullOrWhiteSpace(secondPath) ||
            string.Equals(firstPath, secondPath, StringComparison.OrdinalIgnoreCase))
            return null;

        var c0 = IsCoverFileName(firstPath);
        var c1 = IsCoverFileName(secondPath);
        var n0 = IsContentFileName(firstPath);
        var n1 = IsContentFileName(secondPath);

        bool coverIsFirst;
        string basis;
        if (c0 != c1)
        {
            coverIsFirst = c0;
            basis = "按文件名识别";
        }
        else if (n0 != n1)
        {
            coverIsFirst = !n0;
            basis = "按文件名识别";
        }
        else
        {
            coverIsFirst = true;
            basis = "按列表顺序";
        }
        if (swapped)
        {
            coverIsFirst = !coverIsFirst;
            basis = "已手动互换";
        }
        return new CoverFilePair(
            coverIsFirst ? firstPath : secondPath,
            coverIsFirst ? secondPath : firstPath,
            basis);
    }

    /// <summary>
    /// 批量配对：优先按「去掉封皮/内容关键词后的共同文件名」配对（如 项目A-封皮/项目A-内容）；
    /// 无任何关键词时按列表相邻两两配对；有等量关键词时按封皮列表与内容列表顺序配对。
    /// swapped=true 会把每对角色整体反转（现有「互换」仅供单对，批量默认 false）。
    /// </summary>
    public static IReadOnlyList<CoverFilePair>? PairMany(IReadOnlyList<string> paths, bool swapped, out string? error)
    {
        error = null;
        if (paths is null || paths.Count == 0 || paths.Count % 2 != 0)
        {
            error = "批量配对需要偶数个 Word 文档（至少 1 对封皮 + 内容）。";
            return null;
        }
        if (paths.Any(p => string.IsNullOrWhiteSpace(p)))
        {
            error = "列表里有空路径，无法配对。";
            return null;
        }
        if (paths.Select(p => p.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).Count() != paths.Count)
        {
            error = "列表里有重复文件，无法配对。";
            return null;
        }

        var half = paths.Count / 2;
        var roles = new int[paths.Count];
        for (var i = 0; i < paths.Count; i++)
        {
            var cover = IsCoverFileName(paths[i]);
            var content = IsContentFileName(paths[i]);
            roles[i] = cover && !content ? 1 : content && !cover ? 2 : 0;
        }
        var coverCount = roles.Count(r => r == 1);
        var contentCount = roles.Count(r => r == 2);

        var result = new List<CoverFilePair>();
        if (coverCount == 0 && contentCount == 0)
        {
            for (var i = 0; i < paths.Count; i += 2)
            {
                var pair = Pair(paths[i], paths[i + 1], swapped);
                if (pair is null) { error = "无法按列表顺序配对相邻文件。"; return null; }
                result.Add(pair);
            }
            return result;
        }
        if (coverCount != half || contentCount != half)
        {
            error = $"无法批量配对：识别出封皮 {coverCount} 个、内容 {contentCount} 个（共 {paths.Count} 个）。请把文件命名为“项目名-封皮.docx / 项目名-内容.docx”并保持数量相等，或分批打印。";
            return null;
        }

        var keys = paths.Select(FileBaseKey).ToArray();
        var groupsUsable = keys.All(k => k.Length > 0);
        if (groupsUsable)
        {
            foreach (var group in paths.Select((p, i) => (Path: p, Index: i, Key: keys[i])).GroupBy(x => x.Key, StringComparer.OrdinalIgnoreCase))
            {
                var covers = group.Where(x => roles[x.Index] == 1).OrderBy(x => x.Index).ToList();
                var contents = group.Where(x => roles[x.Index] == 2).OrderBy(x => x.Index).ToList();
                if (covers.Count != contents.Count) { groupsUsable = false; break; }
            }
        }
        if (groupsUsable)
        {
            var byKey = paths.Select((p, i) => (Path: p, Index: i, Key: keys[i], Role: roles[i])).ToList();
            foreach (var group in byKey.GroupBy(x => x.Key, StringComparer.OrdinalIgnoreCase))
            {
                var covers = group.Where(x => x.Role == 1).OrderBy(x => x.Index).ToList();
                var contents = group.Where(x => x.Role == 2).OrderBy(x => x.Index).ToList();
                for (var j = 0; j < covers.Count; j++)
                {
                    var coverPath = covers[j].Path;
                    var contentPath = contents[j].Path;
                    result.Add(swapped
                        ? new CoverFilePair(contentPath, coverPath, "批量按前缀配对（已互换）")
                        : new CoverFilePair(coverPath, contentPath, "批量按前缀配对"));
                }
            }
            // 按封皮在列表里的出现顺序输出，保持用户拖入顺序可预期。
            var order = paths.Select((p, i) => (p, i)).ToDictionary(x => x.p, x => x.i, StringComparer.OrdinalIgnoreCase);
            return result.OrderBy(p => order[p.CoverPath]).ToList();
        }

        var orderedCovers = paths.Where((p, i) => roles[i] == 1).ToList();
        var orderedContents = paths.Where((p, i) => roles[i] == 2).ToList();
        for (var i = 0; i < orderedCovers.Count; i++)
        {
            result.Add(swapped
                ? new CoverFilePair(orderedContents[i], orderedCovers[i], "批量按顺序配对（已互换）")
                : new CoverFilePair(orderedCovers[i], orderedContents[i], "批量按顺序配对"));
        }
        return result;
    }

    private static string FileBaseKey(string path)
    {
        var name = Path.GetFileNameWithoutExtension(path ?? string.Empty);
        foreach (var key in CoverKeywords.Concat(ContentKeywords).OrderByDescending(k => k.Length))
            name = name.Replace(key, string.Empty, StringComparison.OrdinalIgnoreCase);
        return new string(name.Where(char.IsLetterOrDigit).ToArray());
    }

    private static bool ContainsAny(string text, string[] keys) =>
        keys.Any(k => text.Contains(k, StringComparison.OrdinalIgnoreCase));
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

/// <summary>
/// 一个文件本次的完整打印计划。PhysicalPages 仅用于提示实际出纸页数。
/// PaceBetweenSegments=true：日常模式设置了间隔，每段是一份/一个作业，送印后要等队列再等待间隔。
/// </summary>
public sealed record PrintPlan(IReadOnlyList<PrintSegment> Segments, int? PhysicalPages, bool PaceBetweenSegments = false);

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
        => Build(rule, totalPages, defaultCopies, defaultPages, intervalSec: 0, perCopyJobs: false, out error);

    /// <summary>
    /// 完整重载。intervalSec &gt; 0（仅日常模式）：展开为每份 × 每个连续页范围的独立作业（Copies=1），
    /// 引擎送印每个作业后等队列清空并等待间隔。perCopyJobs=true（PDF 工具不支持 copies 参数）时即使间隔为 0
    /// 也按每份一个作业展开；多段不连续页范围同样按“每份内按页顺序”展开，保证多份时的顺序是每份完整重复。
    /// </summary>
    public static PrintPlan? Build(PrintRule? rule, int totalPages, int defaultCopies, string? defaultPages,
        int intervalSec, bool perCopyJobs, out string? error)
    {
        error = null;
        if (rule is { Mode: PrintMode.PageGroupedCover }) return BuildPageGrouped(rule, totalPages, out error);
        if (rule is { SplitCover: true }) return BuildCover(rule, totalPages, out error);

        if (defaultCopies < 1)
        {
            error = "份数必须大于 0。";
            return null;
        }
        if (intervalSec < 0)
        {
            error = "间隔秒数不能为负数。";
            return null;
        }

        var ranges = ParsePageRanges(defaultPages, totalPages, out error);
        if (ranges is null) return null;

        var paced = intervalSec > 0;
        var expand = paced || perCopyJobs || ranges.Count > 1;
        int? physical = ranges.Count == 1 && ranges[0].Kind == PageRangeKind.All && totalPages > 0 ? defaultCopies * totalPages : null;
        if (!expand)
            return new PrintPlan(new[] { new PrintSegment(ranges[0], defaultCopies) }, physical);

        // 每份内按页码范围顺序送印；多份时完整重复每一份，而不是把所有份数堆在某一个范围上。
        var segments = new List<PrintSegment>(defaultCopies * ranges.Count);
        for (var copy = 0; copy < defaultCopies; copy++)
            foreach (var range in ranges)
                segments.Add(new PrintSegment(range, 1));
        return new PrintPlan(segments, physical, paced);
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

    /// <summary>
    /// 解析日常模式的指定页：""=全部；支持单页 "3"、连续 "2-5"、逗号组合 "1,3,5-7"（兼容全角逗号/波浪线/破折号与空格）。
    /// 结果按页码升序、去重并合并重叠/相邻范围。totalPages=0 表示页数未知（只做语法校验）。
    /// </summary>
    public static IReadOnlyList<PageRange>? ParsePageRanges(string? pages, int totalPages, out string? error, string unit = "页")
    {
        error = null;
        var original = (pages ?? string.Empty).Trim();
        if (original.Length == 0) return new[] { PageRange.All };

        var normalized = original
            .Replace('，', ',').Replace('、', ',').Replace('；', ',').Replace(';', ',')
            .Replace('～', '-').Replace('~', '-').Replace('－', '-').Replace('–', '-').Replace('—', '-').Replace('−', '-')
            .Replace(" ", string.Empty).Replace("\t", string.Empty).Replace("\u3000", string.Empty);

        var parsed = new List<PageRange>();
        foreach (var token in normalized.Split(','))
        {
            if (token.Length == 0)
            {
                error = InvalidRange(original, unit);
                return null;
            }
            var dash = token.IndexOf('-');
            int from, to;
            if (dash < 0)
            {
                if (!int.TryParse(token, out from)) { error = InvalidRange(original, unit); return null; }
                to = from;
            }
            else
            {
                if (token.IndexOf('-', dash + 1) >= 0 ||
                    !int.TryParse(token[..dash], out from) || !int.TryParse(token[(dash + 1)..], out to))
                {
                    error = InvalidRange(original, unit);
                    return null;
                }
            }
            if (from < 1 || to < from)
            {
                error = unit == "页"
                    ? $"页码范围格式无效：{original}（页码从 1 开始，且 2-5 不能写成 5-2）"
                    : $"工作表范围格式无效：{original}（工作表编号从 1 开始，且 2-5 不能写成 5-2）";
                return null;
            }
            if (totalPages > 0 && to > totalPages)
            {
                error = unit == "页"
                    ? $"页码范围超出文档页数（共 {totalPages} 页）：{original}"
                    : $"工作表范围超出工作簿（共 {totalPages} 个工作表）：{original}";
                return null;
            }
            parsed.Add(PageRange.Exact(from, to));
        }

        // 排序、合并重叠或相邻范围（1,3,5-7 保持三段；1-3,4-5 合并为 1-5）。
        parsed.Sort((a, b) => a.From != b.From ? a.From.CompareTo(b.From) : a.To.CompareTo(b.To));
        var merged = new List<PageRange>();
        foreach (var r in parsed)
        {
            if (merged.Count > 0 && r.From <= merged[^1].To + 1)
            {
                var last = merged[^1];
                if (r.To > last.To) merged[^1] = PageRange.Exact(last.From, r.To);
            }
            else merged.Add(r);
        }
        return merged;
    }

    private static string InvalidRange(string original, string unit) =>
        unit == "页"
            ? $"页码范围格式无效：{original}（请使用 3、2-5、1,3,5-7 这样的写法）"
            : $"工作表范围格式无效：{original}（请使用 3、2-5、1,3,5-7 这样的写法）";
}
