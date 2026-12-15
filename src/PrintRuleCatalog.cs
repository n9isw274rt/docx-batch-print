namespace DocxPrint;

/// <summary>规则的一个参数：标签、单位、范围、默认值。界面按这个生成数字框。</summary>
public sealed record RuleField(string Key, string Label, string Unit, int Min, int Max, int Default);

/// <summary>规则求值结果：引擎规则（null=日常整份）、日常份数、摘要、校验错误。</summary>
public sealed record RuleApplyResult(PrintRule? Rule, int Copies, string Summary, string? Error);

/// <summary>
/// 一条打印规则的定义。以后加规则：加一个定义（字段 + 校验/摘要 + 可选的页数说明），
/// 主界面方案下拉和参数弹窗会自动适配。真正新的分页算法还需要扩展 PrintPlanBuilder/PrintRule。
/// </summary>
public sealed class PrintRuleDefinition
{
    public required string Id { get; init; }
    public required string Name { get; init; }
    public required IReadOnlyList<RuleField> Fields { get; init; }
    public required Func<IReadOnlyDictionary<string, int>, string> Hint { get; init; }
    public required Func<IReadOnlyDictionary<string, int>, RuleApplyResult> Apply { get; init; }

    /// <summary>完成提示里的实际出纸页数说明；日常整份可不提供。</summary>
    public Func<IReadOnlyDictionary<string, int>, int, string?>? PlanNote { get; init; }

    public Dictionary<string, int> Normalize(IReadOnlyDictionary<string, int>? values)
    {
        var result = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var field in Fields)
        {
            var raw = values is not null && values.TryGetValue(field.Key, out var v) ? v : field.Default;
            result[field.Key] = Math.Clamp(raw, field.Min, field.Max);
        }
        return result;
    }

    public RuleApplyResult ApplyValues(IReadOnlyDictionary<string, int>? values) => Apply(Normalize(values));

    public string FormatHint(IReadOnlyDictionary<string, int>? values) => Hint(Normalize(values));
}

public static class PrintRuleCatalog
{
    public const string DailyId = "daily";
    public const string CoverId = "cover";
    public const string PageGroupedId = "page-grouped";

    public static readonly IReadOnlyList<PrintRuleDefinition> All = new[]
    {
        Daily(),
        Cover(),
        PageGrouped(),
    };

    public static PrintRuleDefinition? Find(string? id) =>
        All.FirstOrDefault(d => d.Id.Equals(id, StringComparison.OrdinalIgnoreCase));

    public static string RuleIdForLegacyMode(int mode) => mode switch
    {
        1 => CoverId,
        2 => PageGroupedId,
        _ => DailyId,
    };

    public static int LegacyModeForRule(string ruleId) => ruleId switch
    {
        CoverId => 1,
        PageGroupedId => 2,
        _ => 0,
    };

    private static PrintRuleDefinition Daily() => new()
    {
        Id = DailyId,
        Name = "日常打印",
        Fields = new[] { new RuleField("copies", "份数", "份", 1, 999, 1) },
        Hint = _ => "整份文档按当前份数打印。",
        Apply = v =>
        {
            var copies = v["copies"];
            return new RuleApplyResult(null, copies, $"份数 {copies} 份", null);
        },
    };

    private static PrintRuleDefinition Cover() => new()
    {
        Id = CoverId,
        Name = "封面/内容分打",
        Fields = new[]
        {
            new RuleField("coverCopies", "封皮", "份", 1, 999, 4),
            new RuleField("contentCopies", "内容", "份", 1, 999, 3),
        },
        Hint = _ => "第 1 页按封皮，其余按内容；请使用单面打印。",
        Apply = v =>
        {
            var p = v["coverCopies"];
            var n = v["contentCopies"];
            var summary = $"封皮 {p} 份 + 内容 {n} 份";
            if (p < n)
                return new RuleApplyResult(null, 1, summary, $"封皮份数（{p}）不能小于内容份数（{n}）。");
            return new RuleApplyResult(PrintRule.Cover(p, n), 1, summary, null);
        },
        PlanNote = (v, pages) =>
        {
            var p = v["coverCopies"];
            var n = v["contentCopies"];
            if (pages < 2) return null;
            return $"封皮 {p} + 内容 {n}×{pages - 1} = {p + n * (pages - 1)} 页";
        },
    };

    private static PrintRuleDefinition PageGrouped() => new()
    {
        Id = PageGroupedId,
        Name = "封皮按页分打",
        Fields = new[]
        {
            new RuleField("coverPages", "封皮页数", "页", 1, 999, 3),
            new RuleField("coverCopies", "封皮每页", "份", 1, 999, 4),
            new RuleField("contentCopies", "内容", "份", 1, 999, 1),
        },
        Hint = v => $"前 {v["coverPages"]} 页为封皮，每页按页分组；其余为内容；请使用单面打印。",
        Apply = v =>
        {
            var k = v["coverPages"];
            var p = v["coverCopies"];
            var n = v["contentCopies"];
            return new RuleApplyResult(PrintRule.PageGrouped(k, p, n), 1,
                $"封皮 {k} 页 × {p} 份 + 内容 {n} 份", null);
        },
        PlanNote = (v, pages) =>
        {
            var k = v["coverPages"];
            var p = v["coverCopies"];
            var n = v["contentCopies"];
            if (pages <= k) return null;
            return $"封皮 {p}×{k} + 内容 {n}×{pages - k} = {p * k + n * (pages - k)} 页";
        },
    };
}
