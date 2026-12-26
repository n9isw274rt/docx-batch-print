namespace DocxPrint;

/// <summary>成套打印：列表中的每个文件是一套里的一个顺序项，可各自指定打印范围。</summary>
public sealed record SetPrintItem(int Index, string Path, PrintFileKind Kind, string Pages, string Scope);

/// <summary>成套打印中的一次实际送印：第几套、该套第几项、共几项。</summary>
public sealed record SetPrintOccurrence(int SetNumber, int ItemNumber, int ItemCount, SetPrintItem Item);

public sealed record SetPrintPlan(IReadOnlyList<SetPrintItem> Items, int Copies)
{
    public int TotalOccurrences => Items.Count * Copies;

    public IEnumerable<SetPrintOccurrence> EnumerateOccurrences()
    {
        for (var set = 1; set <= Copies; set++)
        {
            for (var i = 0; i < Items.Count; i++)
                yield return new SetPrintOccurrence(set, i + 1, Items.Count, Items[i]);
        }
    }
}

/// <summary>
/// 成套打印的纯逻辑：校验每项范围并按“套 → 项”展开顺序。
/// Word/PDF 的范围按打印页，Excel 的范围按工作表序号；留空=该项全部。
/// </summary>
public static class SetPrintPlanBuilder
{
    public const int MaxCopies = 999;

    public static string NormalizeRange(string? range) => (range ?? string.Empty).Trim();

    public static bool ValidateItem(string path, string? range, out string? error)
    {
        error = null;
        if (!PrintFileKinds.TryGetKind(path, out var kind))
        {
            error = $"{Path.GetFileName(path)}：不支持的文件类型（仅支持 Word、Excel 表格和 PDF）";
            return false;
        }
        var pages = NormalizeRange(range);
        var unit = kind == PrintFileKind.Spreadsheet ? "工作表" : "页";
        if (PrintPlanBuilder.ParsePageRanges(pages, 0, out var rangeError, unit) is null)
        {
            error = $"{Path.GetFileName(path)}：{rangeError}";
            return false;
        }
        return true;
    }

    /// <summary>列表/提示用的短说明：Word/PDF 是页，Excel 是工作表。</summary>
    public static string DescribeScope(string path, string? range)
    {
        var pages = NormalizeRange(range);
        if (!PrintFileKinds.TryGetKind(path, out var kind)) return pages.Length == 0 ? "全部" : pages;
        return kind == PrintFileKind.Spreadsheet
            ? (pages.Length == 0 ? "全部工作表" : $"工作表 {pages}")
            : (pages.Length == 0 ? "全部页" : $"页 {pages}");
    }

    public static SetPrintPlan? Build(IReadOnlyList<string> paths, IReadOnlyList<string>? ranges, int copies, out string? error)
    {
        error = null;
        if (paths is null || paths.Count == 0)
        {
            error = "成套打印至少需要 1 个文件。";
            return null;
        }
        if (copies < 1 || copies > MaxCopies)
        {
            error = $"整套份数必须在 1–{MaxCopies} 之间。";
            return null;
        }
        if (ranges is not null && ranges.Count != paths.Count)
        {
            error = "每项的打印范围数量与文件数量不一致。";
            return null;
        }

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var items = new List<SetPrintItem>(paths.Count);
        for (var i = 0; i < paths.Count; i++)
        {
            var path = paths[i];
            if (string.IsNullOrWhiteSpace(path))
            {
                error = $"第 {i + 1} 项为空。";
                return null;
            }
            if (!seen.Add(path))
            {
                error = $"列表中有重复文件：{Path.GetFileName(path)}";
                return null;
            }
            if (!PrintFileKinds.TryGetKind(path, out var kind))
            {
                error = $"{Path.GetFileName(path)}：不支持的文件类型（仅支持 Word、Excel 表格和 PDF）";
                return null;
            }
            var pages = NormalizeRange(ranges is null ? null : ranges[i]);
            var unit = kind == PrintFileKind.Spreadsheet ? "工作表" : "页";
            if (PrintPlanBuilder.ParsePageRanges(pages, 0, out var rangeError, unit) is null)
            {
                error = $"{Path.GetFileName(path)}：{rangeError}";
                return null;
            }
            items.Add(new SetPrintItem(i, path, kind, pages, DescribeScope(path, pages)));
        }
        return new SetPrintPlan(items, copies);
    }
}
