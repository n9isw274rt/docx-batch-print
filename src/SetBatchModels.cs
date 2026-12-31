namespace DocxPrint;

/// <summary>批量成套：如何把扫描到的文件划成一套。</summary>
public enum SetBatchGrouping
{
    PerSubfolder,
    SingleFolder,
}

/// <summary>批量成套：一个项位接受的文件类型。</summary>
public enum SetSlotKind
{
    Word,
    Pdf,
    Spreadsheet,
    Any,
}

/// <summary>批量成套：一个项位命中多个候选文件时怎么处理。</summary>
public enum SetSlotMultiMatch
{
    Confirm,
    All,
    First,
}

/// <summary>方案里的一个顺序项位。Role 仅用于显示；IncludePattern/ExcludePattern 是文件名通配符。</summary>
public sealed record SetSlotRule(
    string Role,
    SetSlotKind Kind,
    string IncludePattern,
    string ExcludePattern,
    SetSlotMultiMatch MultiMatch,
    bool Required,
    string Range);

/// <summary>可保存、可导出导入的成套方案（只存规则，不存源路径、文件清单或打印机）。</summary>
public sealed record SetScheme(
    string Name,
    SetBatchGrouping Grouping,
    int DefaultCopies,
    IReadOnlyList<SetSlotRule> Slots);

/// <summary>预检草稿里的一套（一个子文件夹或整个文件夹）；可人工勾选、调序、改范围和套数。</summary>
public sealed class SetBatchGroupDraft
{
    /// <summary>生成/重新生成该套组时使用的规则方案；为空时回退到草稿方案。自由清单里各套组可来自不同方案。</summary>
    public SetScheme? Scheme { get; set; }
    public string Name { get; set; } = string.Empty;
    public string Directory { get; set; } = string.Empty;
    public int Copies { get; set; }
    public List<SetBatchItemDraft> Items { get; } = new();
    public List<SetBatchUnusedFile> Unused { get; } = new();
    public List<string> Notices { get; } = new();
    public List<string> Errors { get; } = new();
}

/// <summary>预检草稿里的一个可打印项；Included 由规则初选并可人工切换。</summary>
public sealed class SetBatchItemDraft
{
    /// <summary>规则/手工顺序的稳定排序值：打勾只决定是否打印，不打乱“Word→PDF→Excel”等项位顺序。</summary>
    public int SortOrder { get; set; }
    public int SlotIndex { get; set; } = -1;
    public string SlotRole { get; set; } = string.Empty;
    public bool Required { get; set; }
    public string Path { get; set; } = string.Empty;
    public PrintFileKind Kind { get; set; }
    public bool Included { get; set; }
    public string Range { get; set; } = string.Empty;
    public bool PendingDecision { get; set; }
    public bool Manual { get; set; }

    public string FileName => System.IO.Path.GetFileName(Path);
}

/// <summary>扫描到但本组不打印的文件及原因；预览里可见，可手动加入。</summary>
public sealed record SetBatchUnusedFile(string Path, PrintFileKind Kind, string Reason)
{
    public string FileName => System.IO.Path.GetFileName(Path);
}

/// <summary>一次预检生成的完整草稿。</summary>
public sealed class SetBatchDraft
{
    public string RootDirectory { get; set; } = string.Empty;
    public SetScheme Scheme { get; set; } = new(string.Empty, SetBatchGrouping.PerSubfolder, 1, Array.Empty<SetSlotRule>());
    public List<SetBatchGroupDraft> Groups { get; } = new();
    public List<SetBatchUnusedFile> RootUnused { get; } = new();
    public List<string> Notices { get; } = new();
}

/// <summary>校验或预检提示；GroupIndex/ItemIndex 为 -1 表示不指向具体组/项。</summary>
public sealed record SetBatchIssue(int GroupIndex, int ItemIndex, bool IsError, string Message);

/// <summary>确认后的一个套组：名称/来源目录 + 复用现有单组成套计划。</summary>
public sealed record SetBatchGroup(string Name, string Directory, SetPrintPlan Plan);

/// <summary>确认后的批量成套计划：按组顺序依次执行，每组内部复用 SetPrintPlan 的套→项顺序。</summary>
public sealed record SetBatchPlan(IReadOnlyList<SetBatchGroup> Groups)
{
    public int TotalGroups => Groups.Count;
    public int TotalOccurrences => Groups.Sum(g => g.Plan.TotalOccurrences);
}

/// <summary>批量成套界面用的枚举显示文字（顺序与枚举一一对应）。</summary>
public static class SetBatchDisplay
{
    public static readonly string[] GroupingTexts = { "每个子文件夹一套", "整个文件夹一套" };
    public static readonly string[] SlotKindTexts = { "Word", "PDF", "Excel", "任意" };
    public static readonly string[] MultiMatchTexts = { "人工确认", "全部命中", "仅第一个" };

    public static string KindText(PrintFileKind kind) => kind switch
    {
        PrintFileKind.Pdf => "PDF",
        PrintFileKind.Spreadsheet => "Excel",
        _ => "Word",
    };

    public static string GroupingText(SetBatchGrouping grouping) => GroupingTexts[(int)grouping];
    public static string SlotKindText(SetSlotKind kind) => SlotKindTexts[(int)kind];
    public static string MultiMatchText(SetSlotMultiMatch multi) => MultiMatchTexts[(int)multi];

    public static bool KindMatches(SetSlotKind slotKind, PrintFileKind fileKind) => slotKind switch
    {
        SetSlotKind.Word => fileKind == PrintFileKind.Word,
        SetSlotKind.Pdf => fileKind == PrintFileKind.Pdf,
        SetSlotKind.Spreadsheet => fileKind == PrintFileKind.Spreadsheet,
        _ => true,
    };
}
