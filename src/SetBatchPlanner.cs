namespace DocxPrint;

/// <summary>
/// 批量成套的纯逻辑：校验方案、扫描目录并按分组/项位规则生成可编辑草稿，
/// 再把草稿校验、冻结为 SetBatchPlan。不访问 WinForms、COM、打印队列。
/// </summary>
public static class SetBatchPlanner
{
    public const string DefaultSchemeName = "华锦签证";
    public const int MaxSlots = 20;
    public const int MaxNameLength = 80;
    public const int MaxRoleLength = 40;
    public const int MaxPatternLength = 200;

    public static string NormalizePattern(string? value) => (value ?? string.Empty).Trim();
    public static string NormalizeRange(string? value) => SetPrintPlanBuilder.NormalizeRange(value);

    /// <summary>通用起始方案（只是可编辑的数据，不含任何具体项目的文件名）。</summary>
    public static SetScheme CreateStarterScheme()
    {
        return new SetScheme(
            "通用成套",
            SetBatchGrouping.PerSubfolder,
            1,
            new[]
            {
                new SetSlotRule("Word 文档", SetSlotKind.Word, "", "*j114*", SetSlotMultiMatch.Confirm, true, ""),
                new SetSlotRule("PDF 文档", SetSlotKind.Pdf, "", "", SetSlotMultiMatch.All, true, ""),
                new SetSlotRule("Excel 表格", SetSlotKind.Spreadsheet, "", "", SetSlotMultiMatch.Confirm, true, "1"),
            });
    }

    /// <summary>
    /// 内置默认规则「华锦签证」：选文件夹后直接生成清单用（Word 排除 *j114* → PDF 全部文件全部页 → Excel 默认第 1 张工作表）。
    /// 每种类型只有一个文件时自动勾选；有多个候选时不猜，全部标为待选择；缺少某类型不报错。
    /// </summary>
    public static SetScheme CreateAutoScheme()
    {
        return new SetScheme(
            DefaultSchemeName,
            SetBatchGrouping.PerSubfolder,
            1,
            new[]
            {
                new SetSlotRule("Word 文档", SetSlotKind.Word, "", "*j114*", SetSlotMultiMatch.Confirm, false, ""),
                new SetSlotRule("PDF 文档", SetSlotKind.Pdf, "", "", SetSlotMultiMatch.All, false, ""),
                new SetSlotRule("Excel 表格", SetSlotKind.Spreadsheet, "", "", SetSlotMultiMatch.Confirm, false, "1"),
            });
    }

    /// <summary>把主窗口当前列表包成一组草稿（成套工作台“当前列表”来源）；范围/套数仍可在工作台里改。</summary>
    public static SetBatchDraft? CreateManualDraft(IReadOnlyList<string>? paths, IReadOnlyList<string>? ranges, int copies, out string? error)
    {
        error = null;
        if (paths is null || paths.Count == 0)
        {
            error = "当前列表没有文件；可以先添加文件，或切换到“按文件夹生成”。";
            return null;
        }
        if (ranges is not null && ranges.Count != paths.Count)
        {
            error = "当前列表的范围数量与文件数量不一致。";
            return null;
        }
        if (copies < 1 || copies > SetPrintPlanBuilder.MaxCopies)
        {
            error = $"套数必须在 1–{SetPrintPlanBuilder.MaxCopies} 之间。";
            return null;
        }
        var draft = new SetBatchDraft
        {
            RootDirectory = string.Empty,
            Scheme = CreateAutoScheme(),
        };
        var group = new SetBatchGroupDraft
        {
            Scheme = draft.Scheme,
            Name = "当前清单",
            Directory = string.Empty,
            Copies = copies,
        };
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < paths.Count; i++)
        {
            var path = paths[i];
            if (string.IsNullOrWhiteSpace(path) || !PrintFileKinds.TryGetKind(path, out var kind))
            {
                error = $"第 {i + 1} 个文件为空或类型不支持。";
                return null;
            }
            var full = Path.GetFullPath(path);
            if (!seen.Add(full))
            {
                error = $"列表中有重复文件：{Path.GetFileName(path)}";
                return null;
            }
            var range = SetPrintPlanBuilder.NormalizeRange(ranges is null ? null : ranges[i]);
            if (!SetPrintPlanBuilder.ValidateItem(full, range, out var rangeError))
            {
                error = rangeError;
                return null;
            }
            group.Items.Add(new SetBatchItemDraft
            {
                SortOrder = i,
                SlotIndex = -1,
                SlotRole = string.Empty,
                Required = false,
                Path = full,
                Kind = kind,
                Included = true,
                Range = range,
                Manual = true,
                PendingDecision = false,
            });
        }
        draft.Groups.Add(group);
        return draft;
    }

    /// <summary>把“打勾的项按相对顺序放前面，未勾选/待选择的项放后面”，便于一组一张清单展示。</summary>
    /// <summary>按稳定顺序显示：打勾的项按各自 SortOrder 排在前面，未勾选/待选择的排后面；打印顺序只看 SortOrder。</summary>
    public static void NormalizeItemOrder(SetBatchGroupDraft group)
    {
        var ordered = group.Items.OrderBy(item => item.SortOrder)
            .OrderByDescending(item => item.Included).ToList();
        group.Items.Clear();
        group.Items.AddRange(ordered);
    }

    /// <summary>某一项位的人工确认已做出：清除该位全部候选的“待确认”标记（勾选或全部不打印都算已确认）。</summary>
    public static int ResolveSlotPending(SetBatchGroupDraft group, int slotIndex)
    {
        var count = 0;
        foreach (var item in group.Items)
        {
            if (item.SlotIndex != slotIndex || !item.PendingDecision) continue;
            item.PendingDecision = false;
            count++;
        }
        return count;
    }

    /// <summary>“全部不打印这些候选”：清除本组全部待确认标记；未选中的可选类型不再阻塞。</summary>
    public static int ResolveAllPendingAsExcluded(SetBatchGroupDraft group)
    {
        var count = 0;
        foreach (var item in group.Items)
        {
            if (!item.PendingDecision) continue;
            item.PendingDecision = false;
            count++;
        }
        return count;
    }

    /// <summary>把某一项的范围应用到整批中同类型的所有项（范围字符串先规范化）。返回应用数量。</summary>
    public static int ApplyRangeToKind(SetBatchDraft draft, PrintFileKind kind, string? range)
    {
        var normalized = NormalizeRange(range);
        var count = 0;
        foreach (var group in draft.Groups)
        {
            foreach (var item in group.Items)
            {
                if (item.Kind != kind) continue;
                item.Range = normalized;
                count++;
            }
        }
        return count;
    }

    public static bool ValidateScheme(SetScheme? scheme, out string? error)
    {
        error = null;
        if (scheme is null)
        {
            error = "方案为空。";
            return false;
        }
        var name = (scheme.Name ?? string.Empty).Trim();
        if (name.Length == 0)
        {
            error = "方案名称不能为空。";
            return false;
        }
        if (name.Length > MaxNameLength)
        {
            error = $"方案名称不能超过 {MaxNameLength} 个字符。";
            return false;
        }
        if (!Enum.IsDefined(scheme.Grouping))
        {
            error = "分组方式无效。";
            return false;
        }
        if (scheme.DefaultCopies < 1 || scheme.DefaultCopies > SetPrintPlanBuilder.MaxCopies)
        {
            error = $"默认套数必须在 1–{SetPrintPlanBuilder.MaxCopies} 之间。";
            return false;
        }
        if (scheme.Slots is null || scheme.Slots.Count == 0)
        {
            error = "方案至少要有一个项位。";
            return false;
        }
        if (scheme.Slots.Count > MaxSlots)
        {
            error = $"方案最多支持 {MaxSlots} 个项位。";
            return false;
        }
        for (var i = 0; i < scheme.Slots.Count; i++)
        {
            var slot = scheme.Slots[i];
            if (slot is null)
            {
                error = $"第 {i + 1} 个项位为空。";
                return false;
            }
            var role = (slot.Role ?? string.Empty).Trim();
            if (role.Length == 0)
            {
                error = $"第 {i + 1} 个项位缺少名称。";
                return false;
            }
            if (role.Length > MaxRoleLength)
            {
                error = $"第 {i + 1} 个项位的名称不能超过 {MaxRoleLength} 个字符。";
                return false;
            }
            if (!Enum.IsDefined(slot.Kind))
            {
                error = $"项位「{role}」的类型无效。";
                return false;
            }
            if (!Enum.IsDefined(slot.MultiMatch))
            {
                error = $"项位「{role}」的多命中策略无效。";
                return false;
            }
            if (NormalizePattern(slot.IncludePattern).Length > MaxPatternLength ||
                NormalizePattern(slot.ExcludePattern).Length > MaxPatternLength)
            {
                error = $"项位「{role}」的通配符不能超过 {MaxPatternLength} 个字符。";
                return false;
            }
            var probe = slot.Kind switch
            {
                SetSlotKind.Pdf => "probe.pdf",
                SetSlotKind.Spreadsheet => "probe.xlsx",
                _ => "probe.docx",
            };
            if (!SetPrintPlanBuilder.ValidateItem(probe, NormalizeRange(slot.Range), out var rangeError))
            {
                error = $"项位「{role}」的默认范围无效：{rangeError}";
                return false;
            }
        }
        return true;
    }

    public static SetScheme NormalizeScheme(SetScheme scheme)
    {
        IReadOnlyList<SetSlotRule> slots = scheme.Slots is null
            ? Array.Empty<SetSlotRule>()
            : scheme.Slots.Select(slot => new SetSlotRule(
                (slot.Role ?? string.Empty).Trim(),
                slot.Kind,
                NormalizePattern(slot.IncludePattern),
                NormalizePattern(slot.ExcludePattern),
                slot.MultiMatch,
                slot.Required,
                NormalizeRange(slot.Range))).ToList();
        return new SetScheme((scheme.Name ?? string.Empty).Trim(), scheme.Grouping, scheme.DefaultCopies, slots);
    }

    /// <summary>文件名通配符匹配（* 任意串、? 单个字符；忽略大小写，整串匹配）。</summary>
    public static bool WildcardMatch(string? pattern, string? text)
    {
        var p = (pattern ?? string.Empty).Trim();
        var t = text ?? string.Empty;
        if (p.Length == 0 || p == "*") return true;
        var pi = 0;
        var ti = 0;
        var star = -1;
        var backtrack = 0;
        while (ti < t.Length)
        {
            if (pi < p.Length && (p[pi] == '?' || char.ToUpperInvariant(p[pi]) == char.ToUpperInvariant(t[ti])))
            {
                pi++;
                ti++;
            }
            else if (pi < p.Length && p[pi] == '*')
            {
                star = pi++;
                backtrack = ti;
            }
            else if (star >= 0)
            {
                pi = star + 1;
                ti = ++backtrack;
            }
            else
            {
                return false;
            }
        }
        while (pi < p.Length && p[pi] == '*') pi++;
        return pi == p.Length;
    }

    /// <summary>按自然顺序比较文件名/目录名（数字按数值，2 在 10 前；其余忽略大小写）。</summary>
    public static int CompareNatural(string? a, string? b)
    {
        a ??= string.Empty;
        b ??= string.Empty;
        var i = 0;
        var j = 0;
        while (i < a.Length && j < b.Length)
        {
            if (char.IsDigit(a[i]) && char.IsDigit(b[j]))
            {
                var si = i;
                var sj = j;
                while (i < a.Length && char.IsDigit(a[i])) i++;
                while (j < b.Length && char.IsDigit(b[j])) j++;
                var na = a.AsSpan(si, i - si).TrimStart('0');
                var nb = b.AsSpan(sj, j - sj).TrimStart('0');
                if (na.Length != nb.Length) return na.Length.CompareTo(nb.Length);
                var cmp = na.SequenceCompareTo(nb);
                if (cmp != 0) return cmp;
                if (i - si != j - sj) return (i - si).CompareTo(j - sj);
                continue;
            }
            var ca = char.ToUpperInvariant(a[i]);
            var cb = char.ToUpperInvariant(b[j]);
            if (ca != cb) return ca.CompareTo(cb);
            i++;
            j++;
        }
        return (a.Length - i).CompareTo(b.Length - j);
    }

    public static SetBatchDraft Scan(string rootDirectory, SetScheme scheme)
    {
        if (!ValidateScheme(scheme, out var schemeError))
            throw new ArgumentException(schemeError ?? "方案无效。", nameof(scheme));
        var normalized = NormalizeScheme(scheme);
        var root = Path.GetFullPath(rootDirectory);
        if (!Directory.Exists(root))
            throw new ArgumentException($"源文件夹不存在：{root}", nameof(rootDirectory));

        var draft = new SetBatchDraft { RootDirectory = root, Scheme = normalized };
        try
        {
            if (normalized.Grouping == SetBatchGrouping.SingleFolder)
            {
                var info = new DirectoryInfo(root);
                var groupName = string.IsNullOrWhiteSpace(info.Name) ? root : info.Name;
                var group = new SetBatchGroupDraft { Name = groupName, Directory = root, Copies = normalized.DefaultCopies };
                group.Scheme = normalized;
                List<(string Path, PrintFileKind Kind)> files;
                try { files = EnumerateSupported(root); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    group.Errors.Add($"无法读取文件夹：{ex.Message}");
                    files = new List<(string, PrintFileKind)>();
                }
                FillGroup(group, files, normalized);
                draft.Groups.Add(group);
            }
            else
            {
                string[] dirs;
                List<(string Path, PrintFileKind Kind)> rootFiles;
                try
                {
                    dirs = Directory.GetDirectories(root);
                    rootFiles = EnumerateSupported(root);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    throw new InvalidOperationException($"无法读取源文件夹：{ex.Message}", ex);
                }
                Array.Sort(dirs, (x, y) => CompareNatural(Path.GetFileName(x), Path.GetFileName(y)));
                foreach (var dir in dirs)
                {
                    var group = new SetBatchGroupDraft
                    {
                        Scheme = normalized,
                        Name = Path.GetFileName(dir),
                        Directory = dir,
                        Copies = normalized.DefaultCopies,
                    };
                    List<(string Path, PrintFileKind Kind)> files;
                    try { files = EnumerateSupported(dir); }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                    {
                        group.Errors.Add($"无法读取文件夹：{ex.Message}");
                        files = new List<(string, PrintFileKind)>();
                    }
                    FillGroup(group, files, normalized);
                    draft.Groups.Add(group);
                }
                foreach (var (path, kind) in rootFiles)
                    draft.RootUnused.Add(new SetBatchUnusedFile(path, kind, "位于根目录，未归入任何子文件夹"));
                if (dirs.Length == 0)
                    draft.Notices.Add("源文件夹下没有子文件夹；请选择“整个文件夹一套”或换一个父文件夹。");
                if (draft.RootUnused.Count > 0)
                    draft.Notices.Add($"源文件夹根目录下有 {draft.RootUnused.Count} 个文件未归入任何套组，不会打印（见“根目录未采用文件”）。");
            }
        }
        catch (InvalidOperationException)
        {
            throw;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new InvalidOperationException($"扫描源文件夹失败：{ex.Message}", ex);
        }
        return draft;
    }

    private static List<(string Path, PrintFileKind Kind)> EnumerateSupported(string dir)
    {
        var files = new List<(string Path, PrintFileKind Kind)>();
        foreach (var file in Directory.EnumerateFiles(dir, "*", SearchOption.TopDirectoryOnly))
        {
            var name = Path.GetFileName(file);
            if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
            if (!PrintFileKinds.TryGetKind(file, out var kind)) continue;
            files.Add((Path.GetFullPath(file), kind));
        }
        files.Sort((x, y) => CompareNatural(Path.GetFileName(x.Path), Path.GetFileName(y.Path)));
        return files;
    }

    private static void FillGroup(SetBatchGroupDraft group, List<(string Path, PrintFileKind Kind)> files, SetScheme scheme)
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var reasons = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var nextSortOrder = 0;
        for (var slotIndex = 0; slotIndex < scheme.Slots.Count; slotIndex++)
        {
            var slot = scheme.Slots[slotIndex];
            var role = slot.Role;
            var matches = new List<(string Path, PrintFileKind Kind)>();
            foreach (var file in files)
            {
                var name = Path.GetFileName(file.Path);
                if (used.Contains(file.Path) || !SetBatchDisplay.KindMatches(slot.Kind, file.Kind)) continue;
                if (slot.ExcludePattern.Length > 0 && WildcardMatch(slot.ExcludePattern, name))
                {
                    used.Add(file.Path);
                    reasons[file.Path] = $"被项位「{role}」的排除规则排除";
                    continue;
                }
                if (slot.IncludePattern.Length > 0 && !WildcardMatch(slot.IncludePattern, name)) continue;
                matches.Add(file);
            }
            if (matches.Count == 0)
            {
                var patternText = slot.IncludePattern.Length == 0 ? "不限文件名" : $"文件名匹配 {slot.IncludePattern}";
                if (slot.Required)
                    group.Errors.Add($"必需项位「{role}」没有匹配到文件（{SetBatchDisplay.SlotKindText(slot.Kind)}，{patternText}）。");
                else
                    group.Notices.Add($"可选项位「{role}」没有匹配到文件，已跳过。");
                continue;
            }

            var candidates = matches;
            var confirmMultiple = slot.MultiMatch == SetSlotMultiMatch.Confirm && candidates.Count > 1;
            if (slot.MultiMatch == SetSlotMultiMatch.First && candidates.Count > 1)
            {
                for (var k = 1; k < candidates.Count; k++)
                {
                    used.Add(candidates[k].Path);
                    reasons[candidates[k].Path] = $"项位「{role}」有 {candidates.Count} 个候选，按规则只取第一个";
                }
                candidates = candidates.Take(1).ToList();
                group.Notices.Add($"项位「{role}」有 {matches.Count} 个候选，按规则只取第一个：{Path.GetFileName(candidates[0].Path)}。");
            }
            else if (confirmMultiple)
            {
                group.Notices.Add($"项位「{role}」有 {candidates.Count} 个候选，请在右侧勾选要打印的文件（不勾选=不打印）。");
            }

            foreach (var candidate in candidates)
            {
                used.Add(candidate.Path);
                group.Items.Add(new SetBatchItemDraft
                {
                    SortOrder = nextSortOrder++,
                    SlotIndex = slotIndex,
                    SlotRole = role,
                    Required = slot.Required,
                    Path = candidate.Path,
                    Kind = candidate.Kind,
                    Included = !confirmMultiple,
                    PendingDecision = confirmMultiple,
                    Range = slot.Range,
                });
            }
        }

        var hasKindSlot = new Dictionary<PrintFileKind, bool>
        {
            [PrintFileKind.Word] = scheme.Slots.Any(s => s.Kind is SetSlotKind.Word or SetSlotKind.Any),
            [PrintFileKind.Pdf] = scheme.Slots.Any(s => s.Kind is SetSlotKind.Pdf or SetSlotKind.Any),
            [PrintFileKind.Spreadsheet] = scheme.Slots.Any(s => s.Kind is SetSlotKind.Spreadsheet or SetSlotKind.Any),
        };
        foreach (var file in files)
        {
            if (used.Contains(file.Path))
            {
                if (reasons.TryGetValue(file.Path, out var reason))
                    group.Unused.Add(new SetBatchUnusedFile(file.Path, file.Kind, reason));
                continue;
            }
            var why = hasKindSlot[file.Kind]
                ? "未匹配任何项位的包含规则"
                : $"没有对应 {SetBatchDisplay.KindText(file.Kind)} 的项位";
            group.Unused.Add(new SetBatchUnusedFile(file.Path, file.Kind, why));
        }
    }

    public static IReadOnlyList<SetBatchIssue> ValidateGroup(SetBatchDraft draft, int groupIndex,
        Func<string, bool>? fileExists = null)
    {
        fileExists ??= File.Exists;
        var issues = new List<SetBatchIssue>();
        if (groupIndex < 0 || groupIndex >= draft.Groups.Count) return issues;
        var group = draft.Groups[groupIndex];
        var scheme = group.Scheme ?? draft.Scheme;
        foreach (var error in group.Errors)
            issues.Add(new SetBatchIssue(groupIndex, -1, true, error));
        if (group.Copies < 1 || group.Copies > SetPrintPlanBuilder.MaxCopies)
            issues.Add(new SetBatchIssue(groupIndex, -1, true, $"套数必须在 1–{SetPrintPlanBuilder.MaxCopies} 之间。"));

        var included = new List<(SetBatchItemDraft Item, int Index)>();
        for (var i = 0; i < group.Items.Count; i++)
        {
            var item = group.Items[i];
            if (!item.Included) continue;
            included.Add((item, i));
            if (item.PendingDecision)
                issues.Add(new SetBatchIssue(groupIndex, i, true, $"{item.FileName}：候选文件尚未确认。"));
            if (!SetPrintPlanBuilder.ValidateItem(item.Path, item.Range, out var rangeError))
                issues.Add(new SetBatchIssue(groupIndex, i, true, rangeError ?? "打印范围无效。"));
            if (!fileExists(item.Path))
                issues.Add(new SetBatchIssue(groupIndex, i, true, $"{item.FileName}：文件不存在。"));
        }
        if (included.Count == 0)
            issues.Add(new SetBatchIssue(groupIndex, -1, true, "该组没有要打印的文件。"));

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (item, index) in included)
        {
            if (!seen.Add(item.Path))
                issues.Add(new SetBatchIssue(groupIndex, index, true, $"{item.FileName}：本组中重复选择。"));
        }

        for (var slotIndex = 0; slotIndex < scheme.Slots.Count; slotIndex++)
        {
            var slot = scheme.Slots[slotIndex];
            var slotItems = group.Items.Where(item => item.SlotIndex == slotIndex).ToList();
            var selected = slotItems.Count(item => item.Included);
            var pending = slotItems.Count(item => item.PendingDecision);
            if (pending > 0)
            {
                if (selected == 0)
                    issues.Add(new SetBatchIssue(groupIndex, -1, true,
                        $"本组有 {pending} 个「{slot.Role}」候选尚未选择：请在下方勾选要打印的文件；都不需要可点“全部不打印”。"));
                continue;
            }
            if (selected == 0 && slot.Required && slotItems.Count > 0)
                issues.Add(new SetBatchIssue(groupIndex, -1, true,
                    $"必需项「{slot.Role}」未选择任何文件，请在下方勾选要打印的文件。"));
        }
        return issues;
    }

    public static IReadOnlyList<SetBatchIssue> ValidateDraft(SetBatchDraft draft,
        Func<string, bool>? fileExists = null)
    {
        var issues = new List<SetBatchIssue>();
        for (var i = 0; i < draft.Groups.Count; i++)
            issues.AddRange(ValidateGroup(draft, i, fileExists));
        return issues;
    }

    public static SetBatchPlan? BuildPlan(SetBatchDraft draft, out string? error,
        Func<string, bool>? fileExists = null)
    {
        error = null;
        if (draft.Groups.Count == 0)
        {
            error = draft.Notices.Count > 0 ? draft.Notices[0] : "没有可打印的套组。";
            return null;
        }
        var issues = ValidateDraft(draft, fileExists);
        var errors = issues.Where(i => i.IsError).ToList();
        if (errors.Count > 0)
        {
            var lines = errors.Take(8).Select(i =>
                i.GroupIndex >= 0 && i.GroupIndex < draft.Groups.Count
                    ? $"第 {i.GroupIndex + 1} 组「{draft.Groups[i.GroupIndex].Name}」：{i.Message}"
                    : i.Message).ToList();
            if (errors.Count > 8) lines.Add($"……另有 {errors.Count - 8} 个错误");
            error = string.Join(Environment.NewLine, lines);
            return null;
        }

        var groups = new List<SetBatchGroup>(draft.Groups.Count);
        for (var i = 0; i < draft.Groups.Count; i++)
        {
            var group = draft.Groups[i];
            var included = group.Items.Where(item => item.Included).OrderBy(item => item.SortOrder).ToList();
            var paths = included.Select(item => item.Path).ToList();
            var ranges = included.Select(item => NormalizeRange(item.Range)).ToList();
            var plan = SetPrintPlanBuilder.Build(paths, ranges, group.Copies, out var groupError);
            if (plan is null)
            {
                error = $"第 {i + 1} 组「{group.Name}」：{groupError}";
                return null;
            }
            groups.Add(new SetBatchGroup(group.Name, group.Directory, plan));
        }
        return new SetBatchPlan(groups);
    }
}
