using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class SetBatchPlannerTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "docxprint-batch-" + Guid.NewGuid().ToString("N"));

    public SetBatchPlannerTests() => Directory.CreateDirectory(_root);

    public void Dispose()
    {
        try { Directory.Delete(_root, recursive: true); } catch { }
    }

    private string Touch(params string[] parts)
    {
        var path = Path.Combine(new[] { _root }.Concat(parts).ToArray());
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, "x");
        return path;
    }

    private static SetScheme Scheme(SetBatchGrouping grouping, int copies, params SetSlotRule[] slots) =>
        new("测试方案", grouping, copies, slots);

    private static SetSlotRule Slot(string role, SetSlotKind kind, string include = "", string exclude = "",
        SetSlotMultiMatch multi = SetSlotMultiMatch.Confirm, bool required = true, string range = "") =>
        new(role, kind, include, exclude, multi, required, range);

    [Fact]
    public void Scan_PerSubfolder_GroupsInNaturalOrderAndBuildsSetOrder()
    {
        Touch("套7", "42718-DQ-007.docx");
        Touch("套7", "007.PDF");
        Touch("套7", "预算7.xlsx");
        Touch("套10", "42718-DQ-010.docx");
        Touch("套10", "联络单.PDF");
        Touch("套10", "预算10.xlsx");
        Touch("套2", "42718-DQ-002.docx");
        Touch("套2", "联络单.PDF");
        Touch("套2", "预算2.xlsx");

        var scheme = Scheme(SetBatchGrouping.PerSubfolder, 2,
            Slot("主单", SetSlotKind.Word, "*DQ-*"),
            Slot("联络单", SetSlotKind.Pdf, "*.PDF", required: false),
            Slot("预算", SetSlotKind.Spreadsheet, "", range: "1"));
        var draft = SetBatchPlanner.Scan(_root, scheme);

        Assert.Equal(new[] { "套2", "套7", "套10" }, draft.Groups.Select(g => g.Name));
        Assert.All(draft.Groups, g => Assert.Equal(2, g.Copies));
        var first = draft.Groups[0];
        Assert.Equal(new[] { "42718-DQ-002.docx", "联络单.PDF", "预算2.xlsx" }, first.Items.Select(i => i.FileName));
        Assert.All(first.Items, i => Assert.True(i.Included));
        Assert.Equal(new[] { PrintFileKind.Word, PrintFileKind.Pdf, PrintFileKind.Spreadsheet }, first.Items.Select(i => i.Kind));
        Assert.Equal("", first.Items[0].Range);
        Assert.Equal("", first.Items[1].Range);
        Assert.Equal("1", first.Items[2].Range);
        Assert.DoesNotContain(SetBatchPlanner.ValidateDraft(draft), i => i.IsError);

        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.NotNull(plan);
        Assert.Equal(3, plan!.TotalGroups);
        Assert.Equal(18, plan.TotalOccurrences);
        Assert.Equal(new[] { "套2", "套7", "套10" }, plan.Groups.Select(g => g.Name));
        Assert.Equal(2, plan.Groups[0].Plan.Copies);
        Assert.Equal(new[] { "全部页", "全部页", "工作表 1" }, plan.Groups[0].Plan.Items.Select(i => i.Scope));
    }

    [Fact]
    public void StarterScheme_RequiresAllThreeSlotsAndFlagsMultipleWordCandidates()
    {
        Touch("组1", "主单.docx");
        Touch("组1", "附件说明.docx");
        Touch("组1", "联络单.pdf");
        Touch("组1", "预算.xlsx");
        var draft = SetBatchPlanner.Scan(_root, SetBatchPlanner.CreateStarterScheme());
        var group = Assert.Single(draft.Groups);
        var words = group.Items.Where(i => i.Kind == PrintFileKind.Word).ToList();
        Assert.Equal(2, words.Count);
        Assert.All(words, w => { Assert.False(w.Included); Assert.True(w.PendingDecision); });
        Assert.Contains(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError && i.Message.Contains("Word 文档"));
        Assert.Null(SetBatchPlanner.BuildPlan(draft, out _));

        words[0].Included = true;
        words[0].PendingDecision = false;
        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.Equal(new[] { "主单.docx", "联络单.pdf", "预算.xlsx" },
            plan!.Groups[0].Plan.Items.Select(i => Path.GetFileName(i.Path)));
        Assert.Equal("工作表 1", plan.Groups[0].Plan.Items[2].Scope);
    }

    [Fact]
    public void DefaultSchemes_ExcludeJ114Word_SoSetStaysThreeItems()
    {
        Touch("071", "42718-E-STCC-QZSQ-DQ-024.docx");
        Touch("071", "42718-2030-SSEC02-DW14-j114-071现场变更拆除电伴热增补材料事宜.docx");
        Touch("071", "071.PDF");
        Touch("071", "签证预算E-DQ-024.xlsx");

        foreach (var scheme in new[] { SetBatchPlanner.CreateAutoScheme(), SetBatchPlanner.CreateStarterScheme() })
        {
            var draft = SetBatchPlanner.Scan(_root, scheme);
            var group = Assert.Single(draft.Groups);
            Assert.Equal(3, group.Items.Count);
            Assert.Equal(3, group.Items.Count(i => i.Included));
            Assert.Equal(new[] { "42718-E-STCC-QZSQ-DQ-024.docx", "071.PDF", "签证预算E-DQ-024.xlsx" },
                group.Items.Select(i => i.FileName));
            var unused = Assert.Single(group.Unused);
            Assert.Contains("j114", unused.FileName);
            Assert.Contains("排除规则排除", unused.Reason);
            Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);
            var plan = SetBatchPlanner.BuildPlan(draft, out var error);
            Assert.Null(error);
            Assert.Equal(3, plan!.Groups[0].Plan.Items.Count);
            Assert.Equal(new[] { "42718-E-STCC-QZSQ-DQ-024.docx", "071.PDF", "签证预算E-DQ-024.xlsx" },
                plan.Groups[0].Plan.Items.Select(i => Path.GetFileName(i.Path)));
        }
        Assert.Equal("*j114*", SetBatchPlanner.CreateAutoScheme().Slots[0].ExcludePattern);
    }

    [Fact]
    public void DefaultRule_IsNamedHuajin_AndIncludesAllPdfsInNaturalOrder()
    {
        Touch("032", "42718-X-STCC-QZSQ-DQ-025.docx");
        Touch("032", "42718-2030-SSEC02SSEC-J114-032 跨接线事宜.PDF");
        Touch("032", "42718-2030-SSEC02SSEC-J114-032 附件图纸.pdf");
        Touch("032", "签证预算X-DQ-025.xlsx");

        var auto = SetBatchPlanner.CreateAutoScheme();
        Assert.Equal("华锦签证", auto.Name);
        Assert.Equal("华锦签证", SetBatchPlanner.DefaultSchemeName);
        Assert.Equal(SetSlotMultiMatch.All, auto.Slots[1].MultiMatch);
        Assert.Equal("1", auto.Slots[2].Range);
        Assert.Equal(SetSlotMultiMatch.All, SetBatchPlanner.CreateStarterScheme().Slots[1].MultiMatch);

        var draft = SetBatchPlanner.Scan(_root, auto);
        var group = Assert.Single(draft.Groups);
        Assert.Equal("华锦签证", draft.Scheme.Name);
        Assert.Same(draft.Scheme, group.Scheme);
        Assert.NotNull(group.Scheme);
        Assert.Equal(new[]
        {
            "42718-X-STCC-QZSQ-DQ-025.docx",
            "42718-2030-SSEC02SSEC-J114-032 跨接线事宜.PDF",
            "42718-2030-SSEC02SSEC-J114-032 附件图纸.pdf",
            "签证预算X-DQ-025.xlsx",
        }, group.Items.Select(i => i.FileName));
        Assert.All(group.Items, i => Assert.True(i.Included));
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);
        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.Equal(4, plan!.Groups[0].Plan.Items.Count);
        Assert.Equal(new[]
        {
            "42718-X-STCC-QZSQ-DQ-025.docx",
            "42718-2030-SSEC02SSEC-J114-032 跨接线事宜.PDF",
            "42718-2030-SSEC02SSEC-J114-032 附件图纸.pdf",
            "签证预算X-DQ-025.xlsx",
        }, plan.Groups[0].Plan.Items.Select(i => Path.GetFileName(i.Path)));
        Assert.Equal("工作表 1", plan.Groups[0].Plan.Items[3].Scope);
    }

    [Fact]
    public void Scan_ExtraWordDoesNotMatchPattern_ShowsAsUnusedAndDoesNotPrint()
    {
        Touch("071", "42718-E-STCC-QZSQ-DQ-024.docx");
        Touch("071", "42718-2030-SSEC02-DW14-J114-071现场变更拆除电伴热增补材料事宜.docx");
        Touch("071", "071.PDF");
        Touch("071", "签证预算E-DQ-024.xlsx");
        var scheme = Scheme(SetBatchGrouping.PerSubfolder, 2,
            Slot("现场签证申请单", SetSlotKind.Word, "*DQ-*"),
            Slot("工程联络单", SetSlotKind.Pdf, "*", required: false),
            Slot("签证预算", SetSlotKind.Spreadsheet, "*", range: "1"));
        var draft = SetBatchPlanner.Scan(_root, scheme);
        var group = Assert.Single(draft.Groups);

        Assert.Equal(new[] { "42718-E-STCC-QZSQ-DQ-024.docx", "071.PDF", "签证预算E-DQ-024.xlsx" },
            group.Items.Select(i => i.FileName));
        var unused = Assert.Single(group.Unused);
        Assert.Equal("42718-2030-SSEC02-DW14-J114-071现场变更拆除电伴热增补材料事宜.docx", unused.FileName);
        Assert.Contains("未匹配任何项位", unused.Reason);

        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.Equal(new[] { "42718-E-STCC-QZSQ-DQ-024.docx", "071.PDF", "签证预算E-DQ-024.xlsx" },
            plan!.Groups[0].Plan.Items.Select(i => Path.GetFileName(i.Path)));
        Assert.Equal(6, plan.TotalOccurrences);
    }

    [Fact]
    public void Scan_MultipleCandidatesConfirm_RequiresExplicitSelectionForRequiredSlot()
    {
        Touch("组1", "主单.docx");
        Touch("组1", "附件A.PDF");
        Touch("组1", "附件B.PDF");
        Touch("组1", "预算.xlsx");
        var scheme = Scheme(SetBatchGrouping.PerSubfolder, 1,
            Slot("主单", SetSlotKind.Word, "*"),
            Slot("联络单", SetSlotKind.Pdf, "*", required: true),
            Slot("预算", SetSlotKind.Spreadsheet, "*", range: "1"));
        var draft = SetBatchPlanner.Scan(_root, scheme);
        var group = Assert.Single(draft.Groups);

        var pdfs = group.Items.Where(i => i.Kind == PrintFileKind.Pdf).ToList();
        Assert.Equal(2, pdfs.Count);
        Assert.All(pdfs, p => { Assert.False(p.Included); Assert.True(p.PendingDecision); });
        Assert.Contains(group.Notices, n => n.Contains("有 2 个候选"));
        var issues = SetBatchPlanner.ValidateGroup(draft, 0);
        Assert.Contains(issues, i => i.IsError && i.Message.Contains("「联络单」候选尚未选择"));
        Assert.Null(SetBatchPlanner.BuildPlan(draft, out var error));
        Assert.Contains("联络单", error);

        pdfs[1].Included = true;
        pdfs[1].PendingDecision = false;
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);
        var plan = SetBatchPlanner.BuildPlan(draft, out var planError);
        Assert.Null(planError);
        Assert.Equal(new[] { "主单.docx", "附件B.PDF", "预算.xlsx" },
            plan!.Groups[0].Plan.Items.Select(i => Path.GetFileName(i.Path)));
    }

    [Fact]
    public void Scan_OptionalMultiCandidate_BlocksUntilCheckedOrExplicitlyIgnored()
    {
        Touch("组1", "主单.docx");
        Touch("组1", "附件A.PDF");
        Touch("组1", "附件B.PDF");
        var scheme = Scheme(SetBatchGrouping.PerSubfolder, 1,
            Slot("主单", SetSlotKind.Word, "*"),
            Slot("联络单", SetSlotKind.Pdf, "*", required: false));
        var draft = SetBatchPlanner.Scan(_root, scheme);
        var issues = SetBatchPlanner.ValidateGroup(draft, 0);
        Assert.Contains(issues, i => i.IsError && i.Message.Contains("「联络单」候选尚未选择"));
        Assert.Null(SetBatchPlanner.BuildPlan(draft, out _));

        var group = draft.Groups[0];
        Assert.Equal(2, SetBatchPlanner.ResolveAllPendingAsExcluded(group));
        Assert.All(group.Items.Where(i => i.Kind == PrintFileKind.Pdf), p => Assert.False(p.PendingDecision));
        issues = SetBatchPlanner.ValidateGroup(draft, 0);
        Assert.DoesNotContain(issues, i => i.IsError);
        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.Equal(new[] { "主单.docx" }, plan!.Groups[0].Plan.Items.Select(i => Path.GetFileName(i.Path)));
    }

    [Fact]
    public void AutoScheme_ScansFolderWithoutSavedScheme_AndOnlyMultipleSameTypeNeedsChoice()
    {
        Touch("组1", "42718-DQ-001.docx");
        Touch("组1", "001.PDF");
        Touch("组1", "预算1.xlsx");
        Touch("组2", "42718-DQ-002.docx");
        Touch("组2", "现场变更002.docx");
        Touch("组2", "002.PDF");
        Touch("组2", "预算2.xlsx");
        Touch("组3", "单PDF.pdf");
        var draft = SetBatchPlanner.Scan(_root, SetBatchPlanner.CreateAutoScheme());

        Assert.Equal(new[] { "组1", "组2", "组3" }, draft.Groups.Select(g => g.Name));
        var g1 = draft.Groups[0];
        Assert.Equal(new[] { "42718-DQ-001.docx", "001.PDF", "预算1.xlsx" }, g1.Items.Select(i => i.FileName));
        Assert.All(g1.Items, i => Assert.True(i.Included));
        Assert.Equal("1", g1.Items[2].Range);
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);

        var g2 = draft.Groups[1];
        var words = g2.Items.Where(i => i.Kind == PrintFileKind.Word).ToList();
        Assert.Equal(2, words.Count);
        Assert.All(words, w => { Assert.False(w.Included); Assert.True(w.PendingDecision); });
        Assert.Contains(SetBatchPlanner.ValidateGroup(draft, 1), i => i.IsError && i.Message.Contains("「Word 文档」候选尚未选择"));
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 2), i => i.IsError);
        Assert.Equal(new[] { "单PDF.pdf" }, draft.Groups[2].Items.Select(i => i.FileName));

        Assert.Equal(2, SetBatchPlanner.ResolveSlotPending(g2, words[0].SlotIndex));
        words[0].Included = true;
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 1), i => i.IsError);
        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.Equal(3, plan!.TotalGroups);
        Assert.Equal(new[] { "42718-DQ-002.docx", "002.PDF", "预算2.xlsx" },
            plan.Groups[1].Plan.Items.Select(i => Path.GetFileName(i.Path)));
    }

    [Fact]
    public void CreateManualDraft_OneGroup_AndBulkRangeAndNormalizeWork()
    {
        var a = Touch("手工", "a.docx");
        var b = Touch("手工", "b.xlsx");
        var c = Touch("手工", "c.pdf");
        var draft = SetBatchPlanner.CreateManualDraft(new[] { a, b, c }, new[] { "", "1", "" }, 2, out var error);
        Assert.Null(error);
        Assert.NotNull(draft);
        var group = Assert.Single(draft!.Groups);
        Assert.Equal("当前清单", group.Name);
        Assert.Equal(2, group.Copies);
        Assert.Equal(new[] { a, b, c }, group.Items.Select(i => i.Path));
        Assert.All(group.Items, i => Assert.True(i.Included));
        Assert.Equal("1", group.Items[1].Range);
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);

        // 加一个 Excel 文件并打乱顺序，Normalize 把打勾的放前面
        var d = Touch("手工", "d.xlsx");
        group.Items.Insert(0, new SetBatchItemDraft { Path = d, Kind = PrintFileKind.Spreadsheet, Included = false, Range = "1", Manual = true, SlotIndex = -1 });
        SetBatchPlanner.NormalizeItemOrder(group);
        Assert.Equal(new[] { a, b, c, d }, group.Items.Select(i => i.Path));
        Assert.False(group.Items[^1].Included);

        Assert.Equal(2, SetBatchPlanner.ApplyRangeToKind(draft, PrintFileKind.Spreadsheet, " 2,4 "));
        Assert.All(group.Items.Where(i => i.Kind == PrintFileKind.Spreadsheet), i => Assert.Equal("2,4", i.Range));
        Assert.Equal("", group.Items.Single(i => i.Kind == PrintFileKind.Word).Range);
        Assert.Null(SetBatchPlanner.CreateManualDraft(Array.Empty<string>(), null, 1, out var emptyError));
        Assert.NotNull(emptyError);
        Assert.Null(SetBatchPlanner.CreateManualDraft(new[] { a }, null, 0, out _));
        Assert.Null(SetBatchPlanner.CreateManualDraft(new[] { a, a }, null, 1, out _));
        Assert.Null(SetBatchPlanner.CreateManualDraft(new[] { a }, new[] { "1-" }, 1, out _));
    }

    [Fact]
    public void Scan_MultiMatchAllAndFirst_BehaveDifferentlyAndRecordUnusedReasons()
    {
        Touch("组1", "a.pdf");
        Touch("组1", "b.pdf");
        Touch("组1", "c.docx");
        var groupDir = Path.Combine(_root, "组1");
        var all = SetBatchPlanner.Scan(groupDir, Scheme(SetBatchGrouping.SingleFolder, 1,
            Slot("PDF", SetSlotKind.Pdf, "*", multi: SetSlotMultiMatch.All, required: false),
            Slot("Word", SetSlotKind.Word, "*", required: false)));
        Assert.Equal(new[] { "a.pdf", "b.pdf", "c.docx" }, all.Groups[0].Items.Select(i => i.FileName));

        var first = SetBatchPlanner.Scan(groupDir, Scheme(SetBatchGrouping.SingleFolder, 1,
            Slot("PDF", SetSlotKind.Pdf, "*", multi: SetSlotMultiMatch.First, required: false),
            Slot("Word", SetSlotKind.Word, "*", required: false)));
        Assert.Equal(new[] { "a.pdf", "c.docx" }, first.Groups[0].Items.Select(i => i.FileName));
        var unused = Assert.Single(first.Groups[0].Unused);
        Assert.Equal("b.pdf", unused.FileName);
        Assert.Contains("只取第一个", unused.Reason);
    }

    [Fact]
    public void Scan_ExcludePatternTakesPriorityAndIsReported()
    {
        Touch("组1", "42718-DQ-025.docx");
        Touch("组1", "42718-变更-DQ-025.docx");
        var scheme = Scheme(SetBatchGrouping.SingleFolder, 1,
            Slot("主单", SetSlotKind.Word, "*DQ-*", exclude: "*变更*", multi: SetSlotMultiMatch.All));
        var draft = SetBatchPlanner.Scan(Path.Combine(_root, "组1"), scheme);
        var group = draft.Groups[0];
        Assert.Equal(new[] { "42718-DQ-025.docx" }, group.Items.Select(i => i.FileName));
        var unused = Assert.Single(group.Unused);
        Assert.Equal("42718-变更-DQ-025.docx", unused.FileName);
        Assert.Contains("排除规则", unused.Reason);
    }

    [Fact]
    public void Scan_RequiredSlotNoMatch_IsBlockingErrorWithGroupName()
    {
        Touch("组1", "readme.txt");
        Touch("组1", "只有PDF.pdf");
        var scheme = Scheme(SetBatchGrouping.PerSubfolder, 1,
            Slot("主单", SetSlotKind.Word, "*DQ-*", required: true),
            Slot("PDF", SetSlotKind.Pdf, "*", required: false));
        var draft = SetBatchPlanner.Scan(_root, scheme);
        var group = Assert.Single(draft.Groups);
        Assert.Contains(group.Errors, e => e.Contains("必需项位「主单」"));
        var issues = SetBatchPlanner.ValidateGroup(draft, 0);
        Assert.Contains(issues, i => i.IsError && i.Message.Contains("必需项位「主单」"));
        Assert.Null(SetBatchPlanner.BuildPlan(draft, out var error));
        Assert.Contains("第 1 组「组1」", error);
    }

    [Fact]
    public void Scan_SkipsTempAndUnsupportedFiles_AndGroupsOnlyTopLevel()
    {
        Touch("组1", "~$临时.docx");
        Touch("组1", "说明.txt");
        Touch("组1", "主单.docx");
        Touch("组1", "子目录", "嵌套.docx");
        Touch("根目录文件.docx");
        var scheme = Scheme(SetBatchGrouping.PerSubfolder, 1,
            Slot("主单", SetSlotKind.Word, "*", multi: SetSlotMultiMatch.All, required: false));
        var draft = SetBatchPlanner.Scan(_root, scheme);
        var group = Assert.Single(draft.Groups);
        Assert.Equal(new[] { "主单.docx" }, group.Items.Select(i => i.FileName));
        Assert.Empty(group.Unused);
        var rootUnused = Assert.Single(draft.RootUnused);
        Assert.Equal("根目录文件.docx", rootUnused.FileName);
        Assert.Contains(draft.Notices, n => n.Contains("根目录"));
    }

    [Fact]
    public void Scan_SingleFolder_TreatsRootFilesAsOneGroupAndUsesDefaultCopies()
    {
        Touch("批次", "a.docx");
        Touch("批次", "b.pdf");
        var scheme = Scheme(SetBatchGrouping.SingleFolder, 2,
            Slot("Word", SetSlotKind.Word, "*", required: false),
            Slot("PDF", SetSlotKind.Pdf, "*", required: false));
        var draft = SetBatchPlanner.Scan(Path.Combine(_root, "批次"), scheme);
        var group = Assert.Single(draft.Groups);
        Assert.Equal("批次", group.Name);
        Assert.Equal(2, group.Copies);
        Assert.Equal(2, group.Items.Count);
        Assert.Empty(draft.RootUnused);
    }

    [Fact]
    public void Scan_NoSubfolders_ReturnsEmptyDraftWithNotice()
    {
        Touch("单独文件.docx");
        var draft = SetBatchPlanner.Scan(_root, Scheme(SetBatchGrouping.PerSubfolder, 1,
            Slot("Word", SetSlotKind.Word, "*", required: false)));
        Assert.Empty(draft.Groups);
        Assert.Single(draft.RootUnused);
        Assert.Contains(draft.Notices, n => n.Contains("没有子文件夹"));
        Assert.Null(SetBatchPlanner.BuildPlan(draft, out var error));
        Assert.NotNull(error);
    }

    [Fact]
    public void ValidateGroup_ManualEdits_CopiesRangesDuplicatesAndMissingFileAreChecked()
    {
        var path = Touch("组1", "主单.docx");
        var second = Touch("组1", "附件.pdf");
        var draft = SetBatchPlanner.Scan(_root, Scheme(SetBatchGrouping.PerSubfolder, 1,
            Slot("主单", SetSlotKind.Word, "*", required: true)));
        var group = draft.Groups[0];
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);

        group.Copies = 0;
        Assert.Contains(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError && i.Message.Contains("套数"));
        group.Copies = 2;

        group.Items[0].Range = "abc";
        Assert.Contains(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError && i.Message.Contains("主单.docx"));
        group.Items[0].Range = "";

        group.Items.Add(new SetBatchItemDraft
        {
            Path = second,
            Kind = PrintFileKind.Pdf,
            Included = true,
            Manual = true,
            Range = "",
            SlotIndex = -1,
        });
        Assert.DoesNotContain(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError);
        var plan = SetBatchPlanner.BuildPlan(draft, out var error);
        Assert.Null(error);
        Assert.Equal(2, plan!.Groups[0].Plan.Items.Count);
        Assert.Equal(4, plan.TotalOccurrences);

        group.Items.Add(new SetBatchItemDraft { Path = path, Kind = PrintFileKind.Word, Included = true, Manual = true });
        Assert.Contains(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError && i.Message.Contains("重复"));
        group.Items.RemoveAt(group.Items.Count - 1);

        group.Items[0].Included = false;
        group.Items[1].Included = false;
        var errorIssues = SetBatchPlanner.ValidateGroup(draft, 0).Where(i => i.IsError).ToList();
        Assert.Contains(errorIssues, i => i.Message.Contains("必需项「主单」"));
        Assert.Contains(errorIssues, i => i.Message.Contains("没有要打印的文件"));
        group.Items[0].Included = true;
        group.Items[1].Included = true;

        File.Delete(path);
        Assert.Contains(SetBatchPlanner.ValidateGroup(draft, 0), i => i.IsError && i.Message.Contains("文件不存在"));
    }

    [Fact]
    public void ValidateScheme_RejectsInvalidRules()
    {
        Assert.False(SetBatchPlanner.ValidateScheme(null, out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme(" ", SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Word) }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme(new string('x', 81), SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Word) }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 0, new[] { Slot("a", SetSlotKind.Word) }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1000, new[] { Slot("a", SetSlotKind.Word) }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1, Array.Empty<SetSlotRule>()), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1,
            Enumerable.Range(0, SetBatchPlanner.MaxSlots + 1).Select(i => Slot($"s{i}", SetSlotKind.Word)).ToArray()), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Word) with { Role = "" } }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Word) with { IncludePattern = new string('*', 201) } }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Word, range: "1-") }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Spreadsheet, range: "x") }), out _));
        Assert.False(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 1, new[] { Slot("a", SetSlotKind.Word) with { Kind = (SetSlotKind)99 } }), out _));
        Assert.True(SetBatchPlanner.ValidateScheme(new SetScheme("a", SetBatchGrouping.PerSubfolder, 999, new[] { Slot("a", SetSlotKind.Any, range: "1,3-5") }), out var error));
        Assert.Null(error);
    }

    [Theory]
    [InlineData("*DQ-*", "42718-X-DQ-025.docx", true)]
    [InlineData("*dq-*", "42718-X-DQ-025.docx", true)]
    [InlineData("*.pdf", "A.PDF", true)]
    [InlineData("????.pdf", "A123.pdf", true)]
    [InlineData("????.pdf", "A12.pdf", false)]
    [InlineData("", "anything.docx", true)]
    [InlineData("*", "anything.docx", true)]
    [InlineData("*DQ-*", "现场变更说明.docx", false)]
    public void WildcardMatch_FullNameCaseInsensitive(string pattern, string text, bool expected)
    {
        Assert.Equal(expected, SetBatchPlanner.WildcardMatch(pattern, text));
    }

    [Theory]
    [InlineData("2", "10", -1)]
    [InlineData("001", "007", -1)]
    [InlineData("委托单2", "委托单10", -1)]
    [InlineData("A02", "A2", 1)]
    [InlineData("abc", "ABC", 0)]
    public void CompareNatural_NumbersSortNumericallyAndCaseInsensitive(string a, string b, int sign)
    {
        Assert.Equal(sign, Math.Sign(SetBatchPlanner.CompareNatural(a, b)));
    }

    [Fact]
    public void Scan_InvalidArguments_Throw()
    {
        Assert.Throws<ArgumentException>(() => SetBatchPlanner.Scan(_root, new SetScheme("", SetBatchGrouping.PerSubfolder, 1,
            new[] { Slot("a", SetSlotKind.Word) })));
        Assert.Throws<ArgumentException>(() => SetBatchPlanner.Scan(Path.Combine(_root, "missing"),
            Scheme(SetBatchGrouping.PerSubfolder, 1, Slot("a", SetSlotKind.Word))));
    }
}
