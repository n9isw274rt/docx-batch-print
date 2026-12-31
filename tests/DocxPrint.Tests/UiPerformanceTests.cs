using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class UiPerformanceTests
{
    private static SetBatchDraft DraftWithOneItem()
    {
        var scheme = SetBatchPlanner.CreateAutoScheme();
        var group = new SetBatchGroupDraft { Name = "测试套组", Copies = 1 };
        group.Items.Add(new SetBatchItemDraft
        {
            Path = Path.Combine(Path.GetTempPath(), "docxprint-ui-perf-" + Guid.NewGuid().ToString("N") + ".docx"),
            Kind = PrintFileKind.Word,
            Included = true,
            SortOrder = 0,
            SlotIndex = 0,
        });
        var draft = new SetBatchDraft { Scheme = scheme };
        draft.Groups.Add(group);
        return draft;
    }

    [Fact]
    public void ValidateGroup_UsesSuppliedFileProbeAndReportsMissingFile()
    {
        var draft = DraftWithOneItem();
        var calls = 0;
        IReadOnlyList<SetBatchIssue> Run(bool exists) => SetBatchPlanner.ValidateGroup(draft, 0, _ =>
        {
            calls++;
            return exists;
        });

        Assert.DoesNotContain(Run(true), i => i.IsError && i.Message.Contains("文件不存在"));
        var missing = Run(false);
        Assert.Contains(missing, i => i.IsError && i.Message.Contains("文件不存在"));
        Assert.Equal(2, calls);
    }
}
