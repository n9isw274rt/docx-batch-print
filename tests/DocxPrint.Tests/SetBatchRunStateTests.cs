using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class SetBatchRunStateTests
{
    private static SetBatchPlan Plan(int groups, int copies = 2, int items = 3)
    {
        var list = new List<SetBatchGroup>();
        for (var i = 0; i < groups; i++)
        {
            var paths = Enumerable.Range(0, items).Select(k => $@"C:\批次\组{i}\f{k}.docx").ToList();
            var plan = SetPrintPlanBuilder.Build(paths, null, copies, out _)!;
            list.Add(new SetBatchGroup($"组{i + 1}", $@"C:\批次\组{i}", plan));
        }
        return new SetBatchPlan(list);
    }

    [Fact]
    public void RunsGroupsInOrder_AllSucceeded()
    {
        var state = new SetBatchRunState(Plan(3));
        Assert.Equal(18, state.Plan.TotalOccurrences);
        Assert.Equal(3, state.PendingCount);
        Assert.True(state.TryBeginNextGroup(out var index, out var group));
        Assert.Equal(0, index);
        Assert.Equal("组1", group.Name);
        Assert.Equal(SetBatchGroupRunStatus.Running, state.StatusOf(0));
        state.CompleteCurrent(true);
        Assert.True(state.TryBeginNextGroup(out index, out group));
        Assert.Equal(1, index);
        state.CompleteCurrent(true);
        Assert.True(state.TryBeginNextGroup(out index, out _));
        Assert.Equal(2, index);
        state.CompleteCurrent(true);
        Assert.False(state.TryBeginNextGroup(out _, out _));
        Assert.True(state.AllSucceeded);
        Assert.Equal(3, state.SucceededCount);
        Assert.Equal(0, state.PendingCount);
        Assert.Empty(state.CreateContinuationPlan().Groups);
        Assert.Equal(-1, state.CurrentIndex);
    }

    [Fact]
    public void Failure_StopsFurtherGroups_ContinuationContainsOnlyNeverStartedGroups()
    {
        var state = new SetBatchRunState(Plan(4));
        Assert.True(state.TryBeginNextGroup(out _, out _));
        state.CompleteCurrent(true);
        Assert.True(state.TryBeginNextGroup(out var failedIndex, out _));
        Assert.Equal(1, failedIndex);
        state.CompleteCurrent(false);

        Assert.Equal(SetBatchGroupRunStatus.Succeeded, state.StatusOf(0));
        Assert.Equal(SetBatchGroupRunStatus.Failed, state.StatusOf(1));
        Assert.Equal(SetBatchGroupRunStatus.Pending, state.StatusOf(2));
        Assert.Equal(SetBatchGroupRunStatus.Pending, state.StatusOf(3));
        Assert.False(state.AllSucceeded);
        Assert.Equal(1, state.SucceededCount);
        Assert.Equal(1, state.FailedCount);
        Assert.Equal(2, state.PendingCount);
        Assert.True(state.HasPending);

        var continuation = state.CreateContinuationPlan();
        Assert.Equal(new[] { "组3", "组4" }, continuation.Groups.Select(g => g.Name));
        Assert.Equal(12, continuation.TotalOccurrences);

        // 继续计划从头跑；已成功/失败的组即使再次失败也不会回流到续打列表
        var next = new SetBatchRunState(continuation);
        Assert.True(next.TryBeginNextGroup(out _, out var group));
        Assert.Equal("组3", group.Name);
        next.CompleteCurrent(true);
        Assert.True(next.TryBeginNextGroup(out _, out group));
        Assert.Equal("组4", group.Name);
        next.CompleteCurrent(false);
        Assert.Empty(next.CreateContinuationPlan().Groups);
    }

    [Fact]
    public void CompleteWithoutBeginning_Throws()
    {
        var state = new SetBatchRunState(Plan(1));
        Assert.Throws<InvalidOperationException>(() => state.CompleteCurrent(true));
        Assert.True(state.TryBeginNextGroup(out _, out _));
        state.CompleteCurrent(true);
        Assert.Throws<InvalidOperationException>(() => state.CompleteCurrent(true));
    }

    [Fact]
    public void EmptyPlan_DoesNotClaimSuccess()
    {
        var state = new SetBatchRunState(new SetBatchPlan(Array.Empty<SetBatchGroup>()));
        Assert.False(state.AllSucceeded);
        Assert.False(state.TryBeginNextGroup(out _, out _));
        Assert.Empty(state.CreateContinuationPlan().Groups);
    }
}
