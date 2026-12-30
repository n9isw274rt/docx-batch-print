namespace DocxPrint;

public enum SetBatchGroupRunStatus
{
    Pending,
    Running,
    Succeeded,
    Failed,
}

/// <summary>
/// 批量成套的批次状态机（纯逻辑，不直接打印）：按组顺序推进；
/// 任一组失败/停止后不再自动开始后续组，但“尚未开始”的组可另取为续打计划，
/// 已成功或失败的组绝不会进入续打计划（避免重复）。
/// </summary>
public sealed class SetBatchRunState
{
    private readonly List<SetBatchGroupRunStatus> _statuses;

    public SetBatchPlan Plan { get; }
    public int CurrentIndex { get; private set; } = -1;
    public IReadOnlyList<SetBatchGroupRunStatus> Statuses => _statuses;

    public SetBatchRunState(SetBatchPlan plan)
    {
        Plan = plan ?? throw new ArgumentNullException(nameof(plan));
        _statuses = new List<SetBatchGroupRunStatus>(plan.Groups.Count);
        for (var i = 0; i < plan.Groups.Count; i++) _statuses.Add(SetBatchGroupRunStatus.Pending);
    }

    public SetBatchGroupRunStatus StatusOf(int index)
    {
        if (index < 0 || index >= _statuses.Count) throw new ArgumentOutOfRangeException(nameof(index));
        return _statuses[index];
    }

    /// <summary>开始下一个仍为 Pending 的组；没有则返回 false。</summary>
    public bool TryBeginNextGroup(out int index, out SetBatchGroup group)
    {
        for (var i = 0; i < _statuses.Count; i++)
        {
            if (_statuses[i] != SetBatchGroupRunStatus.Pending) continue;
            _statuses[i] = SetBatchGroupRunStatus.Running;
            CurrentIndex = i;
            index = i;
            group = Plan.Groups[i];
            return true;
        }
        CurrentIndex = -1;
        index = -1;
        group = null!;
        return false;
    }

    /// <summary>结束当前 Running 组；失败/停止传 false，后续 Pending 组保持未开始。</summary>
    public void CompleteCurrent(bool success)
    {
        if (CurrentIndex < 0 || CurrentIndex >= _statuses.Count ||
            _statuses[CurrentIndex] != SetBatchGroupRunStatus.Running)
            throw new InvalidOperationException("当前没有正在运行的套组。");
        _statuses[CurrentIndex] = success ? SetBatchGroupRunStatus.Succeeded : SetBatchGroupRunStatus.Failed;
        CurrentIndex = -1;
    }

    public int SucceededCount => _statuses.Count(s => s == SetBatchGroupRunStatus.Succeeded);
    public int FailedCount => _statuses.Count(s => s == SetBatchGroupRunStatus.Failed);
    public int PendingCount => _statuses.Count(s => s == SetBatchGroupRunStatus.Pending);
    public bool HasPending => _statuses.Any(s => s == SetBatchGroupRunStatus.Pending);
    public bool AllSucceeded => _statuses.Count > 0 && _statuses.All(s => s == SetBatchGroupRunStatus.Succeeded);

    /// <summary>只取仍为 Pending（从未开始）的组，供用户手动确认后继续。</summary>
    public SetBatchPlan CreateContinuationPlan()
    {
        var groups = Plan.Groups.Where((_, i) => _statuses[i] == SetBatchGroupRunStatus.Pending).ToList();
        return new SetBatchPlan(groups);
    }
}
