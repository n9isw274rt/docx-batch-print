using System.Diagnostics;

namespace DocxPrint;

/// <summary>等待本机打印队列清空的结果。取消是独立终态，不能被当成“已清空”。</summary>
internal enum DrainOutcome
{
    Drained,
    TimedOut,
    Cancelled,
}

/// <summary>
/// 等队列排空的可测试核心：刚送出时队列可能还没反映，所以给宽限；取消时立即返回以便退出；
/// 每次轮询都心跳，等队列不是 COM 卡死，不能被看门狗误杀。
/// </summary>
internal static class QueueDrain
{
    internal static DrainOutcome Wait(int timeoutSec, CancellationToken ct, string printer,
        Func<string, List<QueuedJob>?> getJobs, Action heartbeat, int graceMs, int pollMs, Action<int>? sleep = null)
    {
        sleep ??= Thread.Sleep;
        var grace = Math.Clamp(graceMs, 0, 30000);
        var poll = Math.Clamp(pollMs, 50, 5000);
        var sw = Stopwatch.StartNew();
        var sawJob = false;

        while (sw.Elapsed.TotalSeconds < timeoutSec)
        {
            heartbeat();
            if (ct.IsCancellationRequested) return DrainOutcome.Cancelled;

            var jobs = getJobs(printer);
            if (jobs is not null && jobs.Count == 0)
            {
                if (sawJob || sw.Elapsed.TotalMilliseconds >= grace) return DrainOutcome.Drained;
                sleep(Math.Min(150, poll));
                continue;
            }

            if (jobs is { Count: > 0 }) sawJob = true;
            sleep(poll);
        }
        return DrainOutcome.TimedOut;
    }

    /// <summary>所有份数/步骤都已送出后的最终提示：只有确认清空才是无告警成功。</summary>
    internal static string? DescribeFinalWarning(DrainOutcome drain, int timeoutSec) => drain switch
    {
        DrainOutcome.Drained => null,
        DrainOutcome.TimedOut => $"已送出，但队列 {timeoutSec}s 未清空（打印机可能离线）",
        DrainOutcome.Cancelled => "已送出，但已按「停止」取消等待，未确认本机队列清空（请核对打印队列）",
        _ => null,
    };
}
