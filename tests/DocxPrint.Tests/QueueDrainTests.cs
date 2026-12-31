using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class QueueDrainTests
{
    private static QueuedJob Job() => new(1, "DocxPrint test", 0, 1, 0);

    [Fact]
    public void Cancelled_ReturnsCancelledWithoutQueryingSpooler()
    {
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        var calls = 0;
        var outcome = QueueDrain.Wait(30, cts.Token, "p", _ => { calls++; return new List<QueuedJob>(); },
            () => { }, 2500, 250, _ => { });

        Assert.Equal(DrainOutcome.Cancelled, outcome);
        Assert.Equal(0, calls);
    }

    [Fact]
    public void SeesJobThenEmpty_ReturnsDrainedBeforeGraceExpires()
    {
        var queue = new Queue<List<QueuedJob>?>(new[]
        {
            new List<QueuedJob> { Job() },
            new List<QueuedJob>(),
        });
        var heartbeats = 0;
        var outcome = QueueDrain.Wait(30, CancellationToken.None, "p", _ => queue.Dequeue(),
            () => heartbeats++, 30000, 50, _ => { });

        Assert.Equal(DrainOutcome.Drained, outcome);
        Assert.Equal(2, heartbeats);
        Assert.Empty(queue);
    }

    [Fact]
    public void EmptyQueueFromStart_ReturnsDrainedOnceGraceIsZero()
    {
        var outcome = QueueDrain.Wait(30, CancellationToken.None, "p", _ => new List<QueuedJob>(),
            () => { }, 0, 250, _ => { });

        Assert.Equal(DrainOutcome.Drained, outcome);
    }

    [Fact]
    public void NoRemainingTime_ReturnsTimedOut()
    {
        var outcome = QueueDrain.Wait(0, CancellationToken.None, "p", _ => new List<QueuedJob> { Job() },
            () => { }, 2500, 250, _ => { });

        Assert.Equal(DrainOutcome.TimedOut, outcome);
    }

    [Fact]
    public void CancelledWhileWaiting_ReturnsCancelledNotDrained()
    {
        using var cts = new CancellationTokenSource();
        var calls = 0;
        var outcome = QueueDrain.Wait(30, cts.Token, "p", _ =>
        {
            calls++;
            cts.Cancel();
            return new List<QueuedJob> { Job() };
        }, () => { }, 2500, 250, _ => { });

        Assert.Equal(DrainOutcome.Cancelled, outcome);
        Assert.Equal(1, calls);
    }

    [Fact]
    public void DescribeFinalWarning_OnlyConfirmedDrainIsSilent()
    {
        Assert.Null(QueueDrain.DescribeFinalWarning(DrainOutcome.Drained, 30));
        Assert.Contains("队列 30s 未清空", QueueDrain.DescribeFinalWarning(DrainOutcome.TimedOut, 30));
        var cancelled = QueueDrain.DescribeFinalWarning(DrainOutcome.Cancelled, 30);
        Assert.NotNull(cancelled);
        Assert.Contains("停止", cancelled);
        Assert.Contains("未确认本机队列清空", cancelled);
        Assert.DoesNotContain("30s 未清空", cancelled);
    }
}
