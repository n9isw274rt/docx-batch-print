using System.Diagnostics;
using System.Runtime.InteropServices;

namespace DocxPrint;

public enum JobState { Pending, Printing, Done, Failed, Skipped }

public sealed record JobUpdate(int Index, JobState State, int PageCount, TimeSpan Elapsed, string? Message);

public readonly record struct PrintTask(int Index, string Path);

public sealed record PrintOptions(string PrinterName, string PrinterPort, int Copies, string Pages, int TimeoutSec);

public sealed record PrintSummary(int Ok, int Failed, int Skipped, TimeSpan Elapsed);

/// <summary>
/// 打印引擎。WPS 的 COM 要求 STA：所有 COM 调用都跑在自建的 STA 线程上，
/// UI 线程一次都不碰 COM，进度通过 IProgress 回到 UI。
/// </summary>
public static class PrintEngine
{
    public static Task<PrintSummary> RunAsync(IReadOnlyList<PrintTask> tasks, PrintOptions opt,
        IProgress<JobUpdate> progress, CancellationToken ct)
    {
        var tcs = new TaskCompletionSource<PrintSummary>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { tcs.SetResult(RunCore(tasks, opt, progress, ct)); }
            catch (Exception ex) { tcs.SetException(ex); }
        })
        { IsBackground = true, Name = "DocxPrint.Engine" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return tcs.Task;
    }

    private static PrintSummary RunCore(IReadOnlyList<PrintTask> tasks, PrintOptions opt,
        IProgress<JobUpdate> progress, CancellationToken ct)
    {
        var total = Stopwatch.StartNew();
        int ok = 0, failed = 0, skipped = 0, consecutiveFailures = 0;

        var progId = Type.GetTypeFromProgID("KWPS.Application")
                     ?? throw new InvalidOperationException("没有找到 WPS Office，无法打印 docx。");

        dynamic app = Activator.CreateInstance(progId)!;
        var preExistingDocs = 0;

        try
        {
            app.Visible = false;
            try { app.DisplayAlerts = 0; } catch { }

            // 连上的可能是用户自己开着的 WPS 实例：那样退出时不能 Quit，否则会关掉别人的文档
            try { preExistingDocs = (int)app.Documents.Count; } catch { preExistingDocs = 0; }

            if (!TrySetPrinter(app, opt))
                throw new InvalidOperationException($"无法把 WPS 的打印机切换为「{opt.PrinterName}」。");

            foreach (var task in tasks)
            {
                if (ct.IsCancellationRequested)
                {
                    skipped++;
                    progress.Report(new JobUpdate(task.Index, JobState.Skipped, 0, TimeSpan.Zero, "已取消"));
                    continue;
                }

                var sw = Stopwatch.StartNew();
                var pages = 0;
                var printed = false;
                string? error = null;

                for (var attempt = 1; attempt <= 2 && !printed && !ct.IsCancellationRequested; attempt++)
                {
                    dynamic? doc = null;
                    try
                    {
                        progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, TimeSpan.Zero,
                            attempt == 1 ? "正在送印…" : "重试一次…"));

                        doc = app.Documents.Open(task.Path, false, true, false);   // ReadOnly，不动原文件
                        try
                        {
                            var p = (int)doc.ComputeStatistics(2);
                            if (p > 0) pages = p;
                        }
                        catch { }

                        // PrintOut(Background, Append, Range, OutputFileName, From, To, Item, Copies, Pages)
                        doc.PrintOut(false, false, 0, "", "", "", 0, opt.Copies, opt.Pages);
                        doc.Close(0);
                        Marshal.FinalReleaseComObject((object)doc);
                        doc = null;
                        printed = true;
                    }
                    catch (Exception ex)
                    {
                        error = ex.Message;
                        if (doc is not null)
                        {
                            try { doc.Close(0); } catch { }
                            try { Marshal.FinalReleaseComObject((object)doc); } catch { }
                        }
                    }
                }

                if (printed)
                {
                    ok++;
                    consecutiveFailures = 0;
                    var drained = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct);
                    progress.Report(new JobUpdate(task.Index, JobState.Done, pages, sw.Elapsed,
                        drained ? null : $"已送出，但队列 {opt.TimeoutSec}s 未清空（打印机可能离线）"));
                }
                else if (ct.IsCancellationRequested)
                {
                    skipped++;
                    progress.Report(new JobUpdate(task.Index, JobState.Skipped, pages, sw.Elapsed, "已取消"));
                }
                else
                {
                    failed++;
                    consecutiveFailures++;
                    progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed, error ?? "未知错误"));
                    Thread.Sleep(500);
                    if (consecutiveFailures >= 3)
                        throw new InvalidOperationException("连续 3 份失败，已中止。请检查 WPS 是否正常、文件是否损坏。");
                }
            }
        }
        finally
        {
            try { if (preExistingDocs == 0) app.Quit(); } catch { }
            try { Marshal.FinalReleaseComObject((object)app); } catch { }
        }

        return new PrintSummary(ok, failed, skipped, total.Elapsed);
    }

    private static bool TrySetPrinter(dynamic app, PrintOptions opt)
    {
        var candidates = new List<string> { opt.PrinterName };
        if (!string.IsNullOrWhiteSpace(opt.PrinterPort))
            candidates.Add($"{opt.PrinterName} on {opt.PrinterPort}");

        foreach (var candidate in candidates)
        {
            try
            {
                app.ActivePrinter = candidate;
                return true;
            }
            catch { }
        }
        return false;
    }

    /// <summary>
    /// 等队列排空。PrintOut 返回只代表"交给打印后台了"。刚送出时队列可能还没反映，
    /// 所以给 2.5s 宽限；取消时立即返回，避免卡在离线打印机上退不出去。
    /// </summary>
    private static bool WaitDrain(string printer, int timeoutSec, CancellationToken ct)
    {
        var sw = Stopwatch.StartNew();
        var sawJob = false;

        while (sw.Elapsed.TotalSeconds < timeoutSec)
        {
            if (ct.IsCancellationRequested) return true;

            if (!Spooler.GetJobs(printer).Any())
            {
                if (sawJob || sw.Elapsed.TotalSeconds >= 2.5) return true;
                Thread.Sleep(150);
                continue;
            }

            sawJob = true;
            Thread.Sleep(250);
        }
        return false;
    }
}
