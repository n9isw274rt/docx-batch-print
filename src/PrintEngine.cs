using System.Diagnostics;
using System.Runtime.InteropServices;

namespace DocxPrint;

public enum JobState { Pending, Printing, Done, Failed, Skipped }

public sealed record JobUpdate(int Index, JobState State, int PageCount, TimeSpan Elapsed, string? Message);

public readonly record struct PrintTask(int Index, string Path);

public sealed record PrintOptions(
    string PrinterName,
    string PrinterPort,
    int Copies,
    string Pages,
    int TimeoutSec,
    int HangSeconds);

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

        if (Type.GetTypeFromProgID("KWPS.Application") is null)
            throw new InvalidOperationException("没有找到 WPS Office，无法打印 docx。");

        dynamic? app = null;
        var createdAt = DateTime.MinValue;
        var ownsInstance = false;
        var preExistingDocs = 0;

        // 卡死看门狗：WPS 弹模态框时 COM 调用会一直不返回，只能把 WPS 杀掉让调用抛异常
        using var watchdog = new HangWatchdog(opt.HangSeconds);

        try
        {
            app = CreateApp(out createdAt);
            try { preExistingDocs = (int)app.Documents.Count; } catch { preExistingDocs = 0; }
            ownsInstance = preExistingDocs == 0;

            if (!TrySetPrinter(app!, opt))
                throw new InvalidOperationException($"无法把 WPS 的打印机切换为「{opt.PrinterName}」。");

            watchdog.Arm(createdAt, ownsInstance);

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

                        watchdog.Beat();
                        doc = app!.Documents.Open(task.Path, false, true, false);   // ReadOnly，不动原文件
                        watchdog.Beat();

                        try
                        {
                            var p = (int)doc.ComputeStatistics(2);
                            if (p > 0) pages = p;
                        }
                        catch { }

                        watchdog.Beat();
                        // PrintOut(Background, Append, Range, OutputFileName, From, To, Item, Copies, Pages)
                        doc.PrintOut(false, false, 0, "", "", "", 0, opt.Copies, opt.Pages);
                        watchdog.Beat();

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

                        // WPS 被看门狗杀掉后，后续调用全废——重启一个干净实例再试
                        if (watchdog.Fired)
                        {
                            progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, TimeSpan.Zero,
                                $"WPS 超过 {opt.HangSeconds}s 无响应，已强制重启，正在重试…"));
                            var restarted = RestartApp(app);
                            if (restarted.App is null)
                            {
                                error = restarted.Error ?? ex.Message;
                                break;
                            }
                            app = restarted.App;
                            createdAt = restarted.CreatedAt;
                            watchdog.Arm(createdAt, ownsInstance: true);
                            if (!TrySetPrinter(app, opt)) { error = "重启后无法设置打印机"; break; }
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
            watchdog.Disarm();
            try { if (app is not null && preExistingDocs == 0) app.Quit(); } catch { }
            try { if (app is not null) Marshal.FinalReleaseComObject((object)app); } catch { }
        }

        return new PrintSummary(ok, failed, skipped, total.Elapsed);
    }

    private static dynamic CreateApp(out DateTime createdAt)
    {
        createdAt = DateTime.Now;
        var progId = Type.GetTypeFromProgID("KWPS.Application")
                     ?? throw new InvalidOperationException("没有找到 WPS Office，无法打印 docx。");

        dynamic app = Activator.CreateInstance(progId)!;
        app.Visible = false;
        try { app.DisplayAlerts = 0; } catch { }
        return app;
    }

    private sealed record RestartResult(object? App, DateTime CreatedAt, string? Error);

    /// <summary>WPS 被强杀后重建实例；失败返回 App=null，由调用方标记该份失败。</summary>
    private static RestartResult RestartApp(object? oldApp)
    {
        try { if (oldApp is not null) Marshal.FinalReleaseComObject(oldApp); } catch { }
        try
        {
            var app = CreateApp(out var createdAt);
            return new RestartResult(app, createdAt, null);
        }
        catch (Exception ex)
        {
            return new RestartResult(null, DateTime.MinValue, "WPS 重启失败：" + ex.Message);
        }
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

    /// <summary>
    /// 卡死看门狗。WPS 弹出模态对话框（密码、损坏文件、宏警告）时 COM 调用会永久阻塞，
    /// 没有任何"安全中断"的办法——唯一能让调用返回的手段是杀掉服务进程。
    /// 只在实例是我们自己创建时才杀，避免弄掉用户正在编辑的文档。
    /// </summary>
    private sealed class HangWatchdog : IDisposable
    {
        private readonly int _timeoutSec;
        private readonly ManualResetEventSlim _done = new(false);
        private Thread? _thread;
        private long _lastBeat = Environment.TickCount64;
        private DateTime _createdAt = DateTime.MinValue;
        private volatile bool _armed;
        private volatile bool _canKill;
        private volatile bool _disposed;

        public bool Fired { get; private set; }

        public HangWatchdog(int timeoutSec) => _timeoutSec = Math.Max(10, timeoutSec);

        public void Arm(DateTime createdAt, bool ownsInstance)
        {
            _createdAt = createdAt;
            _canKill = ownsInstance;
            Fired = false;
            Beat();
            _armed = true;

            if (_thread is null)
            {
                _thread = new Thread(Loop) { IsBackground = true, Name = "DocxPrint.Watchdog" };
                _thread.Start();
            }
        }

        public void Beat() => Interlocked.Exchange(ref _lastBeat, Environment.TickCount64);

        public void Disarm()
        {
            _armed = false;
            Fired = false;
        }

        private void Loop()
        {
            while (!_done.Wait(2000))
            {
                if (_disposed || !_armed) continue;

                var idle = (Environment.TickCount64 - Interlocked.Read(ref _lastBeat)) / 1000.0;
                if (idle < _timeoutSec) continue;

                Fired = true;
                _armed = false;

                if (!_canKill) return;   // 连的是用户自己的 WPS，不能杀，只能等

                try
                {
                    var since = _createdAt.AddSeconds(-3);
                    foreach (var p in Process.GetProcessesByName("wps"))
                    {
                        try
                        {
                            if (p.StartTime >= since) p.Kill();
                        }
                        catch { }
                    }
                }
                catch { }
            }
        }

        public void Dispose()
        {
            _disposed = true;
            try { _done.Set(); } catch { }
            _done.Dispose();
        }
    }
}



