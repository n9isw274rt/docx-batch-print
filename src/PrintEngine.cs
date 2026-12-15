using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;

namespace DocxPrint;

public enum JobState { Pending, Printing, Done, Failed, Skipped }

public sealed record JobUpdate(int Index, JobState State, int PageCount, TimeSpan Elapsed, string? Message);

public readonly record struct PrintTask(int Index, string Path, PrintRule? Rule = null);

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
        var preExistingDocs = 1;
        var ownsInstance = false;

        // 卡死看门狗：WPS 弹模态框时 COM 调用会一直不返回，只能杀掉我们自己的 WPS 让调用抛异常
        using var watchdog = new HangWatchdog(opt.HangSeconds);
        watchdog.Arm(new HashSet<int>(), canKill: false);

        try
        {
            var before = SnapshotWpsPids();
            app = CreateApp(out _);
            var ownedPids = SnapshotWpsPids().Where(id => !before.Contains(id)).ToHashSet();

            // 读不到文档数时按“用户正在使用”处理，宁可少杀也不误杀
            try { preExistingDocs = (int)app.Documents.Count; }
            catch { preExistingDocs = 1; }

            ownsInstance = preExistingDocs == 0 && ownedPids.Count > 0;

            if (!TrySetPrinter(app, opt))
                throw new InvalidOperationException($"无法把 WPS 的打印机切换为「{opt.PrinterName}」。");

            watchdog.Arm(ownedPids, ownsInstance);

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
                string? error = null;
                dynamic? doc = null;

                void CloseDoc()
                {
                    if (doc is null) return;
                    try { doc.Close(0); } catch { }
                    try { Marshal.FinalReleaseComObject((object)doc); } catch { }
                    doc = null;
                }

                bool OpenDoc()
                {
                    try
                    {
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
                        return true;
                    }
                    catch (Exception ex)
                    {
                        error = ex.Message;
                        CloseDoc();
                        return false;
                    }
                }

                void RestartIfNeeded()
                {
                    if (!watchdog.Fired) return;

                    progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, TimeSpan.Zero,
                        $"WPS 超过 {opt.HangSeconds}s 无响应，已强制重启，正在重试…"));

                    var restarted = RestartApp(app);
                    if (restarted.App is null)
                        throw new InvalidOperationException(restarted.Error ?? "WPS 重启失败，已中止。");

                    app = restarted.App;
                    preExistingDocs = 0;          // 重启后的实例是我们自己的
                    watchdog.Arm(restarted.Pids, canKill: restarted.Pids.Count > 0);
                    if (!TrySetPrinter(app, opt))
                        throw new InvalidOperationException("WPS 重启后无法设置打印机，已中止。");
                }

                void ReportNoSegmentSent()
                {
                    if (ct.IsCancellationRequested)
                    {
                        skipped++;
                        progress.Report(new JobUpdate(task.Index, JobState.Skipped, pages, sw.Elapsed, "已取消"));
                        return;
                    }

                    failed++;
                    consecutiveFailures++;
                    progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed, error ?? "未知错误"));
                    Thread.Sleep(500);
                    if (consecutiveFailures >= 3)
                        throw new InvalidOperationException("连续 3 份失败，已中止。请检查 WPS 是否正常、文件是否损坏。");
                }

                // 1) 打开文档、读页数（失败重试一次；WPS 卡死则重启后重试）
                var opened = false;
                for (var attempt = 1; attempt <= 2 && !opened; attempt++)
                {
                    if (ct.IsCancellationRequested) break;
                    error = null;
                    progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, TimeSpan.Zero,
                        attempt == 1 ? "正在送印…" : "重试一次…"));
                    opened = OpenDoc();
                    if (!opened) RestartIfNeeded();
                }

                if (!opened)
                {
                    ReportNoSegmentSent();
                    continue;
                }

                // 2) 解析打印计划。校验失败属于规则/文档问题，不算 WPS 故障，不触发连续失败中止。
                var plan = PrintPlanBuilder.Build(task.Rule, pages, opt.Copies, opt.Pages, out var planError);
                if (plan is null)
                {
                    CloseDoc();
                    failed++;
                    progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed,
                        planError ?? "打印计划无效"));
                    continue;
                }

                // 停止在文件边界生效：还没送出第一段就取消，本行直接跳过
                if (ct.IsCancellationRequested)
                {
                    CloseDoc();
                    skipped++;
                    progress.Report(new JobUpdate(task.Index, JobState.Skipped, pages, sw.Elapsed, "已取消"));
                    continue;
                }

                // 3) 按计划顺序连续提交所有段；段间不等待、不检查取消（已开始的这份要送完）
                var submitted = 0;
                for (var s = 0; s < plan.Segments.Count; s++)
                {
                    var segment = plan.Segments[s];
                    var sent = false;

                    for (var attempt = 1; attempt <= 2 && !sent; attempt++)
                    {
                        if (doc is null)
                        {
                            error = null;
                            if (!OpenDoc())
                            {
                                RestartIfNeeded();
                                continue;
                            }
                        }

                        try
                        {
                            progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, TimeSpan.Zero,
                                attempt == 1 ? "正在送印…" : "重试一次…"));
                            watchdog.Beat();

                            // Phase 0 实测：WPS 的 PrintOut.Pages 参数不生效；只打某几页必须用 Range=3 + From/To。
                            // 第 12 个参数 Collate：封皮按页分打传 false（1-3 页 ×4 → 1111 2222 3333），
                            // 其余场景传 true（逐份/整份重复）。
                            var (range, from, to) = MapPageRange(segment.Pages);
                            // PrintOut(Background, Append, Range, OutputFileName, From, To, Item, Copies, Pages, PageType, PrintToFile, Collate)
                            doc!.PrintOut(false, false, range, "", from, to, 0, segment.Copies, "", 0, false, segment.Collate);
                            watchdog.Beat();
                            sent = true;
                        }
                        catch (Exception ex)
                        {
                            error = ex.Message;
                            CloseDoc();
                            RestartIfNeeded();
                        }
                    }

                    if (!sent) break;
                    submitted++;
                }

                CloseDoc();

                // 4) 一段都没送出
                if (submitted == 0)
                {
                    ReportNoSegmentSent();
                    continue;
                }

                // 已送出的段仍需等队列排空，保持与下一行串行
                var drained = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog);

                if (submitted == plan.Segments.Count)
                {
                    ok++;
                    consecutiveFailures = 0;
                    progress.Report(new JobUpdate(task.Index, JobState.Done, pages, sw.Elapsed,
                        drained ? null : $"已送出，但队列 {opt.TimeoutSec}s 未清空（打印机可能离线）"));
                }
                else
                {
                    // 部分送出：不自动重打整行（会重复已送出的封皮），提示手动处理。
                    failed++;
                    consecutiveFailures++;
                    var pageGrouped = task.Rule is { Mode: PrintMode.PageGroupedCover };
                    var detail = plan.Segments.Count == 2 && submitted == 1
                        ? (pageGrouped ? "封皮已送出，内容未送出" : "封面已送出，整份未送出")
                        : $"已送出 {submitted}/{plan.Segments.Count} 段，后续未送";
                    if (!drained) detail += $"；队列 {opt.TimeoutSec}s 未清空";
                    if (!string.IsNullOrEmpty(error)) detail += "；错误：" + error;
                    detail += "（请检查打印机/队列后手动补打）";
                    progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed, detail));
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

    /// <summary>把抽象页码范围映射成 WPS PrintOut 的 Range / From / To。</summary>
    private static (int Range, string From, string To) MapPageRange(PageRange pages)
    {
        if (pages.Kind == PageRangeKind.All) return (0, string.Empty, string.Empty);
        return (3,
            pages.From.ToString(CultureInfo.InvariantCulture),
            pages.To.ToString(CultureInfo.InvariantCulture));
    }

    private static HashSet<int> SnapshotWpsPids()
    {
        var set = new HashSet<int>();
        try
        {
            foreach (var p in Process.GetProcessesByName("wps"))
            {
                try { set.Add(p.Id); } catch { }
                finally { p.Dispose(); }
            }
        }
        catch { }
        return set;
    }

    private static dynamic CreateApp(out DateTime createdAt)
    {
        createdAt = DateTime.Now;
        var progId = Type.GetTypeFromProgID("KWPS.Application")
                     ?? throw new InvalidOperationException("没有找到 WPS Office，无法打印 docx。");

        dynamic app = Activator.CreateInstance(progId)!;
        try
        {
            app.Visible = false;
            try { app.DisplayAlerts = 0; } catch { }
            return app;
        }
        catch
        {
            try { Marshal.FinalReleaseComObject((object)app); } catch { }
            throw;
        }
    }

    private sealed record RestartResult(object? App, HashSet<int> Pids, string? Error);

    /// <summary>WPS 被强杀后重建实例；失败返回 App=null，由调用方中止整批。</summary>
    private static RestartResult RestartApp(object? oldApp)
    {
        var before = SnapshotWpsPids();
        try { if (oldApp is not null) Marshal.FinalReleaseComObject(oldApp); } catch { }
        try
        {
            var app = CreateApp(out _);
            var pids = SnapshotWpsPids().Where(id => !before.Contains(id)).ToHashSet();
            return new RestartResult(app, pids, null);
        }
        catch (Exception ex)
        {
            return new RestartResult(null, new HashSet<int>(), "WPS 重启失败：" + ex.Message);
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
    /// 等待期间持续给看门狗心跳——等队列不是 COM 卡死，不能被误杀。
    /// 注意：等的是本机整台打印机队列（含其他人的作业）；共享打印机/他机作业的边界见 README。
    /// </summary>
    private static bool WaitDrain(string printer, int timeoutSec, CancellationToken ct, HangWatchdog watchdog)
    {
        var sw = Stopwatch.StartNew();
        var sawJob = false;

        while (sw.Elapsed.TotalSeconds < timeoutSec)
        {
            watchdog.Beat();
            if (ct.IsCancellationRequested) return true;

            var jobs = Spooler.GetJobs(printer);
            if (jobs is not null && jobs.Count == 0)
            {
                if (sawJob || sw.Elapsed.TotalSeconds >= 2.5) return true;
                Thread.Sleep(150);
                continue;
            }

            if (jobs is { Count: > 0 }) sawJob = true;
            Thread.Sleep(250);
        }
        return false;
    }

    /// <summary>
    /// 卡死看门狗。WPS 弹出模态对话框（密码、损坏文件、宏警告）时 COM 调用会永久阻塞，
    /// 没有任何"安全中断"的办法——唯一能让调用返回的手段是杀掉我们自己的 WPS 进程。
    /// 只杀本轮新建的 PID，绝不碰用户原有的 WPS。
    /// </summary>
    private sealed class HangWatchdog : IDisposable
    {
        private readonly int _timeoutSec;
        private readonly ManualResetEventSlim _done = new(false);
        private Thread? _thread;
        private long _lastBeat = Environment.TickCount64;
        private HashSet<int> _ownedPids = new();
        private volatile bool _armed;
        private volatile bool _canKill;
        private volatile bool _disposed;
        private volatile bool _fired;

        public bool Fired => _fired;

        public HangWatchdog(int timeoutSec) => _timeoutSec = Math.Max(10, timeoutSec);

        public void Arm(HashSet<int> ownedPids, bool canKill)
        {
            _ownedPids = ownedPids;
            _canKill = canKill;
            _fired = false;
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
            _fired = false;
        }

        private void Loop()
        {
            while (true)
            {
                try { if (_done.Wait(2000)) return; }
                catch (ObjectDisposedException) { return; }

                if (_disposed || !_armed) continue;

                var idle = (Environment.TickCount64 - Interlocked.Read(ref _lastBeat)) / 1000.0;
                if (idle < _timeoutSec) continue;

                _fired = true;
                _armed = false;

                if (!_canKill) continue;   // 连的是用户自己的 WPS：不能杀，只标记

                foreach (var pid in _ownedPids)
                {
                    try
                    {
                        using var p = Process.GetProcessById(pid);
                        p.Kill();
                        p.WaitForExit(3000);
                    }
                    catch { }
                }
            }
        }

        public void Dispose()
        {
            _disposed = true;
            try { _done.Set(); } catch { }
            try { _thread?.Join(2000); } catch { }
            try { _done.Dispose(); } catch { }
        }
    }
}
