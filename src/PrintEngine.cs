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
    int HangSeconds,
    int IntervalSec = 0,
    int CoverPairStepIntervalMs = 1000,
    bool CoverPairWaitDrainEachStep = true,
    int QueueGraceMs = 2500,
    int QueuePollMs = 250,
    string WordProgId = "",
    string WordProcessName = "",
    string SpreadsheetProgId = "",
    string SpreadsheetProcessName = "",
    string PdfEditorPath = "");

/// <summary>
/// 双文件封面/内容分打的一组任务：CoverIndex/ContentIndex 是列表行索引（用于进度/状态）；
/// Plan 给出整份文件 × 份数的连续送印顺序（先补 P−N 份封皮，再循环 N 次 封皮→内容）。
/// </summary>
public sealed record CoverPairJob(
    int CoverIndex,
    string CoverPath,
    int ContentIndex,
    string ContentPath,
    CoverPairPlan Plan);

/// <summary>PartialCoverSent/PartialContentSent：模板分套中断时的已送出份数，用于计算「补打剩余」；PartialTaskIndex：同文档模板中断的具体任务索引。</summary>
public sealed record PrintSummary(int Ok, int Failed, int Skipped, TimeSpan Elapsed,
    int? PartialCoverSent = null, int? PartialContentSent = null, int? PartialTaskIndex = null);

/// <summary>
/// 打印引擎。WPS 的 COM 要求 STA：所有 COM 调用都跑在自建的 STA 线程上，
/// UI 线程一次都不碰 COM，进度通过 IProgress 回到 UI。
/// </summary>
public static class PrintEngine
{
    public static Task<PrintSummary> RunAsync(IReadOnlyList<PrintTask> tasks, PrintOptions opt,
        IProgress<JobUpdate> progress, CancellationToken ct, CoverPairJob? coverPair = null,
        CoverPairPlan? coverPageSequence = null)
    {
        var tcs = new TaskCompletionSource<PrintSummary>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { tcs.SetResult(RunCore(tasks, opt, progress, ct, coverPair, coverPageSequence)); }
            catch (Exception ex) { tcs.SetException(ex); }
        })
        { IsBackground = true, Name = "DocxPrint.Engine" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return tcs.Task;
    }

    private static PrintSummary RunCore(IReadOnlyList<PrintTask> tasks, PrintOptions opt,
        IProgress<JobUpdate> progress, CancellationToken ct, CoverPairJob? coverPair = null,
        CoverPairPlan? coverPageSequence = null)
    {
        var total = Stopwatch.StartNew();
        int ok = 0, failed = 0, skipped = 0, consecutiveFailures = 0;
        int? partialTaskIndex = null;
        int? partialCoverSent = null, partialContentSent = null;

        var needWord = coverPair is not null || coverPageSequence is not null ||
                       tasks.Any(t => PrintFileKinds.TryGetKind(t.Path, out var kind) && kind == PrintFileKind.Word);
        var wordProgId = ExternalTools.ResolveWordProgId(opt.WordProgId);
        var wordProcess = ExternalTools.ResolveWordProcessName(opt.WordProcessName, wordProgId);
        var wordLabel = ExternalTools.WordDisplayName(wordProgId);
        if (needWord && Type.GetTypeFromProgID(wordProgId) is null)
            throw new InvalidOperationException($"没有找到 {ExternalTools.WordDisplayName(wordProgId)}（{wordProgId}），无法打印 docx；请检查 设置 → 外部工具。");

        dynamic? app = null;
        var ownsInstance = false;
        var ownedWpsPids = new HashSet<int>();
        string? originalActivePrinter = null;
        var restoreOriginalPrinter = false;

        // 卡死看门狗：WPS 弹模态框时 COM 调用会一直不返回，只能杀掉我们自己的 WPS 让调用抛异常。
        // 保留现有覆盖范围：只保护已 Arm 的打印流程，不扩大到 CreateApp、ActivePrinter、Quit/FinalReleaseComObject 等启动/收尾 COM 调用。
        using var watchdog = new HangWatchdog(opt.HangSeconds);
        watchdog.Arm(new HashSet<int>(), canKill: false);

        // 混合批次里只有遇到 Word 文件才启动 WPS 文字；纯表格/PDF 批次不拉起 WPS 文字。
        void EnsureWordApp()
        {
            if (app is not null) return;
            var before = SnapshotProcessPids(wordProcess);
            app = CreateApp(wordProgId, out _);
            ownedWpsPids = SnapshotProcessPids(wordProcess).Where(id => !before.Contains(id)).ToHashSet();
            // 读不到文档数时按“用户正在使用”处理，宁可少杀也不误杀
            int preExistingDocs;
            try { preExistingDocs = (int)app.Documents.Count; }
            catch { preExistingDocs = 1; }
            ownsInstance = preExistingDocs == 0 && ownedWpsPids.Count > 0;
            originalActivePrinter = null;
            restoreOriginalPrinter = false;
            if (ownsInstance)
            {
                ConfigureOwnedWordApp(app);
            }
            else if (!TryGetActivePrinter(app, out originalActivePrinter))
            {
                throw new InvalidOperationException(
                    $"无法读取现有 {wordLabel} 实例的当前打印机，不能安全复用；请关闭 {wordLabel} 后重试。");
            }
            else
            {
                restoreOriginalPrinter = true;
            }
            if (!TrySetPrinter(app, opt))
                throw new InvalidOperationException($"无法把 {ExternalTools.WordDisplayName(wordProgId)} 的打印机切换为「{opt.PrinterName}」。");
            watchdog.Arm(ownedWpsPids, ownsInstance);
        }

        // 重启后的实例先按新 PID 判定自有，再决定是否隐藏/关闭告警、是否允许看门狗强杀以及最终是否 Quit。
        void AdoptRestartedWordApp(RestartResult restarted)
        {
            if (restarted.App is null)
                throw new InvalidOperationException(restarted.Error ?? "WPS 重启失败，已中止。");
            app = restarted.App;
            ownedWpsPids = restarted.Pids;
            ownsInstance = restarted.Pids.Count > 0;
            originalActivePrinter = null;
            restoreOriginalPrinter = false;
            if (ownsInstance)
            {
                ConfigureOwnedWordApp(app);
            }
            else if (!TryGetActivePrinter(app, out originalActivePrinter))
            {
                throw new InvalidOperationException(
                    $"无法读取重启后的 {wordLabel} 实例的当前打印机，不能安全复用，已中止。");
            }
            else
            {
                restoreOriginalPrinter = true;
            }
            watchdog.Arm(restarted.Pids, ownsInstance);
            if (!TrySetPrinter(app, opt))
                throw new InvalidOperationException("WPS 重启后无法设置打印机，已中止。");
        }

        try
        {
            if (coverPair is not null)
            {
                EnsureWordApp();
                var sw = Stopwatch.StartNew();
                var cover = new WordDocSlot(coverPair.CoverPath);
                var content = new WordDocSlot(coverPair.ContentPath);
                string? pairError = null;

                void CloseSlot(WordDocSlot slot)
                {
                    if (slot.Doc is null) return;
                    try { slot.Doc.Close(0); } catch { }
                    try { Marshal.FinalReleaseComObject((object)slot.Doc); } catch { }
                    slot.Doc = null;
                }

                void CloseSlots()
                {
                    CloseSlot(cover);
                    CloseSlot(content);
                }

                bool OpenSlot(WordDocSlot slot)
                {
                    if (slot.Doc is not null) return true;
                    try
                    {
                        watchdog.Beat();
                        slot.Doc = app!.Documents.Open(slot.Path, false, true, false);
                        watchdog.Beat();
                        slot.Pages = 0;
                        try
                        {
                            var p = (int)slot.Doc.ComputeStatistics(2);
                            if (p > 0) slot.Pages = p;
                        }
                        catch { }
                        watchdog.Beat();
                        return true;
                    }
                    catch (Exception ex)
                    {
                        pairError = ex.Message;
                        CloseSlot(slot);
                        return false;
                    }
                }

                void RestartPairIfNeeded()
                {
                    if (!watchdog.Fired) return;
                    progress.Report(new JobUpdate(coverPair.CoverIndex, JobState.Printing, cover.Pages, TimeSpan.Zero,
                        $"{wordLabel} 超过 {opt.HangSeconds}s 无响应，已强制重启，正在重试…"));
                    CloseSlots();
                    var restarted = RestartApp(app, wordProgId, wordProcess);
                    AdoptRestartedWordApp(restarted);
                }

                void ReportPairTerminal(JobState state, string? message)
                {
                    progress.Report(new JobUpdate(coverPair.CoverIndex, state, cover.Pages, sw.Elapsed, message));
                    progress.Report(new JobUpdate(coverPair.ContentIndex, state, content.Pages, sw.Elapsed, message));
                }

                var opened = false;
                if (!ct.IsCancellationRequested)
                {
                    for (var attempt = 1; attempt <= 2 && !opened; attempt++)
                    {
                        if (ct.IsCancellationRequested) break;
                        pairError = null;
                        if (OpenSlot(cover) && OpenSlot(content))
                        {
                            opened = true;
                            break;
                        }
                        CloseSlots();
                        RestartPairIfNeeded();
                    }
                }

                if (!opened)
                {
                    CloseSlots();
                    if (ct.IsCancellationRequested)
                    {
                        skipped += 2;
                        ReportPairTerminal(JobState.Skipped, "已取消");
                    }
                    else
                    {
                        failed += 2;
                        ReportPairTerminal(JobState.Failed, pairError ?? "无法打开双文件文档。");
                    }
                    return new PrintSummary(ok, failed, skipped, total.Elapsed);
                }

                if (cover.Pages <= 0 || content.Pages <= 0)
                {
                    var detail = cover.Pages <= 0
                        ? "无法读取封皮文档页数，不能按封面/内容双文件分打。"
                        : "无法读取内容文档页数，不能按封面/内容双文件分打。";
                    failed += 2;
                    CloseSlots();
                    ReportPairTerminal(JobState.Failed, detail);
                    return new PrintSummary(ok, failed, skipped, total.Elapsed);
                }

                if (ct.IsCancellationRequested)
                {
                    CloseSlots();
                    skipped += 2;
                    ReportPairTerminal(JobState.Skipped, "已取消");
                    return new PrintSummary(ok, failed, skipped, total.Elapsed);
                }

                progress.Report(new JobUpdate(coverPair.CoverIndex, JobState.Printing, cover.Pages, sw.Elapsed, null));
                progress.Report(new JobUpdate(coverPair.ContentIndex, JobState.Printing, content.Pages, sw.Elapsed, null));

                var coverSent = 0;
                var contentSent = 0;
                var failedStep = false;
                var interrupted = string.Empty;   // "stop" / "drain"
                var steps = coverPair.Plan.Steps;
                for (var si = 0; si < steps.Count && !failedStep && interrupted.Length == 0; si++)
                {
                    if (ct.IsCancellationRequested) { interrupted = "stop"; break; }
                    var step = steps[si];
                    var isCover = step.Role == CoverFileRole.Cover;
                    var slot = isCover ? cover : content;
                    var rowIndex = isCover ? coverPair.CoverIndex : coverPair.ContentIndex;
                    var sent = false;
                    for (var attempt = 1; attempt <= 2 && !sent; attempt++)
                    {
                        if (slot.Doc is null && !OpenSlot(slot))
                        {
                            CloseSlot(slot);
                            RestartPairIfNeeded();
                            continue;
                        }
                        try
                        {
                            progress.Report(new JobUpdate(rowIndex, JobState.Printing, slot.Pages, sw.Elapsed,
                                attempt == 1 ? null : "重试一次…"));
                            watchdog.Beat();
                            // 整份、逐份排列（Collate=true）：封皮/内容各自整份连续重复。
                            slot.Doc!.PrintOut(false, false, 0, "", "", "", 0, step.Copies, "", 0, false, true);
                            watchdog.Beat();
                            sent = true;
                        }
                        catch (Exception ex)
                        {
                            pairError = ex.Message;
                            CloseSlot(slot);
                            RestartPairIfNeeded();
                        }
                    }
                    if (!sent)
                    {
                        failedStep = true;
                        break;
                    }
                    if (isCover) coverSent += step.Copies;
                    else contentSent += step.Copies;

                    // 双文件分套默认每一步都先等队列清空，再按间隔等待下一步（避免老固件短时间连收多个作业）。
                    if (si < steps.Count - 1)
                    {
                        if (opt.CoverPairWaitDrainEachStep)
                        {
                            var drainedThis = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                            if (ct.IsCancellationRequested) { interrupted = "stop"; break; }
                            if (drainedThis != DrainOutcome.Drained) { interrupted = "drain"; break; }
                        }
                        if (opt.CoverPairStepIntervalMs > 0)
                        {
                            var nextStep = steps[si + 1];
                            var nextIsCover = nextStep.Role == CoverFileRole.Cover;
                            var nextRow = nextIsCover ? coverPair.CoverIndex : coverPair.ContentIndex;
                            var nextPages = nextIsCover ? cover.Pages : content.Pages;
                            var sec = (opt.CoverPairStepIntervalMs / 1000.0)
                                .ToString("0.###", CultureInfo.InvariantCulture) + "s";
                            progress.Report(new JobUpdate(nextRow, JobState.Printing, nextPages, sw.Elapsed,
                                $"间隔等待 {sec}…"));
                            if (!SleepMilliseconds(opt.CoverPairStepIntervalMs, ct, watchdog))
                            {
                                interrupted = "stop";
                                break;
                            }
                        }
                    }
                }
                CloseSlots();
                var partialCover = coverSent;
                var partialContent = contentSent;

                if (failedStep || interrupted.Length > 0)
                {
                    string detail;
                    if (failedStep)
                    {
                        detail = $"双文件分套中断：已送封皮 {coverSent}/{coverPair.Plan.CoverCopies} 份、内容 {contentSent}/{coverPair.Plan.ContentCopies} 份";
                        if (!string.IsNullOrEmpty(pairError)) detail += "；错误：" + pairError;
                        var drainedPartial = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                        if (drainedPartial == DrainOutcome.TimedOut) detail += $"；队列 {opt.TimeoutSec}s 未清空";
                        detail += "（请检查打印机/队列后手动补打剩余份数）";
                    }
                    else if (interrupted == "drain")
                    {
                        detail = $"双文件分套中断：某一步送印后队列 {opt.TimeoutSec}s 未清空（已送封皮 {coverSent}/{coverPair.Plan.CoverCopies} 份、内容 {contentSent}/{coverPair.Plan.ContentCopies} 份）；请检查打印机/队列后手动补打剩余份数。";
                    }
                    else
                    {
                        detail = $"已请求停止：双文件分套已送封皮 {coverSent}/{coverPair.Plan.CoverCopies} 份、内容 {contentSent}/{coverPair.Plan.ContentCopies} 份，后续未送（已送出作业仍会打印；请检查队列后手动补打剩余份数）。";
                    }
                    failed += 2;
                    ReportPairTerminal(JobState.Failed, detail);
                    return new PrintSummary(ok, failed, skipped, total.Elapsed, partialCover, partialContent);
                }

                var drained = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                if (ct.IsCancellationRequested)
                {
                    failed += 2;
                    ReportPairTerminal(JobState.Failed,
                        "已请求停止：双文件分套的全部步骤已送出，但未确认本机队列清空（已送出作业仍会打印；请检查打印机/队列，未自动清空）。");
                    return new PrintSummary(ok, failed, skipped, total.Elapsed, partialCover, partialContent);
                }
                var warn = QueueDrain.DescribeFinalWarning(drained, opt.TimeoutSec);
                ok += 2;
                progress.Report(new JobUpdate(coverPair.CoverIndex, JobState.Done, cover.Pages, sw.Elapsed, warn));
                progress.Report(new JobUpdate(coverPair.ContentIndex, JobState.Done, content.Pages, sw.Elapsed, warn));
                return new PrintSummary(ok, failed, skipped, total.Elapsed);
            }

            for (var ti = 0; ti < tasks.Count; ti++)
            {
                var task = tasks[ti];
                var hasLaterTasks = ti < tasks.Count - 1;
                if (ct.IsCancellationRequested)
                {
                    skipped++;
                    progress.Report(new JobUpdate(task.Index, JobState.Skipped, 0, TimeSpan.Zero, "已取消"));
                    continue;
                }

                if (coverPageSequence is not null &&
                    !(PrintFileKinds.TryGetKind(task.Path, out var sequenceKind) && sequenceKind == PrintFileKind.Word))
                {
                    failed++;
                    progress.Report(new JobUpdate(task.Index, JobState.Failed, 0, TimeSpan.Zero,
                        "同文档顺序模板仅支持 Word 文档。"));
                    continue;
                }

                if (PrintFileKinds.TryGetKind(task.Path, out var fileKind) && fileKind != PrintFileKind.Word)
                {
                    var hadWordApp = app is not null;
                    if (hadWordApp) watchdog.Disarm();
                    TaskOutcome outcome;
                    try { outcome = RunNonWordTask(task, fileKind, opt, progress, ct, hasLaterTasks); }
                    finally
                    {
                        if (hadWordApp && app is not null) watchdog.Arm(ownedWpsPids, ownsInstance);
                    }
                    switch (outcome.State)
                    {
                        case JobState.Done:
                            ok++;
                            consecutiveFailures = 0;
                            progress.Report(new JobUpdate(task.Index, JobState.Done, outcome.Pages, outcome.Elapsed, outcome.Message));
                            break;
                        case JobState.Failed:
                            failed++;
                            consecutiveFailures++;
                            progress.Report(new JobUpdate(task.Index, JobState.Failed, outcome.Pages, outcome.Elapsed, outcome.Message));
                            Thread.Sleep(500);
                            if (consecutiveFailures >= 3)
                                throw new InvalidOperationException("连续 3 份失败，已中止。请检查 WPS/PDF 工具是否正常、文件是否损坏。");
                            break;
                        default:
                            skipped++;
                            progress.Report(new JobUpdate(task.Index, JobState.Skipped, outcome.Pages, outcome.Elapsed, "已取消"));
                            break;
                    }
                    continue;
                }

                EnsureWordApp();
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
                        $"{wordLabel} 超过 {opt.HangSeconds}s 无响应，已强制重启，正在重试…"));

                    var restarted = RestartApp(app, wordProgId, wordProcess);
                    AdoptRestartedWordApp(restarted);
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

                if (coverPageSequence is not null)
                {
                    // 同一文档的顺序模板：皮 = 第 1 页（封皮），内 = 第 2 页到末页（内容）。
                    // 与双文件分套相同的安全节奏：默认每步先等本机队列清空，再等 CoverPairStepIntervalMs。
                    var sequenceSteps = coverPageSequence.Steps;
                    if (pages < 2)
                    {
                        CloseDoc();
                        failed++;
                        progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed,
                            "文档只有 1 页，无法按同文档顺序模板区分封皮（第 1 页）和内容（第 2 页起）；至少需要 2 页。"));
                        continue;
                    }
                    if (ct.IsCancellationRequested)
                    {
                        CloseDoc();
                        skipped++;
                        progress.Report(new JobUpdate(task.Index, JobState.Skipped, pages, sw.Elapsed, "已取消"));
                        continue;
                    }

                    var seqCoverSent = 0;
                    var seqContentSent = 0;
                    var seqFailed = false;
                    var seqInterrupted = string.Empty;
                    for (var si = 0; si < sequenceSteps.Count && !seqFailed && seqInterrupted.Length == 0; si++)
                    {
                        if (ct.IsCancellationRequested) { seqInterrupted = "stop"; break; }
                        var step = sequenceSteps[si];
                        var isCover = step.Role == CoverFileRole.Cover;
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
                                progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                                    attempt == 1 ? null : "重试一次…"));
                                watchdog.Beat();
                                var (range, from, to) = isCover
                                    ? MapPageRange(PageRange.Exact(1, 1))
                                    : MapPageRange(PageRange.Exact(2, pages));
                                // 一份“内”= 第 2 页到末页整段；多份时按套逐份（Collate=true）。
                                doc!.PrintOut(false, false, range, "", from, to, 0, step.Copies, "", 0, false, true);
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
                        if (!sent)
                        {
                            seqFailed = true;
                            break;
                        }
                        if (isCover) seqCoverSent += step.Copies;
                        else seqContentSent += step.Copies;

                        if (si < sequenceSteps.Count - 1)
                        {
                            if (opt.CoverPairWaitDrainEachStep)
                            {
                                var drainedThis = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                                if (ct.IsCancellationRequested) { seqInterrupted = "stop"; break; }
                                if (drainedThis != DrainOutcome.Drained) { seqInterrupted = "drain"; break; }
                            }
                            if (opt.CoverPairStepIntervalMs > 0)
                            {
                                var sec = (opt.CoverPairStepIntervalMs / 1000.0)
                                    .ToString("0.###", CultureInfo.InvariantCulture) + "s";
                                progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                                    $"间隔等待 {sec}…"));
                                if (!SleepMilliseconds(opt.CoverPairStepIntervalMs, ct, watchdog))
                                {
                                    seqInterrupted = "stop";
                                    break;
                                }
                            }
                        }
                    }
                    CloseDoc();

                    if (seqFailed || seqInterrupted.Length > 0)
                    {
                        string detail;
                        if (seqFailed)
                        {
                            detail = $"同文档顺序模板中断：已送封皮 {seqCoverSent}/{coverPageSequence.CoverCopies} 份、内容 {seqContentSent}/{coverPageSequence.ContentCopies} 份";
                            if (!string.IsNullOrEmpty(error)) detail += "；错误：" + error;
                            var drainedPartial = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                            if (drainedPartial == DrainOutcome.TimedOut) detail += $"；队列 {opt.TimeoutSec}s 未清空";
                            detail += "（请检查打印机/队列后手动补打剩余份数）";
                        }
                        else if (seqInterrupted == "drain")
                        {
                            detail = $"同文档顺序模板中断：某一步送印后队列 {opt.TimeoutSec}s 未清空（已送封皮 {seqCoverSent}/{coverPageSequence.CoverCopies} 份、内容 {seqContentSent}/{coverPageSequence.ContentCopies} 份）；请检查打印机/队列后手动补打剩余份数。";
                        }
                        else
                        {
                            detail = $"已请求停止：同文档顺序模板已送封皮 {seqCoverSent}/{coverPageSequence.CoverCopies} 份、内容 {seqContentSent}/{coverPageSequence.ContentCopies} 份，后续未送（已送出作业仍会打印；请检查队列后手动补打剩余份数）。";
                        }
                        failed++;
                        if (partialTaskIndex is null)
                        {
                            partialTaskIndex = task.Index;
                            partialCoverSent = seqCoverSent;
                            partialContentSent = seqContentSent;
                        }
                        progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed, detail));
                        continue;
                    }

                    var seqDrained = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                    if (ct.IsCancellationRequested)
                    {
                        failed++;
                        progress.Report(new JobUpdate(task.Index, JobState.Failed, pages, sw.Elapsed,
                            "已请求停止：同文档顺序模板的全部步骤已送出，但未确认本机队列清空（已送出作业仍会打印；请检查打印机/队列，未自动清空）。"));
                        continue;
                    }
                    ok++;
                    consecutiveFailures = 0;
                    var sequenceWarn = QueueDrain.DescribeFinalWarning(seqDrained, opt.TimeoutSec);
                    progress.Report(new JobUpdate(task.Index, JobState.Done, pages, sw.Elapsed, sequenceWarn));
                    continue;
                }

                // 2) 解析打印计划。校验失败属于规则/文档问题，不算 WPS 故障，不触发连续失败中止。
                var plan = PrintPlanBuilder.Build(task.Rule, pages, opt.Copies, opt.Pages, opt.IntervalSec, perCopyJobs: false, out var planError);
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

                // 3) 按计划顺序提交所有段。
                //    封面类：段间不等待、不检查取消（已开始的这份要送完）。
                //    日常且设置了间隔（PaceBetweenSegments）：每段是一份/一个作业，送印后先等队列，再等待指定秒数。
                var submitted = 0;
                var drainTimedOut = false;
                var drainCancelled = false;
                var paced = plan.PaceBetweenSegments;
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

                    if (paced)
                    {
                        var drainedThis = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);
                        if (drainedThis == DrainOutcome.Cancelled)
                        {
                            drainCancelled = true;
                            break;
                        }
                        if (drainedThis == DrainOutcome.TimedOut)
                        {
                            drainTimedOut = true;
                            if (s < plan.Segments.Count - 1) break;
                        }
                        if (s < plan.Segments.Count - 1 || hasLaterTasks)
                        {
                            progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                                $"间隔等待 {opt.IntervalSec}s…"));
                            if (!SleepInterval(opt.IntervalSec, ct, watchdog)) break;
                        }
                    }
                }

                CloseDoc();

                // 4) 一段都没送出
                if (submitted == 0)
                {
                    ReportNoSegmentSent();
                    continue;
                }

                // 已送出的段仍需等队列排空，保持与下一行串行；设了间隔时每段后面已经等过队列。
                var drained = paced
                    ? (drainCancelled ? DrainOutcome.Cancelled : drainTimedOut ? DrainOutcome.TimedOut : DrainOutcome.Drained)
                    : WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, watchdog, opt.QueueGraceMs, opt.QueuePollMs);

                if (submitted == plan.Segments.Count)
                {
                    ok++;
                    consecutiveFailures = 0;
                    progress.Report(new JobUpdate(task.Index, JobState.Done, pages, sw.Elapsed,
                        QueueDrain.DescribeFinalWarning(drained, opt.TimeoutSec)));
                }
                else
                {
                    // 部分送出：不自动重打整行（会重复已送出的封皮），提示手动处理。
                    failed++;
                    consecutiveFailures++;
                    var pageGrouped = task.Rule is { Mode: PrintMode.PageGroupedCover };
                    string detail;
                    if (paced)
                        detail = ct.IsCancellationRequested
                            ? $"已送出 {submitted}/{plan.Segments.Count} 份，后续已按「停止」取消（请手动补打剩余份数）"
                            : $"已送出 {submitted}/{plan.Segments.Count} 份，后续未送";
                    else
                        detail = plan.Segments.Count == 2 && submitted == 1
                            ? (pageGrouped ? "封皮已送出，内容未送出" : "封面已送出，整份未送出")
                            : $"已送出 {submitted}/{plan.Segments.Count} 段，后续未送";
                    if (drained == DrainOutcome.TimedOut) detail += $"；队列 {opt.TimeoutSec}s 未清空";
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
            try
            {
                if (app is not null && !ownsInstance && restoreOriginalPrinter && !string.IsNullOrEmpty(originalActivePrinter))
                    app.ActivePrinter = originalActivePrinter;
            }
            catch { }
            try { if (app is not null && ownsInstance) app.Quit(); } catch { }
            try { if (app is not null) Marshal.FinalReleaseComObject((object)app); } catch { }
        }

        return new PrintSummary(ok, failed, skipped, total.Elapsed, partialCoverSent, partialContentSent, partialTaskIndex);
    }

    private sealed record TaskOutcome(JobState State, int Pages, TimeSpan Elapsed, string? Message);

    private sealed class WordDocSlot
    {
        public WordDocSlot(string path) => Path = path;
        public string Path { get; }
        public dynamic? Doc { get; set; }
        public int Pages { get; set; }
    }

    /// <summary>
    /// 表格（xlsx/xls）走 WPS 表格直接 PrintOut；PDF 走默认 PDF-XChange Editor。
    /// 这里处理 PDF：设了间隔时每份单独调用；没设间隔时按安全长度分批，每批用多段 pages + 重复文件路径输出该批份数。
    /// </summary>
    private static TaskOutcome RunNonWordTask(PrintTask task, PrintFileKind kind, PrintOptions opt,
        IProgress<JobUpdate> progress, CancellationToken ct, bool hasLaterTasks)
    {
        if (kind == PrintFileKind.Spreadsheet)
            return RunSpreadsheetTask(task, opt, progress, ct, hasLaterTasks);

        var sw = Stopwatch.StartNew();
        var pdfPath = task.Path;
        var pages = 0;
        string? error = null;
        using var idleWatchdog = new HangWatchdog(opt.HangSeconds);
        idleWatchdog.Arm(new HashSet<int>(), canKill: false);
        try
        {
            if (ct.IsCancellationRequested) return new TaskOutcome(JobState.Skipped, 0, sw.Elapsed, "已取消");
            if (task.Rule is { SplitCover: true })
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed, "封面/内容分打和封皮按页分打目前只支持 docx 文档。");

            progress.Report(new JobUpdate(task.Index, JobState.Printing, 0, TimeSpan.Zero, "正在送印…"));

            if (!PdfPageCounter.TryGetPageCount(pdfPath, out pages, out var pageError))
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed, pageError ?? "无法读取 PDF 页数");

            if (opt.Copies < 1) return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, "份数必须大于 0。");
            var ranges = PrintPlanBuilder.ParsePageRanges(opt.Pages, pages, out var rangeError);
            if (ranges is null)
                return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, rangeError ?? "页码范围无效");

            var editor = PdfXChangeCli.FindEditorPath(opt.PdfEditorPath);
            if (editor is null)
                return new TaskOutcome(JobState.Failed, pages, sw.Elapsed,
                    "没有找到 PDF-XChange Editor，无法打印 PDF；请检查 设置 → 外部工具 中的 PDF 路径。");

            progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed, "正在送印…"));
            var paced = opt.IntervalSec > 0;
            // 设了间隔：每份一次调用（pages 可带多段），等队列清空 + 间隔再送下一份。
            // 没设间隔：按命令行安全长度分批，每批重复文件路径参数输出该批份数，全部批次成功才算完成，避免每份都等 PDF 工具冷启动。
            var totalCopies = opt.Copies;
            IReadOnlyList<PdfArgumentBatch> batches;
            string? batchError;
            if (paced)
            {
                // 每份单独调用，但先复用分批校验确认单份参数不会超长。
                if (!PdfXChangeCli.TryBuildArgumentBatches(opt.PrinterName, pdfPath, pages, ranges, 1,
                        out batches, out batchError))
                    return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, batchError ?? "PDF 打印命令过长。");
            }
            else if (!PdfXChangeCli.TryBuildArgumentBatches(opt.PrinterName, pdfPath, pages, ranges, totalCopies,
                         out batches, out batchError))
            {
                return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, batchError ?? "PDF 打印命令过长。");
            }

            var jobCount = paced ? totalCopies : batches.Count;
            var submittedCopies = 0;
            var submittedBatches = 0;
            var drainTimedOut = false;
            var drainCancelled = false;
            for (var s = 0; s < jobCount; s++)
            {
                if (ct.IsCancellationRequested) break;
                var batch = paced ? batches[0] : batches[s];
                var copiesThisJob = paced ? 1 : batch.Copies;
                var sent = false;
                for (var attempt = 1; attempt <= 2 && !sent; attempt++)
                {
                    if (ct.IsCancellationRequested) break;
                    progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                        attempt == 1 ? "正在送印…" : "重试一次…"));
                    var (ok, message, canceled) = RunPdfEditor(editor, pdfPath, opt, ranges, pages, copiesThisJob, ct, idleWatchdog,
                        batch.Arguments);
                    if (canceled) { error = "已取消"; break; }
                    if (ok) { sent = true; error = null; }
                    else error = message;
                }
                if (!sent) break;
                submittedCopies += copiesThisJob;
                submittedBatches++;

                if (paced)
                {
                    var drainedThis = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, idleWatchdog, opt.QueueGraceMs, opt.QueuePollMs);
                    if (drainedThis == DrainOutcome.Cancelled)
                    {
                        drainCancelled = true;
                        break;
                    }
                    if (drainedThis == DrainOutcome.TimedOut)
                    {
                        drainTimedOut = true;
                        if (s < jobCount - 1) break;
                    }
                    if (s < jobCount - 1 || hasLaterTasks)
                    {
                        progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                            $"间隔等待 {opt.IntervalSec}s…"));
                        if (!SleepInterval(opt.IntervalSec, ct, idleWatchdog)) break;
                    }
                }
            }

            if (submittedCopies == 0)
                return ct.IsCancellationRequested
                    ? new TaskOutcome(JobState.Skipped, pages, sw.Elapsed, "已取消")
                    : new TaskOutcome(JobState.Failed, pages, sw.Elapsed, error ?? "未知错误");

            var drained = paced
                ? (drainCancelled ? DrainOutcome.Cancelled : drainTimedOut ? DrainOutcome.TimedOut : DrainOutcome.Drained)
                : WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, idleWatchdog, opt.QueueGraceMs, opt.QueuePollMs);
            if (submittedCopies == totalCopies)
                return new TaskOutcome(JobState.Done, pages, sw.Elapsed,
                    QueueDrain.DescribeFinalWarning(drained, opt.TimeoutSec));

            var delivered = $"已送出 {submittedCopies}/{totalCopies} 份";
            if (!paced) delivered += $"（{submittedBatches}/{batches.Count} 批）";
            var detail = ct.IsCancellationRequested
                ? delivered + "，后续已按「停止」取消（请手动补打剩余份数）"
                : delivered + "，后续未送";
            if (drained == DrainOutcome.TimedOut) detail += $"；队列 {opt.TimeoutSec}s 未清空";
            if (!string.IsNullOrEmpty(error)) detail += "；错误：" + error;
            detail += "（请检查打印机/队列后手动补打）";
            return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, detail);
        }
        catch (Exception ex)
        {
            return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, ex.Message);
        }
    }

    private static (bool Ok, string? Error, bool Canceled) RunPdfEditor(string editorPath, string pdfPath, PrintOptions opt,
        IReadOnlyList<PageRange> ranges, int pages, int copies, CancellationToken ct, HangWatchdog watchdog,
        string? prebuiltArguments = null)
    {
        try
        {
            var psi = prebuiltArguments is null
                ? PdfXChangeCli.BuildStartInfo(editorPath, pdfPath, opt.PrinterName, pages, ranges, copies)
                : PdfXChangeCli.BuildStartInfo(editorPath, prebuiltArguments);
            using var proc = new Process { StartInfo = psi };
            if (!proc.Start()) return (false, "无法启动 PDF-XChange Editor。", false);
            var timeoutMs = Math.Clamp(opt.TimeoutSec, 10, 60) * 1000;
            var sw = Stopwatch.StartNew();
            while (!proc.WaitForExit(100))
            {
                watchdog.Beat();
                if (ct.IsCancellationRequested)
                {
                    try { proc.Kill(entireProcessTree: true); } catch { }
                    return (false, "已取消", true);
                }
                if (sw.ElapsedMilliseconds > timeoutMs)
                {
                    try { proc.Kill(entireProcessTree: true); } catch { }
                    return (false, $"PDF 工具超过 {timeoutMs / 1000}s 未完成打印。", false);
                }
            }
            watchdog.Beat();
            return proc.ExitCode == 0 ? (true, null, false) : (false, $"PDF 工具退出码 {proc.ExitCode}。", false);
        }
        catch (Exception ex)
        {
            return (false, "启动 PDF 打印失败：" + ex.Message, false);
        }
    }

    /// <summary>
    /// Excel（xlsx/xls）直接打印：WPS 表格只读打开 → 设置 ActivePrinter 的 NeXX 别名 → 按工作表序号整表 Worksheet.PrintOut。
    /// 表格不计物理打印页：页范围=工作表序号，列表页数列显示工作表数；每份内按所选工作表升序打印。
    /// 重点：ET 的 Copies 参数在 priPrinter 上实测只出一份，因此每份/每张工作表都是一次 Copies=1 的 PrintOut，
    /// 且显式 From=1 To=该表 PageSetup.Pages.Count（仅内部使用）+ 显式 ActivePrinter，避免纸张/份数异常。
    /// </summary>
    private static TaskOutcome RunSpreadsheetTask(PrintTask task, PrintOptions opt,
        IProgress<JobUpdate> progress, CancellationToken ct, bool hasLaterTasks)
    {
        var sw = Stopwatch.StartNew();
        var pages = 0;
        string? error = null;
        using var wd = new HangWatchdog(opt.HangSeconds);
        wd.Arm(new HashSet<int>(), canKill: false);
        dynamic? et = null;
        dynamic? wb = null;
        var owns = false;
        string? originalActivePrinter = null;
        var sheetLabel = ExternalTools.SpreadsheetDisplayName(
            ExternalTools.ResolveSpreadsheetProgId(opt.SpreadsheetProgId));
        try
        {
            if (ct.IsCancellationRequested) return new TaskOutcome(JobState.Skipped, 0, sw.Elapsed, "已取消");
            if (task.Rule is { SplitCover: true })
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed, "封面/内容分打和封皮按页分打目前只支持 docx 文档。");

            var sheetProgId = ExternalTools.ResolveSpreadsheetProgId(opt.SpreadsheetProgId);
            var sheetProcess = ExternalTools.ResolveSpreadsheetProcessName(opt.SpreadsheetProcessName, sheetProgId);
            var prog = Type.GetTypeFromProgID(sheetProgId);
            if (prog is null)
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed,
                    $"没有找到 {sheetLabel}（{sheetProgId}），无法打印表格；请检查 设置 → 外部工具。");
            if (!WpsSpreadsheetPrint.TryGetActivePrinter(opt.PrinterName, sheetProgId, out var activePrinter, out var printerError))
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed, printerError ?? $"无法切换 {sheetLabel} 的打印机。");

            progress.Report(new JobUpdate(task.Index, JobState.Printing, 0, TimeSpan.Zero, "正在送印…"));
            var before = SnapshotProcessPids(sheetProcess);
            et = Activator.CreateInstance(prog)!;
            var pids = SnapshotProcessPids(sheetProcess).Where(id => !before.Contains(id)).ToHashSet();
            int preExisting;
            try { preExisting = (int)et.Workbooks.Count; } catch { preExisting = 1; }
            owns = preExisting == 0 && pids.Count > 0;
            if (owns)
            {
                try { et.Visible = false; } catch { }
                try { et.DisplayAlerts = false; } catch { }
                try { et.ScreenUpdating = false; } catch { }
                try { et.AutomationSecurity = 3; } catch { } // msoAutomationSecurityForceDisable
            }
            else if (!TryGetActivePrinter(et, out originalActivePrinter))
            {
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed,
                    $"无法读取现有 {sheetLabel} 实例的当前打印机，不能安全复用；请关闭 {sheetLabel} 后重试。");
            }
            wd.Arm(pids, canKill: owns && pids.Count > 0);
            wd.Beat();

            progress.Report(new JobUpdate(task.Index, JobState.Printing, 0, sw.Elapsed, "正在打开表格…"));
            wb = et.Workbooks.Open(task.Path, 0, true); // UpdateLinks=0, ReadOnly=true
            wd.Beat();
            // 表格不按物理打印页计数：列表显示/校验都用工作表数，页范围也是工作表序号。
            pages = (int)wb.Worksheets.Count;
            if (pages <= 0)
                return new TaskOutcome(JobState.Failed, 0, sw.Elapsed, "无法读取工作表数量（工作簿可能没有工作表）。");
            var worksheetJobs = WpsSpreadsheetPrint.BuildWorksheetJobs(pages, opt.Copies, opt.Pages, out var jobError);
            if (worksheetJobs is null)
                return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, jobError ?? "工作表范围无效");

            try { et.ActivePrinter = activePrinter; }
            catch (Exception ex)
            {
                return new TaskOutcome(JobState.Failed, pages, sw.Elapsed,
                    $"无法把 {sheetLabel} 的打印机切换为「{opt.PrinterName}」：{ex.Message}");
            }
            wd.Beat();
            if (ct.IsCancellationRequested)
                return new TaskOutcome(JobState.Skipped, pages, sw.Elapsed, "已取消");

            progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed, "正在送印…"));
            var submitted = 0;
            var drainTimedOut = false;
            var drainCancelled = false;
            var paced = opt.IntervalSec > 0;
            for (var s = 0; s < worksheetJobs.Count; s++)
            {
                if (ct.IsCancellationRequested) break;
                var sheetIndex = worksheetJobs[s];
                var sent = false;
                for (var attempt = 1; attempt <= 2 && !sent; attempt++)
                {
                    if (ct.IsCancellationRequested) break;
                    progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                        attempt == 1 ? "正在送印…" : "重试一次…"));
                    error = null;
                    try
                    {
                        dynamic? ws = null;
                        try
                        {
                            ws = wb.Worksheets.Item(sheetIndex);
                            wd.Beat();
                            // 整张工作表打印：内部用该表的 PageSetup.Pages.Count，不把它暴露为“页数”；
                            // 显式 From/To + Copies=1，避免无参 PrintOut 的纸张默认和 ET Copies 丢份。
                            var sheetPages = (int)ws.PageSetup.Pages.Count;
                            wd.Beat();
                            ws.PrintOut(1, Math.Max(1, sheetPages), 1, false, activePrinter, false, true);
                            wd.Beat();
                            sent = true;
                        }
                        finally
                        {
                            try { if (ws is not null) Marshal.FinalReleaseComObject((object)ws); } catch { }
                        }
                    }
                    catch (Exception ex)
                    {
                        wd.Beat();
                        error = wd.Fired
                            ? $"{sheetLabel} 超过 {opt.HangSeconds}s 无响应，已强制终止。"
                            : "表格打印失败：" + ex.Message;
                        if (wd.Fired) break;
                    }
                }
                if (!sent) break;
                submitted++;

                if (paced)
                {
                    var drainedThis = WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, wd, opt.QueueGraceMs, opt.QueuePollMs);
                    if (drainedThis == DrainOutcome.Cancelled)
                    {
                        drainCancelled = true;
                        break;
                    }
                    if (drainedThis == DrainOutcome.TimedOut)
                    {
                        drainTimedOut = true;
                        if (s < worksheetJobs.Count - 1) break;
                    }
                    if (s < worksheetJobs.Count - 1 || hasLaterTasks)
                    {
                        progress.Report(new JobUpdate(task.Index, JobState.Printing, pages, sw.Elapsed,
                            $"间隔等待 {opt.IntervalSec}s…"));
                        if (!SleepInterval(opt.IntervalSec, ct, wd)) break;
                    }
                }
            }

            if (submitted == 0)
                return ct.IsCancellationRequested
                    ? new TaskOutcome(JobState.Skipped, pages, sw.Elapsed, "已取消")
                    : new TaskOutcome(JobState.Failed, pages, sw.Elapsed, error ?? "未知错误");

            var drained = paced
                ? (drainCancelled ? DrainOutcome.Cancelled : drainTimedOut ? DrainOutcome.TimedOut : DrainOutcome.Drained)
                : WaitDrain(opt.PrinterName, opt.TimeoutSec, ct, wd, opt.QueueGraceMs, opt.QueuePollMs);
            if (submitted == worksheetJobs.Count)
                return new TaskOutcome(JobState.Done, pages, sw.Elapsed,
                    QueueDrain.DescribeFinalWarning(drained, opt.TimeoutSec));

            var detail = ct.IsCancellationRequested
                ? $"已送出 {submitted}/{worksheetJobs.Count} 个工作表，后续已按「停止」取消（请手动补打剩余部分）"
                : $"已送出 {submitted}/{worksheetJobs.Count} 个工作表，后续未送";
            if (drained == DrainOutcome.TimedOut) detail += $"；队列 {opt.TimeoutSec}s 未清空";
            if (!string.IsNullOrEmpty(error)) detail += "；错误：" + error;
            detail += "（请检查打印机/队列后手动补打）";
            return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, detail);
        }
        catch (Exception ex)
        {
            if (wd.Fired)
                return new TaskOutcome(JobState.Failed, pages, sw.Elapsed,
                    $"{sheetLabel} 超过 {opt.HangSeconds}s 无响应，已强制终止。");
            return new TaskOutcome(JobState.Failed, pages, sw.Elapsed, $"{sheetLabel} 打印失败：" + ex.Message);
        }
        finally
        {
            wd.Disarm();
            try { if (wb is not null) wb.Close(false); } catch { }
            try { if (wb is not null) Marshal.FinalReleaseComObject((object)wb); } catch { }
            try
            {
                if (et is not null && !owns && originalActivePrinter is not null)
                    et.ActivePrinter = originalActivePrinter;
            }
            catch { }
            try { if (owns && et is not null) et.Quit(); } catch { }
            try { if (et is not null) Marshal.FinalReleaseComObject((object)et); } catch { }
        }
    }

    private static bool SleepInterval(int seconds, CancellationToken ct, HangWatchdog watchdog)
    {
        if (seconds <= 0) return !ct.IsCancellationRequested;
        var sw = Stopwatch.StartNew();
        while (sw.Elapsed.TotalSeconds < seconds)
        {
            watchdog.Beat();
            if (ct.IsCancellationRequested) return false;
            if (ct.WaitHandle.WaitOne(100)) return false;
        }
        return !ct.IsCancellationRequested;
    }

    /// <summary>双文件分套的毫秒级步间等待：可被停止打断，并持续喂看门狗避免 WPS 被误判卡死。</summary>
    private static bool SleepMilliseconds(int milliseconds, CancellationToken ct, HangWatchdog watchdog)
    {
        if (milliseconds <= 0) return !ct.IsCancellationRequested;
        var sw = Stopwatch.StartNew();
        while (sw.ElapsedMilliseconds < milliseconds)
        {
            watchdog.Beat();
            if (ct.IsCancellationRequested) return false;
            var remaining = (int)Math.Max(1, milliseconds - sw.ElapsedMilliseconds);
            if (ct.WaitHandle.WaitOne(Math.Min(50, remaining))) return false;
        }
        return !ct.IsCancellationRequested;
    }

    private static HashSet<int> SnapshotProcessPids(string name)
    {
        var set = new HashSet<int>();
        try
        {
            foreach (var p in Process.GetProcessesByName(name))
            {
                try { set.Add(p.Id); }
                catch { }
                finally { p.Dispose(); }
            }
        }
        catch { }
        return set;
    }

    /// <summary>把抽象页码范围映射成 WPS PrintOut 的 Range / From / To。</summary>
    private static (int Range, string From, string To) MapPageRange(PageRange pages)
    {
        if (pages.Kind == PageRangeKind.All) return (0, string.Empty, string.Empty);
        return (3,
            pages.From.ToString(CultureInfo.InvariantCulture),
            pages.To.ToString(CultureInfo.InvariantCulture));
    }

    private static dynamic CreateApp(string progId, out DateTime createdAt)
    {
        createdAt = DateTime.Now;
        var type = Type.GetTypeFromProgID(progId)
                   ?? throw new InvalidOperationException(
                       $"没有找到 {ExternalTools.WordDisplayName(progId)}（{progId}），无法打印 docx；请检查 设置 → 外部工具。");

        // 只创建实例；是否隐藏/关闭告警取决于所有权，由调用方在确认自有后再设置。
        return Activator.CreateInstance(type)!;
    }

    /// <summary>只对确认自有的 Word 实例隐藏窗口并关闭告警，避免改动用户已有实例。</summary>
    private static void ConfigureOwnedWordApp(dynamic app)
    {
        app.Visible = false;
        try { app.DisplayAlerts = 0; } catch { }
    }

    private static bool TryGetActivePrinter(dynamic app, out string? printer)
    {
        printer = null;
        try
        {
            string? current = app.ActivePrinter;
            if (string.IsNullOrWhiteSpace(current)) return false;
            printer = current;
            return true;
        }
        catch { return false; }
    }

    private sealed record RestartResult(object? App, HashSet<int> Pids, string? Error);

    /// <summary>Word 后端被强杀后重建实例；失败返回 App=null，由调用方中止整批。</summary>
    private static RestartResult RestartApp(object? oldApp, string progId, string processName)
    {
        var before = SnapshotProcessPids(processName);
        try { if (oldApp is not null) Marshal.FinalReleaseComObject(oldApp); } catch { }
        try
        {
            var app = CreateApp(progId, out _);
            var pids = SnapshotProcessPids(processName).Where(id => !before.Contains(id)).ToHashSet();
            return new RestartResult(app, pids, null);
        }
        catch (Exception ex)
        {
            return new RestartResult(null, new HashSet<int>(), $"{ExternalTools.WordDisplayName(progId)} 重启失败：{ex.Message}");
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
    /// 等队列排空（实现见 <see cref="QueueDrain"/>）。注意等的是本机整台打印机队列（含其他人的作业）；
    /// 取消返回 <see cref="DrainOutcome.Cancelled"/>，调用方不得把它当成已确认清空。
    /// </summary>
    private static DrainOutcome WaitDrain(string printer, int timeoutSec, CancellationToken ct, HangWatchdog watchdog,
        int graceMs = 2500, int pollMs = 250) =>
        QueueDrain.Wait(timeoutSec, ct, printer, Spooler.GetJobs, watchdog.Beat, graceMs, pollMs);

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
