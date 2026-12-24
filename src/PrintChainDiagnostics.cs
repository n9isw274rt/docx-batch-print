using System.Diagnostics;
using System.Net;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Text;
using Microsoft.Win32;

namespace DocxPrint;

public sealed record ChainNetworkProbe(bool? Ping, bool? Tcp9100, bool? Ipp631, bool? Http80);

/// <summary>只读打印链路诊断：Print Spooler、队列作业、打印机端口、网络端口可达性。不会打印、不修改队列。</summary>
public static class PrintChainDiagnostics
{
    public static async Task<string> DiagnoseAsync(PrinterEntry printer, PrinterStatusSnapshot? snapshot,
        CancellationToken ct = default)
    {
        var spoolerProcesses = Process.GetProcessesByName("spoolsv");
        var spoolerRunning = spoolerProcesses.Length > 0;
        foreach (var process in spoolerProcesses) process.Dispose();
        var start = "未知";
        try
        {
            using var key = Registry.LocalMachine.OpenSubKey(@"SYSTEM\CurrentControlSet\Services\Spooler");
            if (key is not null)
            {
                start = key.GetValue("Start") switch
                {
                    2 => "自动",
                    3 => "手动",
                    4 => "禁用",
                    _ => "未知",
                };
            }
        }
        catch { }

        List<QueuedJob>? jobs = null;
        string? jobsError = null;
        try { jobs = Spooler.GetJobs(printer.Name); }
        catch (Exception ex) { jobsError = ex.Message; }

        ChainNetworkProbe? network = null;
        var hostResolved = !printer.IsVirtual && PrinterStatusProbe.TryResolvePjlHost(printer.Port, out _);
        string host = string.Empty;
        if (!printer.IsVirtual) PrinterStatusProbe.TryResolvePjlHost(printer.Port, out host);
        if (!string.IsNullOrWhiteSpace(host))
        {
            var pingTask = PingAsync(host, ct);
            var tcpTask = CanConnectAsync(host, 9100, 1500, ct);
            var ippTask = CanConnectAsync(host, 631, 1500, ct);
            var httpTask = CanConnectAsync(host, 80, 1500, ct);
            await Task.WhenAll(pingTask, tcpTask, ippTask, httpTask).ConfigureAwait(false);
            network = new ChainNetworkProbe(await pingTask.ConfigureAwait(false), await tcpTask.ConfigureAwait(false),
                await ippTask.ConfigureAwait(false), await httpTask.ConfigureAwait(false));
        }

        var report = new StringBuilder();
        report.AppendLine($"DocxPrint 打印链路诊断 · {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        report.AppendLine($"打印机：{printer.Name}");
        report.AppendLine($"驱动：{Text(printer.DriverName)}");
        report.AppendLine($"端口：{Text(printer.Port)}（{(printer.IsVirtual ? "虚拟/本地端口" : "本机打印端口")}）");
        report.AppendLine($"Windows 队列状态：{printer.SpoolerStatusText}（0x{printer.Status:X8}）；本机队列作业数：{(jobs is null ? "读取失败" : jobs.Count.ToString())}");
        report.AppendLine();
        report.AppendLine("【服务】");
        report.AppendLine($"Print Spooler (spoolsv.exe)：{(spoolerRunning ? "运行中" : "未运行")}；启动类型：{start}");
        report.AppendLine();
        report.AppendLine("【打印机设备状态】");
        if (snapshot is null)
        {
            report.AppendLine("尚无状态快照（可先关闭本窗口，在主界面点刷新/等 10 秒后再打开）。");
        }
        else
        {
            report.AppendLine($"可打印性：{snapshot.ReadinessText}（{snapshot.ReadinessTip}）");
            report.AppendLine($"设备：{snapshot.ShortText}");
            report.AppendLine($"耗材：{snapshot.SuppliesText}；纸盒：{snapshot.TraysText}；告警：{snapshot.AlertsText}");
            if (!string.IsNullOrWhiteSpace(snapshot.Model)) report.AppendLine($"型号：{snapshot.Model}");
            if (!string.IsNullOrWhiteSpace(snapshot.WebUrl)) report.AppendLine($"Web：{snapshot.WebUrl}");
        }
        report.AppendLine();
        report.AppendLine("【打印作业队列】");
        if (jobs is null)
        {
            report.AppendLine($"无法读取队列：{jobsError ?? "接口无返回"}" + (spoolerRunning ? string.Empty : "（Print Spooler 可能未运行）"));
        }
        else if (jobs.Count == 0)
        {
            report.AppendLine("当前没有作业。");
        }
        else
        {
            foreach (var job in jobs)
                report.AppendLine($"#{job.Id} {job.Document} · 状态 0x{job.Status:X8} · {job.PagesPrinted}/{job.TotalPages} 页");
        }
        report.AppendLine();
        report.AppendLine("【端口连通性（只读探测，不会打印）】");
        if (printer.IsVirtual)
        {
            report.AppendLine("虚拟/本地打印机不进行网络探测。");
        }
        else if (!hostResolved || network is not { } net)
        {
            report.AppendLine($"无法从端口「{printer.Port}」解析主机；可在打印机属性→端口检查是否为本机 IP 或主机名。");
        }
        else
        {
            report.AppendLine($"主机：{host}；Ping：{Tri(net.Ping)}；RAW 9100：{Tri(net.Tcp9100)}；IPP 631：{Tri(net.Ipp631)}；HTTP 80：{Tri(net.Http80)}");
        }
        report.AppendLine();
        report.AppendLine("【建议】");
        foreach (var line in Advice(printer, spoolerRunning, jobs?.Count, network))
            report.AppendLine("· " + line);
        return report.ToString();
    }

    /// <summary>纯逻辑建议生成，便于单测。</summary>
    public static IReadOnlyList<string> Advice(PrinterEntry printer, bool spoolerRunning, int? jobCount,
        ChainNetworkProbe? network)
    {
        var advice = new List<string>();
        if (!spoolerRunning)
        {
            advice.Add("Print Spooler（打印后台处理程序）没有运行：打开 services.msc 启动 Print Spooler，或重启电脑后再试。");
            return advice;
        }
        if (printer.IsVirtual)
        {
            advice.Add(printer.NeedsInteraction
                ? "这是需要弹窗的虚拟打印机（如 Microsoft Print to PDF）；批量打印前请改用真实打印机或 priPrinter。"
                : "虚拟打印机没有真实设备链路可探测；若卡住请检查输出目录/弹窗或重新添加文件。");
            if (jobCount > 0) advice.Add($"队列里还有 {jobCount} 个作业：先处理/取消旧作业再重新送印。");
            return advice;
        }
        if (printer.IsPaused) advice.Add("Windows 队列处于“已暂停”状态：在控制面板→设备和打印机中恢复打印。");
        if (printer.IsOffline && network?.Tcp9100 == true)
            advice.Add("Windows 把队列标为离线，但打印机网络 9100 端口可达：右键打印机取消“脱机使用打印机”，再按 F5 刷新状态。");
        if (network is not null)
        {
            if (network.Ping == true && network.Tcp9100 == false)
                advice.Add("能 ping 通但 RAW 9100 打印端口不通：检查打印机 RAW 端口/防火墙/打印机网络打印服务；网页能开只能说明 Web 服务活着，不代表打印通道正常。");
            if (network.Ping == false && network.Tcp9100 != true)
                advice.Add("主机不可达：检查打印机电源/网线、IP 是否变了、电脑是否连在同一网络（打印机面板查看网络配置）。");
            if (network.Tcp9100 == true && jobCount > 0)
                advice.Add("端口可达但队列里仍有作业：若长时间不动，先取消卡住作业（或重启 Print Spooler），必要时给打印机断电 15–30 秒再试；老固件卡住打印通道时网页仍可能显示“就绪”。");
            if (network.Tcp9100 == true && jobCount == 0 && network.Ipp631 == true)
                advice.Add("网络打印端口（9100）和 IPP（631）都可达、队列为空：系统链路看起来正常，可先打印一张测试页验证；仍延迟出纸则重点怀疑打印机固件/驱动。");
        }
        if (printer.IsOffline && network?.Tcp9100 != true)
            advice.Add("打印机/队列离线：检查打印机是否开机、网络是否可达、面板是否有卡纸/缺纸，然后在 Windows 中取消脱机或重新启用队列。");
        if (printer.IsPaperJam) advice.Add("Windows 报告卡纸：检查打印机面板并清除卡纸后重试。");
        if (printer.IsPaperOut) advice.Add("Windows 报告缺纸：补充纸张/检查纸盒设置。");
        if (printer.HasError) advice.Add("Windows 队列报告错误：查看打印机面板/事件查看器→PrintService；必要时取消旧作业后重新打印。");
        if (advice.Count == 0)
            advice.Add("服务、队列和网络端口未发现明显异常；若仍卡纸/延迟，建议重启打印机、更新或重装匹配的驱动/固件。");
        return advice;
    }

    private static async Task<bool> PingAsync(string host, CancellationToken ct)
    {
        try
        {
            using var ping = new Ping();
            var reply = await ping.SendPingAsync(host, 1500).WaitAsync(ct).ConfigureAwait(false);
            return reply.Status == IPStatus.Success;
        }
        catch { return false; }
    }

    private static async Task<bool> CanConnectAsync(string host, int port, int timeoutMs, CancellationToken ct)
    {
        try
        {
            using var client = new TcpClient();
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(timeoutMs);
            await client.ConnectAsync(host, port, timeout.Token).ConfigureAwait(false);
            return client.Connected;
        }
        catch { return false; }
    }

    private static string Text(string? value) => string.IsNullOrWhiteSpace(value) ? "—" : value.Trim();
    private static string Tri(bool? value) => value switch { true => "通", false => "不通/超时", _ => "未测试" };
}
