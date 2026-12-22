using System.Net.Sockets;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace DocxPrint;

/// <summary>HP PJL 的 @PJL INFO STATUS / PAGECOUNT 结果。</summary>
public sealed record PjlStatus(bool? Online, string Display, string Code, int? PageCount);

public static class PjlStatusParser
{
    private static readonly Regex OnlineRx = new(@"ONLINE\s*=\s*(TRUE|FALSE)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex DisplayRx = new(@"DISPLAY\s*=\s*""([^""]*)""", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex CodeRx = new(@"CODE\s*=\s*(\d+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex PageCountRx = new(@"PAGECOUNT\s*\r?\n\s*(\d+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static PjlStatus Parse(string? text)
    {
        text ??= string.Empty;
        bool? online = null;
        var om = OnlineRx.Match(text);
        if (om.Success) online = om.Groups[1].Value.Equals("TRUE", StringComparison.OrdinalIgnoreCase);

        var dm = DisplayRx.Match(text);
        var display = dm.Success ? dm.Groups[1].Value.Trim() : string.Empty;
        var cm = CodeRx.Match(text);
        var code = cm.Success ? cm.Groups[1].Value : string.Empty;
        // 部分 HP（如 M128fn）的 PJL 只回 CODE，没有 ONLINE=/DISPLAY=。按 HP PJL 资料：
        // 10001 = READY (online)、10002 = READY (offline)、10003 = WARMING UP。
        if (online is null)
        {
            if (code == "10001") online = true;
            else if (code == "10002") online = false;
        }
        int? pages = null;
        var pm = PageCountRx.Match(text);
        if (pm.Success && int.TryParse(pm.Groups[1].Value, out var n)) pages = n;

        return new PjlStatus(online, display, code, pages);
    }

    /// <summary>把面板文字（可能中/英文）压成适合下拉框旁的短状态；无法归类的保留面板原文。</summary>
    public static string ShortLabel(PjlStatus status)
    {
        if (status.Online == false) return "离线";
        var d = status.Display.Trim();
        if (d.Length > 0)
        {
            if (Has(d, "卡纸", "jam")) return "卡纸";
            if (Has(d, "缺纸", "无纸", "装纸", "paper out", "load paper", "out of paper")) return "缺纸";
            if (Has(d, "门", "盖", "door", "cover")) return "门开";
            if (Has(d, "纸路", "paper problem")) return "纸路异常";
            if (Has(d, "碳粉", "墨粉", "toner", "ink")) return "缺粉";
            if (Has(d, "错误", "故障", "error", "fault")) return "错误";
            if (Has(d, "正在打印", "打印中", "printing", "busy")) return "正在打印";
            if (Has(d, "预热", "warm")) return "预热";
            if (Has(d, "处理中", "正在处理", "processing")) return "处理中";
            if (Has(d, "脱机", "offline")) return "离线";
            if (Has(d, "就绪", "ready", "idle")) return "就绪";
            return d.Length <= 6 ? d : "未知";
        }
        if (status.Online == true)
        {
            if (status.Code == "10001") return "就绪";
            if (status.Code == "10003") return "预热";
            return "在线";
        }
        if (status.Code == "10003") return "预热";
        return "未知";
    }

    private static bool Has(string text, params string[] keys) =>
        keys.Any(k => text.Contains(k, StringComparison.OrdinalIgnoreCase));
}

/// <summary>
/// 打印机状态探测。Windows 后台状态（winspool）始终可用；TCP/IP 网络打印机并行尝试：
/// IPP（状态/原因/告警，HTTP /ipp）、SNMP Printer MIB（耗材/纸盒/告警/页数）和 PJL
/// （面板文字/在线/页数）。任一项失败不影响其他来源；全部失败才退回后台状态。
/// </summary>
public static class PrinterStatusProbe
{
    private static readonly UTF8Encoding Utf8 = new(false, false);

    public static async Task<PrinterStatusSnapshot> ProbeAsync(PrinterEntry entry, CancellationToken ct)
    {
        await Task.Run(entry.RefreshDetails, ct).ConfigureAwait(false);

        var backend = entry.SpoolerStatusText;
        var virtualPrinter = entry.IsVirtual;
        var offline = entry.IsOffline;
        var triedPjl = false;
        PjlStatus? pjl = null;
        IppStatusInfo? ipp = null;
        SnmpStatusInfo? snmp = null;
        HpEwsInfo? ews = null;
        var host = string.Empty;

        if (!virtualPrinter && !offline && TryResolvePjlHost(entry.Port, out host))
        {
            triedPjl = true;
            // 串行探测：Xerox 嵌入式网络栈同时处理 IPP+SNMP 会互相拖到超时（实测并行 2.8s 两者皆空，
            // 串行 IPP ~0.2s + SNMP ~0.35s）。先 IPP 判型：有 IPP 再查 SNMP，最后短暂试 PJL（取面板/页数）。
            // 没有 IPP 的打印机（如 HP）直接走原来的 PJL 快路径，避免在 SNMP 上白等。
            ipp = await IppStatusProbe.TryProbeAsync(host, ct).ConfigureAwait(false);
            if (ipp is not null)
            {
                // 部分老固件（M128fn）会把 printer-is-accepting-jobs 误报为 false。
                // 空闲/处理中时用无副作用的 Validate-Job 复核，成功则不再一票否决。
                if (ipp.AcceptingJobs == false && ipp.State is 3 or 4)
                {
                    var validation = await IppStatusProbe.ValidateJobAsync(host, ct).ConfigureAwait(false);
                    ipp = ipp with { ValidateJob = validation };
                }
                snmp = await SnmpStatusProbe.TryProbeAsync(host, "public", ct).ConfigureAwait(false);
                using var pjlCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
                pjlCts.CancelAfter(snmp is not null ? 1000 : 2500);
                var pjlTask = TryProbePjlAsync(host, pjlCts.Token);
                await Task.WhenAny(pjlTask, Task.Delay(snmp is not null ? 1000 : 2500, ct)).ConfigureAwait(false);
                if (pjlTask.IsCompletedSuccessfully) pjl = pjlTask.Result;
                pjlCts.Cancel();
            }
            else
            {
                pjl = await TryProbePjlAsync(host, ct).ConfigureAwait(false);
                if (pjl is null) snmp = await SnmpStatusProbe.TryProbeAsync(host, "public", ct).ConfigureAwait(false);
            }

            if (LooksLikeHp(entry, ipp, snmp))
                ews = await HpEwsStatusProbe.TryProbeAsync(host, ct).ConfigureAwait(false);
        }

        return PrinterStatusComposer.Compose(entry.Name, backend, virtualPrinter, offline, triedPjl, pjl, ipp, snmp,
            entry, ews, host.Length > 0 ? $"http://{host}/" : null);
    }

    private static bool LooksLikeHp(PrinterEntry entry, IppStatusInfo? ipp, SnmpStatusInfo? snmp) =>
        entry.Name.Contains("HP", StringComparison.OrdinalIgnoreCase) ||
        entry.DriverName.Contains("HP", StringComparison.OrdinalIgnoreCase) ||
        (ipp?.Model.Contains("HP", StringComparison.OrdinalIgnoreCase) ?? false) ||
        (snmp?.Model.Contains("HP", StringComparison.OrdinalIgnoreCase) ?? false) ||
        (ipp?.DeviceId.Contains("Hewlett-Packard", StringComparison.OrdinalIgnoreCase) ?? false);

    /// <summary>
    /// 标准 TCP/IP 端口和 HP Standard TCP/IP Port 从注册表取主机地址
    /// （端口名不一定等于 IP，例如 192.168.1.27_1、IP_192.168.2.36）；
    /// 只接受能解析到主机名的端口，WSD/虚拟端口返回 false。
    /// </summary>
    public static bool TryResolvePjlHost(string portName, out string host)
    {
        host = string.Empty;
        if (string.IsNullOrWhiteSpace(portName)) return false;
        if (portName.StartsWith("priPrinter", StringComparison.OrdinalIgnoreCase) ||
            portName.StartsWith("PORTPROMPT", StringComparison.OrdinalIgnoreCase) ||
            portName.StartsWith("WSD-", StringComparison.OrdinalIgnoreCase)) return false;

        foreach (var monitor in new[] { "Standard TCP/IP Port", "HP Standard TCP/IP Port" })
        {
            try
            {
                using var key = Registry.LocalMachine.OpenSubKey(
                    @"SYSTEM\CurrentControlSet\Control\Print\Monitors\" + monitor + @"\Ports\" + portName);
                var value = key?.GetValue("HostName") as string;
                if (string.IsNullOrWhiteSpace(value)) value = key?.GetValue("IPAddress") as string;
                if (!string.IsNullOrWhiteSpace(value))
                {
                    host = value.Trim();
                    return true;
                }
            }
            catch { /* 读不到注册表就尝试端口名本身 */ }
        }

        if (System.Net.IPAddress.TryParse(portName, out _))
        {
            host = portName;
            return true;
        }
        // HP 端口监视器不在注册表时（或旧配置）仍能从 IP_<地址> 还原主机。
        if (portName.StartsWith("IP_", StringComparison.OrdinalIgnoreCase) &&
            System.Net.IPAddress.TryParse(portName[3..], out _))
        {
            host = portName[3..];
            return true;
        }
        return false;
    }

    private static async Task<PjlStatus?> TryProbePjlAsync(string host, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromMilliseconds(3000));
        try
        {
            using var client = new TcpClient();
            await client.ConnectAsync(host, 9100, timeout.Token).ConfigureAwait(false);
            await using var stream = client.GetStream();

            // 只读 INFO 查询；不发送打印数据。用 UEL 包住，兼容 HP PCL/PJL。
            var payload = "\x1b%-12345X@PJL INFO STATUS\r\n@PJL INFO PAGECOUNT\r\n\x1b%-12345X";
            await stream.WriteAsync(Encoding.ASCII.GetBytes(payload), timeout.Token).ConfigureAwait(false);

            var buffer = new byte[4096];
            var sb = new StringBuilder();
            try
            {
                while (true)
                {
                    var n = await stream.ReadAsync(buffer, timeout.Token).ConfigureAwait(false);
                    if (n <= 0) break;
                    sb.Append(Utf8.GetString(buffer, 0, n));
                    var text = sb.ToString();
                    if ((text.Contains("ONLINE=", StringComparison.OrdinalIgnoreCase) ||
                         text.Contains("CODE=", StringComparison.OrdinalIgnoreCase)) &&
                        Regex.IsMatch(text, @"PAGECOUNT\s*\r?\n\s*\d+", RegexOptions.IgnoreCase))
                        break;
                    if (sb.Length > 8192) break;
                }
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested)
            {
                // 读超时：已经拿到的内容照常解析
            }

            var result = sb.ToString();
            if (result.Length == 0) return null;
            return PjlStatusParser.Parse(result);
        }
        catch
        {
            return null;
        }
    }
}
