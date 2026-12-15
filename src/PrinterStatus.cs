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
        return status.Online == true ? "在线" : "未知";
    }

    private static bool Has(string text, params string[] keys) =>
        keys.Any(k => text.Contains(k, StringComparison.OrdinalIgnoreCase));
}

public sealed record PrinterStatusSnapshot(string ShortText, string Tooltip);

/// <summary>
/// 打印机状态探测。Windows 后台状态（winspool）始终可用；TCP/IP 网络打印机再尝试
/// 通过 9100 端口发只读 PJL INFO 查询设备在线/面板文字/累计页数，失败就退回后台状态。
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

        if (!virtualPrinter && !offline && TryResolvePjlHost(entry.Port, out var host))
        {
            triedPjl = true;
            pjl = await TryProbePjlAsync(host, ct).ConfigureAwait(false);
        }

        var shortText = virtualPrinter ? "虚拟"
            : offline ? "离线"
            : backend is not ("就绪" or "打印中" or "处理中") ? backend
            : pjl is not null ? PjlStatusParser.ShortLabel(pjl)
            : backend is "打印中" or "处理中" ? backend
            : "未知";

        var lines = new List<string>
        {
            $"打印机：{entry.Name}",
            $"后台状态：{backend}",
        };

        if (virtualPrinter)
            lines.Add("设备状态：虚拟/文件打印机，无设备状态");
        else if (offline)
            lines.Add("设备状态：离线（未探测设备）");
        else if (pjl is not null)
        {
            var panel = string.IsNullOrWhiteSpace(pjl.Display) ? "—" : pjl.Display;
            lines.Add($"设备状态：{PjlStatusParser.ShortLabel(pjl)}（面板：{panel}）");
            if (pjl.Online is bool online) lines.Add($"设备在线：{(online ? "是" : "否")}");
            if (pjl.PageCount is int pages) lines.Add($"累计页数：{pages}");
            lines.Add("探测方式：PJL（端口 9100）");
        }
        else if (triedPjl)
            lines.Add("设备状态：未知（PJL 无响应或不支持）");
        else
            lines.Add("设备状态：未知（该端口不支持 PJL 探测）");

        lines.Add($"探测时间：{DateTime.Now:HH:mm:ss}");
        lines.Add(virtualPrinter
            ? "提示：虚拟/文件打印机没有可探测的设备状态。"
            : offline
                ? "提示：打印机当前离线；其他电脑提交的作业无法在本机队列看到。"
                : pjl is not null
                    ? "提示：其他电脑提交的作业无法在本机队列看到；设备状态来自打印机面板，可能短暂滞后。"
                    : "提示：其他电脑提交的作业无法在本机队列看到；设备状态未知（PJL 无响应或该端口不支持）。");
        return new PrinterStatusSnapshot(shortText, string.Join(Environment.NewLine, lines));
    }

    /// <summary>
    /// 标准 TCP/IP 端口从注册表取主机地址（端口名不一定等于 IP，例如 192.168.1.27_1）；
    /// 只接受能解析到主机名的标准端口，WSD/虚拟端口返回 false。
    /// </summary>
    public static bool TryResolvePjlHost(string portName, out string host)
    {
        host = string.Empty;
        if (string.IsNullOrWhiteSpace(portName)) return false;
        if (portName.StartsWith("priPrinter", StringComparison.OrdinalIgnoreCase) ||
            portName.StartsWith("PORTPROMPT", StringComparison.OrdinalIgnoreCase) ||
            portName.StartsWith("WSD-", StringComparison.OrdinalIgnoreCase)) return false;

        try
        {
            using var key = Registry.LocalMachine.OpenSubKey(
                @"SYSTEM\CurrentControlSet\Control\Print\Monitors\Standard TCP/IP Port\Ports\" + portName);
            var value = key?.GetValue("HostName") as string;
            if (string.IsNullOrWhiteSpace(value)) value = key?.GetValue("IPAddress") as string;
            if (!string.IsNullOrWhiteSpace(value))
            {
                host = value.Trim();
                return true;
            }
        }
        catch { /* 读不到注册表就尝试端口名本身 */ }

        if (System.Net.IPAddress.TryParse(portName, out _))
        {
            host = portName;
            return true;
        }
        return false;
    }

    private static async Task<PjlStatus?> TryProbePjlAsync(string host, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromMilliseconds(1200));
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
            using var readCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            readCts.CancelAfter(TimeSpan.FromMilliseconds(700));
            try
            {
                while (true)
                {
                    var n = await stream.ReadAsync(buffer, readCts.Token).ConfigureAwait(false);
                    if (n <= 0) break;
                    sb.Append(Utf8.GetString(buffer, 0, n));
                    var text = sb.ToString();
                    if (text.Contains("ONLINE=", StringComparison.OrdinalIgnoreCase) &&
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
