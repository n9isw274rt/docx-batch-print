using System.Globalization;
using System.Net.Http.Headers;
using System.Net.Sockets;
using System.Text;
using System.Text.RegularExpressions;

namespace DocxPrint;

/// <summary>IPP Validate-Job 的复核结果（Validate-Job 不会实际打印）。</summary>
public enum IppValidateJobOutcome
{
    NotChecked,
    Accepted,
    Rejected,
    Inconclusive,
}

/// <summary>IPP Get-Printer-Attributes 中与显示有关的部分（其余忽略）。</summary>
public sealed record IppStatusInfo(
    int State,
    IReadOnlyList<string> Reasons,
    IReadOnlyList<string> Alerts,
    IReadOnlyList<string> AlertDescriptions,
    bool? AcceptingJobs,
    int? QueuedJobs,
    string Model)
{
    public string DeviceId { get; init; } = string.Empty;
    public IReadOnlyList<string> IppVersions { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> DocumentFormats { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> MediaReady { get; init; } = Array.Empty<string>();
    public string MediaDefault { get; init; } = string.Empty;
    public int? PagesPerMinute { get; init; }
    public bool? ColorSupported { get; init; }
    public IReadOnlyList<string> SidesSupported { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> UriSecurity { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> PrinterUris { get; init; } = Array.Empty<string>();
    public string MoreInfo { get; init; } = string.Empty;
    public IppValidateJobOutcome ValidateJob { get; init; }
}

/// <summary>SNMP Printer MIB 的耗材记录（prtMarkerSupplies）。</summary>
public sealed record SnmpSupply(string Name, int Type, int Unit, int Level, int MaxCapacity)
{
    public string DisplayName
    {
        get
        {
            var raw = Name.Split(';')[0].Trim();
            if (raw.Length == 0) raw = "耗材";
            if (Type == 3 || raw.Contains("toner", StringComparison.OrdinalIgnoreCase) || raw.Contains("碳粉") || raw.Contains("墨粉")) return "碳粉";
            if (Type == 9 || raw.Contains("drum", StringComparison.OrdinalIgnoreCase) || raw.Contains("感光鼓") || raw.Contains("硒鼓") || raw.Contains("opc", StringComparison.OrdinalIgnoreCase)) return "感光鼓";
            if (raw.Contains("waste", StringComparison.OrdinalIgnoreCase) || raw.Contains("废")) return "废粉";
            return raw.Length <= 8 ? raw : raw[..8];
        }
    }

    public int? Percent => MaxCapacity > 0 && Level >= 0 ? (int)Math.Round(Level * 100.0 / MaxCapacity, MidpointRounding.AwayFromZero) : null;
}

/// <summary>SNMP 纸盒记录（prtInput）。</summary>
public sealed record SnmpTray(string Name, string MediaName, string MediaType, int Level, int MaxCapacity, int Status, int Type)
{
    public int? Percent => MaxCapacity > 0 && Level >= 0 ? (int)Math.Round(Level * 100.0 / MaxCapacity, MidpointRounding.AwayFromZero) : null;
    public bool IsBypass => Type == 5 || Name.Contains("bypass", StringComparison.OrdinalIgnoreCase) || Name.Contains("旁路") || Name.Contains("手送");
}

/// <summary>SNMP 告警表记录（prtAlert）。Severity 3=critical，4=warning，5=warningBinaryChangeEvent。</summary>
public sealed record SnmpAlert(int Severity, int Group, int GroupIndex, int Code, string Description);

public sealed record SnmpStatusInfo(
    IReadOnlyList<SnmpSupply> Supplies,
    IReadOnlyList<SnmpTray> Trays,
    IReadOnlyList<SnmpAlert> Alerts,
    string Model,
    string Serial,
    int? PageCount);

public sealed record PrinterStatusSnapshot(
    string ShortText,
    string Tooltip,
    string SuppliesText = "—",
    string SuppliesTip = "暂无耗材数据",
    int SuppliesLevel = 0,
    string TraysText = "—",
    string TraysTip = "暂无纸盒数据",
    int TraysLevel = 0,
    string AlertsText = "—",
    string AlertsTip = "暂无告警数据",
    int AlertLevel = 0,
    string ReadinessText = "● 未知",
    string ReadinessTip = "无法确认是否可打印。",
    int ReadinessLevel = 0)
{
    public string? Model { get; init; }
    public string? WebUrl { get; init; }
    public DateTime ProbedAt { get; init; }
}

/// <summary>IPP 响应解析：只取印刷机状态相关属性，不引入 XML/JSON 依赖。</summary>
public static class IppResponseParser
{
    public static IppStatusInfo? Parse(byte[]? data)
    {
        if (data is null || data.Length < 10) return null;
        if (data[0] != 2) return null;
        if ((data[2] != 0 || data[3] != 0)) return null; // 只接受 successful-ok

        int state = 0;
        bool? accepting = null;
        int? queued = null;
        var model = string.Empty;
        var reasons = new List<string>();
        var alerts = new List<string>();
        var descriptions = new List<string>();
        var deviceId = string.Empty;
        var ippVersions = new List<string>();
        var formats = new List<string>();
        var mediaReady = new List<string>();
        var mediaDefault = string.Empty;
        int? pagesPerMinute = null;
        bool? colorSupported = null;
        var sides = new List<string>();
        var uriSecurity = new List<string>();
        var printerUris = new List<string>();
        var moreInfo = string.Empty;

        static void AddText(List<string> list, string value)
        {
            if (value.Length > 0) list.Add(value);
        }

        var pos = 8;
        var lastName = string.Empty;
        while (pos < data.Length)
        {
            var tag = data[pos++];
            if (tag == 0x03) break; // end-of-attributes-tag
            if (tag <= 0x0F) { lastName = string.Empty; continue; } // delimiter (operation/job/printer/unsupported)
            if (pos + 2 > data.Length) break;
            var nameLen = (data[pos] << 8) | data[pos + 1];
            pos += 2;
            if (pos + nameLen + 2 > data.Length) break;
            var name = Encoding.UTF8.GetString(data, pos, nameLen);
            pos += nameLen;
            // 1setOf 的后续值 name-length 为 0，沿用上一个属性名（ipp-versions-supported 等）。
            if (name.Length == 0) name = lastName;
            else lastName = name;
            var valueLen = (data[pos] << 8) | data[pos + 1];
            pos += 2;
            if (pos + valueLen > data.Length) break;
            var raw = new ReadOnlySpan<byte>(data, pos, valueLen);
            pos += valueLen;

            switch (name)
            {
                case "printer-state" when valueLen >= 4:
                    state = (raw[0] << 24) | (raw[1] << 16) | (raw[2] << 8) | raw[3];
                    break;
                case "printer-state-reasons":
                    var reason = DecodeIppText(tag, raw);
                    if (reason.Length > 0) reasons.Add(reason);
                    break;
                case "printer-alert":
                    var alert = DecodeIppText(tag, raw);
                    if (alert.Length > 0) alerts.Add(alert);
                    break;
                case "printer-alert-description":
                    var desc = DecodeIppText(tag, raw);
                    if (desc.Length > 0) descriptions.Add(desc);
                    break;
                case "printer-is-accepting-jobs" when valueLen >= 1:
                    accepting = raw[0] != 0;
                    break;
                case "queued-job-count" when valueLen >= 4:
                    queued = (raw[0] << 24) | (raw[1] << 16) | (raw[2] << 8) | raw[3];
                    break;
                case "printer-make-and-model":
                    var m = DecodeIppText(tag, raw);
                    if (m.Length > 0) model = m;
                    break;
                case "printer-device-id":
                    deviceId = DecodeIppText(tag, raw);
                    break;
                case "ipp-versions-supported":
                    AddText(ippVersions, DecodeIppText(tag, raw));
                    break;
                case "document-format-supported":
                    AddText(formats, DecodeIppText(tag, raw));
                    break;
                case "media-ready":
                    AddText(mediaReady, DecodeIppText(tag, raw));
                    break;
                case "media-default":
                    mediaDefault = DecodeIppText(tag, raw);
                    break;
                case "pages-per-minute" when valueLen >= 4:
                    pagesPerMinute = (raw[0] << 24) | (raw[1] << 16) | (raw[2] << 8) | raw[3];
                    break;
                case "color-supported" when valueLen >= 1:
                    colorSupported = raw[0] != 0;
                    break;
                case "sides-supported":
                    AddText(sides, DecodeIppText(tag, raw));
                    break;
                case "uri-security-supported":
                    AddText(uriSecurity, DecodeIppText(tag, raw));
                    break;
                case "printer-uri-supported":
                    AddText(printerUris, DecodeIppText(tag, raw));
                    break;
                case "printer-more-info":
                    moreInfo = DecodeIppText(tag, raw);
                    break;
            }
        }
        return new IppStatusInfo(state, reasons, alerts, descriptions, accepting, queued, model)
        {
            DeviceId = deviceId,
            IppVersions = ippVersions,
            DocumentFormats = formats,
            MediaReady = mediaReady,
            MediaDefault = mediaDefault,
            PagesPerMinute = pagesPerMinute,
            ColorSupported = colorSupported,
            SidesSupported = sides,
            UriSecurity = uriSecurity,
            PrinterUris = printerUris,
            MoreInfo = moreInfo,
        };
    }

    private static string DecodeIppText(int tag, ReadOnlySpan<byte> raw)
    {
        // textWithLanguage (0x42): 2-byte lang len + lang + 2-byte text len + text
        if (tag == 0x42 && raw.Length >= 4)
        {
            var langLen = (raw[0] << 8) | raw[1];
            var textLenPos = 2 + langLen;
            if (textLenPos + 2 <= raw.Length)
            {
                var textLen = (raw[textLenPos] << 8) | raw[textLenPos + 1];
                var start = textLenPos + 2;
                if (start + textLen <= raw.Length) return Encoding.UTF8.GetString(raw.Slice(start, textLen)).Trim();
            }
        }
        return Encoding.UTF8.GetString(raw).Trim('\0', ' ', '\r', '\n');
    }
}

/// <summary>IPP 只读探测：POST /ipp 的 Get-Printer-Attributes（2.0）。没有网络访问以外副作用。</summary>
public static class IppStatusProbe
{
    private static readonly HttpClient Http = CreateHttp();
    private static readonly string[] RequestedAttributes =
    {
        "printer-state", "printer-state-reasons", "printer-alert", "printer-alert-description",
        "printer-is-accepting-jobs", "queued-job-count", "printer-make-and-model",
        "printer-device-id", "ipp-versions-supported", "document-format-supported", "media-ready",
        "media-default", "pages-per-minute", "color-supported", "sides-supported",
        "uri-security-supported", "printer-uri-supported", "printer-more-info",
    };

    private static HttpClient CreateHttp()
    {
        var handler = new HttpClientHandler { UseProxy = false, AllowAutoRedirect = true };
        return new HttpClient(handler) { Timeout = Timeout.InfiniteTimeSpan };
    }

    public static async Task<IppStatusInfo?> TryProbeAsync(string host, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(1.8));
        foreach (var path in new[] { "/ipp", "/ipp/print" })
        {
            try
            {
                var uri = $"ipp://{host}{path}";
                using var content = new ByteArrayContent(BuildRequest(uri));
                content.Headers.ContentType = new MediaTypeHeaderValue("application/ipp");
                using var request = new HttpRequestMessage(HttpMethod.Post, $"http://{host}{path}") { Content = content };
                using var response = await Http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, timeout.Token).ConfigureAwait(false);
                if (!response.IsSuccessStatusCode) continue;
                var bytes = await response.Content.ReadAsByteArrayAsync(timeout.Token).ConfigureAwait(false);
                var info = IppResponseParser.Parse(bytes);
                if (info is not null) return info;
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
            catch (OperationCanceledException) { break; }
            catch { /* 继续尝试下一个路径；不支持 IPP 就返回 null */ }
        }
        return null;
    }

    /// <summary>
    /// 只读复核：Validate-Job 不创建真实作业、不出纸。仅用状态码区分：
    /// successful-ok=可接受；server-error-not-accepting-jobs=明确拒绝；其他=无法确认。
    /// </summary>
    public static async Task<IppValidateJobOutcome> ValidateJobAsync(string host, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(2.5));
        foreach (var path in new[] { "/ipp", "/ipp/print" })
        {
            try
            {
                var uri = $"ipp://{host}{path}";
                using var content = new ByteArrayContent(BuildValidateJobRequest(uri));
                content.Headers.ContentType = new MediaTypeHeaderValue("application/ipp");
                using var request = new HttpRequestMessage(HttpMethod.Post, $"http://{host}{path}") { Content = content };
                using var response = await Http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, timeout.Token).ConfigureAwait(false);
                if (!response.IsSuccessStatusCode) continue;
                var bytes = await response.Content.ReadAsByteArrayAsync(timeout.Token).ConfigureAwait(false);
                var outcome = ParseValidateJobStatus(bytes);
                if (outcome != IppValidateJobOutcome.Inconclusive) return outcome;
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
            catch (OperationCanceledException) { break; }
            catch { /* 继续尝试下一个路径 */ }
        }
        return IppValidateJobOutcome.Inconclusive;
    }

    /// <summary>从 Validate-Job 响应头读状态码；只认 0x0000 和 0x0506。</summary>
    public static IppValidateJobOutcome ParseValidateJobStatus(byte[]? data)
    {
        if (data is null || data.Length < 8 || data[0] != 2) return IppValidateJobOutcome.Inconclusive;
        var status = (data[2] << 8) | data[3];
        return status switch
        {
            0x0000 => IppValidateJobOutcome.Accepted,
            0x0506 => IppValidateJobOutcome.Rejected, // server-error-not-accepting-jobs
            _ => IppValidateJobOutcome.Inconclusive,
        };
    }

    private static byte[] BuildRequest(string printerUri)
    {
        var ms = new MemoryStream();
        // version 2.0, Get-Printer-Attributes (0x000B), request-id 1
        ms.Write(new byte[] { 2, 0, 0x00, 0x0B, 0x00, 0x00, 0x00, 0x01 });
        ms.WriteByte(0x01); // operation-attributes-tag
        WriteAttribute(ms, 0x47, "attributes-charset", "utf-8");
        WriteAttribute(ms, 0x48, "attributes-natural-language", "en");
        WriteAttribute(ms, 0x45, "printer-uri", printerUri);
        foreach (var a in RequestedAttributes) WriteAttribute(ms, 0x44, "requested-attributes", a);
        ms.WriteByte(0x03);
        return ms.ToArray();
    }

    private static byte[] BuildValidateJobRequest(string printerUri)
    {
        var ms = new MemoryStream();
        // version 2.0, Validate-Job (0x0004), request-id 2；不附带文档数据
        ms.Write(new byte[] { 2, 0, 0x00, 0x04, 0x00, 0x00, 0x00, 0x02 });
        ms.WriteByte(0x01); // operation-attributes-tag
        WriteAttribute(ms, 0x47, "attributes-charset", "utf-8");
        WriteAttribute(ms, 0x48, "attributes-natural-language", "en");
        WriteAttribute(ms, 0x45, "printer-uri", printerUri);
        WriteAttribute(ms, 0x42, "requesting-user-name", "docxprint");
        WriteAttribute(ms, 0x42, "job-name", "docxprint-status-check");
        WriteAttribute(ms, 0x49, "document-format", "application/octet-stream");
        ms.WriteByte(0x03);
        return ms.ToArray();
    }

    private static void WriteAttribute(MemoryStream ms, byte tag, string name, string value)
    {
        var nb = Encoding.UTF8.GetBytes(name);
        var vb = Encoding.UTF8.GetBytes(value);
        ms.WriteByte(tag);
        ms.WriteByte((byte)(nb.Length >> 8)); ms.WriteByte((byte)nb.Length);
        ms.Write(nb);
        ms.WriteByte((byte)(vb.Length >> 8)); ms.WriteByte((byte)vb.Length);
        ms.Write(vb);
    }
}

/// <summary>只读 SNMP v2c 客户端：GET / GETNEXT，支持 Printer MIB 的耗材/纸盒/告警子表。</summary>
public static class SnmpStatusProbe
{
    private const string Mib = "1.3.6.1.2.1.43";
    private const string SuppliesBase = Mib + ".11.1.1";
    private const string InputBase = Mib + ".8.2.1";
    private const string AlertBase = Mib + ".18.1.1";

    public static async Task<SnmpStatusInfo?> TryProbeAsync(string host, string community, CancellationToken ct)
    {
        using var overall = CancellationTokenSource.CreateLinkedTokenSource(ct);
        overall.CancelAfter(TimeSpan.FromMilliseconds(3600));
        var token = overall.Token;
        using var session = new SnmpSession(host, community);
        try
        {
            // sysDescr 作为可达性探测；也顺便得到型号。
            var sys = await session.GetAsync("1.3.6.1.2.1.1.1.0", token).ConfigureAwait(false);
            if (sys is null) return null;
            var model = sys.AsString().Split(';')[0].Trim();
            // HP 的 sysDescr 常是 "HP ETHERNET MULTI-ENVIRONMENT"，不是型号；
            // hrDeviceDescr 才是 "HP LaserJet Pro MFP M128fn"。读不到再保留 sysDescr。
            try
            {
                var hr = await session.GetAsync("1.3.6.1.2.1.25.3.2.1.3.1", token).ConfigureAwait(false);
                var descr = hr?.AsString().Replace("\0", string.Empty).Trim();
                if (!string.IsNullOrWhiteSpace(descr)) model = descr;
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { }
            catch { }

            var supplies = new List<SnmpSupply>();
            var trays = new List<SnmpTray>();
            var alerts = new List<SnmpAlert>();
            string serial = string.Empty;
            int? pages = null;

            try
            {
                foreach (var (suffix, value) in await session.WalkColumnAsync(SuppliesBase, "6", token).ConfigureAwait(false))
                {
                    var type = await GetIntAsync(session, SuppliesBase, "5", suffix, token).ConfigureAwait(false);
                    var unit = await GetIntAsync(session, SuppliesBase, "7", suffix, token).ConfigureAwait(false);
                    var max = await GetIntAsync(session, SuppliesBase, "8", suffix, token).ConfigureAwait(false);
                    var level = await GetIntAsync(session, SuppliesBase, "9", suffix, token).ConfigureAwait(false);
                    if (type is null && max is null) continue;
                    supplies.Add(new SnmpSupply(Clean(value.AsString()), type ?? 0, unit ?? 0, level ?? -1, max ?? 0));
                }
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { }

            try
            {
                foreach (var (suffix, value) in await session.WalkColumnAsync(InputBase, "13", token).ConfigureAwait(false))
                {
                    var media = await GetStringAsync(session, InputBase, "12", suffix, token).ConfigureAwait(false);
                    var max = await GetIntAsync(session, InputBase, "9", suffix, token).ConfigureAwait(false);
                    var level = await GetIntAsync(session, InputBase, "10", suffix, token).ConfigureAwait(false);
                    var status = await GetIntAsync(session, InputBase, "11", suffix, token).ConfigureAwait(false);
                    var type = await GetIntAsync(session, InputBase, "2", suffix, token).ConfigureAwait(false);
                    var mediaType = await GetStringAsync(session, InputBase, "21", suffix, token).ConfigureAwait(false);
                    var name = Clean(value.AsString());
                    if (name.Length == 0) name = "纸盒 " + suffix;
                    trays.Add(new SnmpTray(name, Clean(media), Clean(mediaType), level ?? -1, max ?? 0, status ?? 0, type ?? 0));
                }
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { }

            try
            {
                foreach (var (suffix, value) in await session.WalkColumnAsync(AlertBase, "8", token).ConfigureAwait(false))
                {
                    var severity = await GetIntAsync(session, AlertBase, "2", suffix, token).ConfigureAwait(false);
                    var group = await GetIntAsync(session, AlertBase, "4", suffix, token).ConfigureAwait(false);
                    var groupIndex = await GetIntAsync(session, AlertBase, "5", suffix, token).ConfigureAwait(false);
                    var code = await GetIntAsync(session, AlertBase, "7", suffix, token).ConfigureAwait(false);
                    alerts.Add(new SnmpAlert(severity ?? 0, group ?? 0, groupIndex ?? 0, code ?? 0, Clean(value.AsString())));
                }
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { }

            try { serial = Clean((await session.GetAsync(Mib + ".5.1.1.17.1", token).ConfigureAwait(false))?.AsString() ?? string.Empty); }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { }
            try
            {
                var life = await session.GetAsync(Mib + ".10.2.1.4.1.1", token).ConfigureAwait(false);
                if (life is not null) pages = life.AsInt();
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested) { }

            if (supplies.Count == 0 && trays.Count == 0 && alerts.Count == 0 && pages is null) return null;
            return new SnmpStatusInfo(supplies, trays, alerts, model, serial, pages);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch { return null; }
    }

    private static async Task<int?> GetIntAsync(SnmpSession session, string tableBase, string column, string suffix, CancellationToken ct)
    {
        try
        {
            var v = await session.GetAsync($"{tableBase}.{column}.{suffix}", ct).ConfigureAwait(false);
            return v?.AsInt();
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch { return null; }
    }

    private static async Task<string> GetStringAsync(SnmpSession session, string tableBase, string column, string suffix, CancellationToken ct)
    {
        try
        {
            var v = await session.GetAsync($"{tableBase}.{column}.{suffix}", ct).ConfigureAwait(false);
            return v is null ? string.Empty : Clean(v.AsString());
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch { return string.Empty; }
    }

    private static string Clean(string s) => s.Replace("\0", string.Empty).Trim();
}

internal sealed class SnmpValue
{
    public int Tag { get; }
    public byte[] Raw { get; }
    public SnmpValue(int tag, byte[] raw) { Tag = tag; Raw = raw; }

    public long AsLong()
    {
        if (Raw.Length == 0) return 0;
        if (Tag == 0x02)
        {
            long v = (Raw[0] & 0x80) != 0 ? -1 : 0;
            foreach (var b in Raw) v = (v << 8) | b;
            return v;
        }
        long u = 0;
        foreach (var b in Raw) u = (u << 8) | b;
        return u;
    }
    public int AsInt() => (int)Math.Clamp(AsLong(), int.MinValue, int.MaxValue);
    public string AsString() => Encoding.UTF8.GetString(Raw);
    public string AsOid() => SnmpBer.DecodeOid(Raw);
}

internal static class SnmpBer
{
    public static byte[] Tlv(byte tag, byte[] value)
    {
        var len = EncodeLength(value.Length);
        var result = new byte[1 + len.Length + value.Length];
        result[0] = tag;
        len.CopyTo(result, 1);
        value.CopyTo(result, 1 + len.Length);
        return result;
    }

    private static byte[] EncodeLength(int n)
    {
        if (n < 0x80) return new[] { (byte)n };
        var tmp = new List<byte>();
        while (n > 0) { tmp.Insert(0, (byte)(n & 0xFF)); n >>= 8; }
        tmp.Insert(0, (byte)(0x80 | tmp.Count));
        return tmp.ToArray();
    }

    public static byte[] Integer(long n)
    {
        var bytes = new List<byte>();
        if (n == 0) bytes.Add(0);
        else
        {
            var negative = n < 0;
            while (n != 0 && n != -1) { bytes.Insert(0, (byte)(n & 0xFF)); n >>= 8; }
            if (bytes.Count == 0) bytes.Add(0);
            if (!negative && (bytes[0] & 0x80) != 0) bytes.Insert(0, 0);
            if (negative && (bytes[0] & 0x80) == 0) bytes.Insert(0, 0xFF);
        }
        return Tlv(0x02, bytes.ToArray());
    }

    public static byte[] Oid(string oid)
    {
        var parts = oid.Trim('.').Split('.').Select(int.Parse).ToArray();
        var buf = new List<byte> { (byte)(parts[0] * 40 + parts[1]) };
        foreach (var p in parts.Skip(2))
        {
            if (p == 0) { buf.Add(0); continue; }
            var seg = new List<byte>();
            var v = p;
            while (v > 0) { seg.Insert(0, (byte)(v & 0x7F)); v >>= 7; }
            for (var i = 0; i < seg.Count - 1; i++) buf.Add((byte)(seg[i] | 0x80));
            buf.Add(seg[^1]);
        }
        return Tlv(0x06, buf.ToArray());
    }

    public static string DecodeOid(byte[] data)
    {
        if (data.Length == 0) return string.Empty;
        var parts = new List<int> { data[0] / 40, data[0] % 40 };
        long v = 0;
        for (var i = 1; i < data.Length; i++)
        {
            v = (v << 7) | (uint)(data[i] & 0x7F);
            if ((data[i] & 0x80) == 0) { parts.Add((int)v); v = 0; }
        }
        return string.Join('.', parts);
    }

    public static (int Tag, byte[] Value, int Next) ReadTlv(byte[] data, int offset)
    {
        if (offset + 2 > data.Length) throw new FormatException("SNMP TLV 越界");
        var tag = data[offset++];
        int len = data[offset++];
        if ((len & 0x80) != 0)
        {
            var n = len & 0x7F;
            if (n == 0 || n > 4 || offset + n > data.Length) throw new FormatException("SNMP 长度不合法");
            len = 0;
            for (var i = 0; i < n; i++) len = (len << 8) | data[offset++];
        }
        if (offset + len > data.Length) throw new FormatException("SNMP TLV 长度越界");
        var value = new byte[len];
        Array.Copy(data, offset, value, 0, len);
        return (tag, value, offset + len);
    }
}

internal sealed class SnmpSession : IDisposable
{
    private readonly UdpClient _udp;
    private readonly byte[] _community;
    private int _requestId;

    public SnmpSession(string host, string community)
    {
        _udp = new UdpClient();
        _udp.Connect(host, 161);
        _community = Encoding.ASCII.GetBytes(string.IsNullOrWhiteSpace(community) ? "public" : community.Trim());
    }

    public void Dispose() => _udp.Dispose();

    public async Task<SnmpValue?> GetAsync(string oid, CancellationToken ct)
    {
        var r = await RequestAsync(0xA0, oid, ct).ConfigureAwait(false);
        return r?.Value;
    }

    public async Task<(string Oid, SnmpValue Value)?> GetNextAsync(string oid, CancellationToken ct)
    {
        var r = await RequestAsync(0xA1, oid, ct).ConfigureAwait(false);
        if (r is null) return null;
        return (r.Value.Oid, r.Value.Value);
    }

    public async Task<List<(string Suffix, SnmpValue Value)>> WalkColumnAsync(string tableBase, string column, CancellationToken ct)
    {
        var root = $"{tableBase}.{column}";
        var prefix = root + ".";
        var rows = new List<(string, SnmpValue)>();
        var current = root;
        for (var i = 0; i < 64; i++)
        {
            var next = await GetNextAsync(current, ct).ConfigureAwait(false);
            if (next is null) break;
            var oid = next.Value.Oid.TrimStart('.');
            if (!oid.StartsWith(prefix, StringComparison.Ordinal)) break;
            rows.Add((oid[prefix.Length..], next.Value.Value));
            current = oid;
        }
        return rows;
    }

    private async Task<(string Oid, SnmpValue Value)?> RequestAsync(byte pduTag, string oid, CancellationToken ct)
    {
        for (var attempt = 0; attempt < 2; attempt++)
        {
            var requestId = ++_requestId;
            var vb = SnmpBer.Tlv(0x30, Concat(SnmpBer.Oid(oid), SnmpBer.Tlv(0x05, Array.Empty<byte>())));
            var pdu = SnmpBer.Tlv(pduTag, Concat(SnmpBer.Integer(requestId), SnmpBer.Integer(0), SnmpBer.Integer(0), SnmpBer.Tlv(0x30, vb)));
            var msg = SnmpBer.Tlv(0x30, Concat(SnmpBer.Integer(1), SnmpBer.Tlv(0x04, _community), pdu));
            using var attemptCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            attemptCts.CancelAfter(TimeSpan.FromMilliseconds(1500));
            try
            {
                await _udp.SendAsync(msg, msg.Length).ConfigureAwait(false);
                var resp = await _udp.ReceiveAsync(attemptCts.Token).ConfigureAwait(false);
                return ParseResponse(resp.Buffer);
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
            catch (OperationCanceledException) { /* 本次超时，重试一次 */ }
            catch { return null; }
        }
        return null;
    }

    private static (string Oid, SnmpValue Value)? ParseResponse(byte[] data)
    {
        var (t, seq, _) = SnmpBer.ReadTlv(data, 0);
        if (t != 0x30) return null;
        var p = 0;
        var (_, ver, p1) = SnmpBer.ReadTlv(seq, p); p = p1;
        var (_, comm, p2) = SnmpBer.ReadTlv(seq, p); p = p2;
        var (ptag, pdu, _) = SnmpBer.ReadTlv(seq, p);
        if (ptag != 0xA2) return null;
        var q = 0;
        var (_, rid, q1) = SnmpBer.ReadTlv(pdu, q); q = q1;
        var (_, err, q2) = SnmpBer.ReadTlv(pdu, q); q = q2;
        var (_, erridx, q3) = SnmpBer.ReadTlv(pdu, q); q = q3;
        if (new SnmpValue(0x02, err).AsLong() != 0) return null;
        var (_, vbl, _) = SnmpBer.ReadTlv(pdu, q);
        var (_, vb, _) = SnmpBer.ReadTlv(vbl, 0);
        var (_, oidBytes, r1) = SnmpBer.ReadTlv(vb, 0);
        var (vt, value, _) = SnmpBer.ReadTlv(vb, r1);
        return (SnmpBer.DecodeOid(oidBytes), new SnmpValue(vt, value));
    }

    private static byte[] Concat(params byte[][] parts)
    {
        var total = parts.Sum(p => p.Length);
        var result = new byte[total];
        var pos = 0;
        foreach (var p in parts) { p.CopyTo(result, pos); pos += p.Length; }
        return result;
    }
}

/// <summary>把 PJL / IPP / SNMP 的探测结果合成为界面显示；纯函数，便于单测。</summary>
public static class PrinterStatusComposer
{
    public static PrinterStatusSnapshot Compose(
        string printerName, string backend, bool virtualPrinter, bool offline, bool triedPjl,
        PjlStatus? pjl, IppStatusInfo? ipp, SnmpStatusInfo? snmp,
        PrinterEntry? entry = null, HpEwsInfo? ews = null, string? webUrl = null)
    {
        if (virtualPrinter)
            return new PrinterStatusSnapshot("虚拟", Join("打印机：" + printerName, "后台状态：" + backend, "设备状态：虚拟/文件打印机，无设备状态", "提示：虚拟/文件打印机没有可探测的设备状态。"),
                ReadinessText: "● 虚拟", ReadinessTip: "虚拟/文件打印机不探测实际出纸能力。", ReadinessLevel: 0)
            { WebUrl = webUrl };
        if (offline)
            return new PrinterStatusSnapshot("离线", Join("打印机：" + printerName, "后台状态：" + backend, "设备状态：离线（未探测设备）", "提示：打印机当前离线；其他电脑提交的作业无法在本机队列看到。"),
                ReadinessText: "● 不可打印", ReadinessTip: "打印机离线，不可打印。", ReadinessLevel: 2)
            { WebUrl = webUrl };

        var supplies = BuildSupplies(snmp);
        var trays = BuildTrays(snmp);
        var alerts = BuildAlerts(ipp, snmp, pjl);
        var critical = alerts.Issues.FirstOrDefault(i => i.Critical);
        var warnings = alerts.Issues.Where(i => !i.Critical).ToList();
        var ippState = ipp?.State ?? 0;

        string shortText;
        if (backend is not ("就绪" or "打印中" or "处理中")) shortText = backend;
        else if (critical is { Short: not null }) shortText = critical.Short;
        else if (ippState == 4) shortText = "正在打印";
        else if (ippState == 5) shortText = ipp!.Reasons.Any(r => r.Contains("pause", StringComparison.OrdinalIgnoreCase)) ? "暂停" : "已停止";
        else if (pjl?.Online == false) shortText = "离线";
        else if (pjl is not null)
        {
            var label = PjlStatusParser.ShortLabel(pjl);
            shortText = (label is "在线" or "未知" && ippState == 3) ? "就绪" : label;
        }
        else if (ippState == 3) shortText = "就绪";
        else if (backend is "打印中" or "处理中") shortText = backend;
        else shortText = "未知";
        var readiness = ComputeReadiness(backend, pjl, ipp, snmp, critical, warnings, shortText);

        var lines = new List<string>
        {
            $"打印机：{printerName}",
            $"后台状态：{backend}",
        };
        var stateBits = new List<string>();
        if (ipp is not null) stateBits.Add($"IPP：{IppStateLabel(ipp.State)}");
        if (pjl is not null) stateBits.Add($"PJL：{PjlStatusParser.ShortLabel(pjl)}{(string.IsNullOrWhiteSpace(pjl.Code) ? "" : $"（CODE={pjl.Code}）")}");
        lines.Add($"设备状态：{shortText}" + (stateBits.Count > 0 ? $"（{string.Join("，", stateBits)}）" : ""));
        var model = !string.IsNullOrWhiteSpace(ipp?.Model) ? ipp!.Model : snmp?.Model ?? string.Empty;
        var serial = !string.IsNullOrWhiteSpace(snmp?.Serial) ? snmp!.Serial : ews?.Serial ?? string.Empty;
        if (model.Length > 0) lines.Add($"设备型号：{model}" + (serial.Length == 0 ? "" : $"（序列号 {serial}）"));
        else if (serial.Length > 0) lines.Add($"序列号：{serial}");
        if (ews?.ProductNumber is { Length: > 0 } productNumber) lines.Add($"产品号：{productNumber}");
        if (ipp?.DeviceId is { Length: > 0 } deviceId)
        {
            var firmware = ExtractFirmware(deviceId);
            if (firmware.Length > 0) lines.Add($"固件：{firmware}");
        }
        if (entry is not null)
        {
            if (!string.IsNullOrWhiteSpace(entry.DriverName)) lines.Add($"驱动：{entry.DriverName}");
            if (!string.IsNullOrWhiteSpace(entry.Port)) lines.Add($"端口：{entry.Port}");
            lines.Add($"本地队列：{entry.LocalJobCount} 个作业");
        }
        if (ipp is not null)
        {
            var ippBits = new List<string> { $"状态 {IppStateLabel(ipp.State)}" };
            if (ipp.Reasons.Count > 0) ippBits.Add("原因 " + string.Join(", ", ipp.Reasons));
            if (ipp.QueuedJobs is int q) ippBits.Add($"排队 {q}");
            if (ipp.AcceptingJobs == false) ippBits.Add("自报不接受新作业");
            lines.Add("IPP：" + string.Join("；", ippBits));
            if (ipp.ValidateJob == IppValidateJobOutcome.Accepted)
                lines.Add("复核：Validate-Job 成功（未实际打印）→ IPP“不接受新作业”按固件误报处理");
            else if (ipp.ValidateJob == IppValidateJobOutcome.Rejected)
                lines.Add("复核：Validate-Job 被拒 → 打印机当前不接受新作业");
            else if (ipp.ValidateJob == IppValidateJobOutcome.Inconclusive)
                lines.Add("复核：Validate-Job 未能确认（不支持或响应异常）");
            if (ipp.AlertDescriptions.Count > 0) lines.Add("IPP 告警原文：" + string.Join("；", ipp.AlertDescriptions));
            var capabilities = BuildCapabilities(ipp);
            if (capabilities.Length > 0) lines.Add("能力：" + capabilities);
        }
        if (alerts.Issues.Count > 0)
        {
            lines.Add("告警：");
            foreach (var a in alerts.Issues) lines.Add($"  {(a.Critical ? "●" : "○")} {a.Text}" + (string.IsNullOrWhiteSpace(a.Description) ? "" : $" — {a.Description}"));
        }
        else if (snmp is not null || ipp is not null) lines.Add("告警：无");
        if (snmp?.Supplies.Count > 0)
        {
            lines.Add("耗材：");
            foreach (var s in snmp.Supplies)
            {
                var pct = s.Percent is int p ? $"{p}%" : "未知";
                var raw = s.Name.Contains(';') ? $"，{s.Name.Split(';', 2)[1].Trim()}" : "";
                var detail = s.MaxCapacity > 0 && s.Level >= 0 ? $"{s.Level} / {s.MaxCapacity}{raw}" : raw.TrimStart('，');
                lines.Add($"  {s.DisplayName}：{pct}" + (detail.Length > 0 ? $"（{detail}）" : ""));
            }
        }
        if (snmp?.Trays.Count > 0)
        {
            lines.Add("纸盒：");
            foreach (var t in snmp.Trays)
            {
                var pct = t.Percent is int p ? $"{p}%" : "未知";
                var meta = string.Join("，", new[] { ShortTrayName(t.Name), FriendlyMedia(t.MediaName), t.MediaType }.Where(x => !string.IsNullOrWhiteSpace(x)).Distinct());
                lines.Add($"  {meta}：{pct}" + (t.MaxCapacity > 0 && t.Level >= 0 ? $"（{t.Level} / {t.MaxCapacity} 张）" : ""));
            }
        }
        if (ews is not null)
        {
            var ewsBits = new List<string>();
            if (ews.TotalImpressions is long totalImpressions) ewsBits.Add($"累计印量：{totalImpressions} 页");
            if (ews.JamEvents is long jamEvents) ewsBits.Add($"卡纸事件：{jamEvents} 次");
            if (ews.EstimatedPagesRemaining is long remaining) ewsBits.Add($"碳粉预计剩余：约 {remaining} 页");
            if (ewsBits.Count > 0)
            {
                lines.Add("HP 网页数据（只读）：");
                foreach (var bit in ewsBits) lines.Add("  " + bit);
            }
        }
        var pages = pjl?.PageCount ?? snmp?.PageCount;
        if (ews?.TotalImpressions is null && pages is int pg) lines.Add($"累计页数：{pg}");
        if (pjl is not null) lines.Add($"设备面板：{(string.IsNullOrWhiteSpace(pjl.Display) ? "—" : pjl.Display)}；在线：{(pjl.Online == true ? "是" : pjl.Online == false ? "否" : "未知")}");
        var sources = new List<string>();
        if (ipp is not null) sources.Add("IPP");
        if (ipp?.ValidateJob is IppValidateJobOutcome.Accepted or IppValidateJobOutcome.Rejected or IppValidateJobOutcome.Inconclusive)
            sources.Add("Validate-Job");
        if (snmp is not null) sources.Add("SNMP");
        if (pjl is not null) sources.Add("PJL（端口 9100）");
        if (ews is not null) sources.Add("HP 网页");
        lines.Add("探测方式：" + (sources.Count > 0 ? string.Join(" + ", sources) : triedPjl ? "PJL（无响应或不支持）" : "仅后台状态（该端口不支持网络探测）"));
        var probedAt = DateTime.Now;
        lines.Add($"探测时间：{probedAt:HH:mm:ss}");
        lines.Add("提示：其他电脑提交的作业无法在本机队列看到；设备状态来自打印机自身，可能短暂滞后。");
        return new PrinterStatusSnapshot(shortText, string.Join(Environment.NewLine, lines),
            supplies.Text, supplies.Tip, supplies.Level,
            trays.Text, trays.Tip, trays.Level,
            alerts.Text, alerts.Tip, alerts.Level,
            readiness.Text, readiness.Tip, readiness.Level)
        {
            Model = model,
            WebUrl = webUrl,
            ProbedAt = probedAt,
        };
    }

    /// <summary>
    /// “是否可打印”的结论单独算，不和设备状态文案混在一起：
    /// ● 可打印（绿，1） / ● 不可打印（红，2） / ● 未知（灰，0）。
    /// 阻断项：离线、后台错误/暂停、严重硬件告警（卡纸/开门/出纸满等）、IPP 停止或不收新作业、
    /// 无 IPP 时 PJL 面板报错、所有主纸盒都空。耗材余量 0%/耗尽（含碳粉）只是提醒，不单独判不可打印：
    /// 实测 HP M128fn 碳粉 0%/toner-low-warning 仍能打印，兼容耗材或寿命计数也可能是误报。
    /// 无 IPP 时 PJL 面板的纯耗材提示（ShortLabel 归为“缺粉”，如“墨粉不足/TONER LOW”）同样只作提醒，
    /// 对应提醒由 BuildAlerts 写入 warnings 并保留到 ReadinessTip；离线/卡纸/门开/错误/纸路异常/缺纸仍阻断。
    /// </summary>
    private static (string Text, string Tip, int Level) ComputeReadiness(
        string backend, PjlStatus? pjl, IppStatusInfo? ipp, SnmpStatusInfo? snmp, Issue? critical, List<Issue> warnings, string shortText)
    {
        if (backend is not ("就绪" or "打印中" or "处理中"))
            return ("● 不可打印", $"不可打印：Windows 后台状态为「{backend}」。", 2);

        var blockers = new List<string>();
        if (critical is { Short: not null }) blockers.Add(critical.Text);
        if (ipp?.AcceptingJobs == false && ipp.ValidateJob == IppValidateJobOutcome.Rejected)
            blockers.Add("打印机不接受新作业（Validate-Job 被拒）");
        if (ipp?.State == 5) blockers.Add("打印机已停止" + (ipp.Reasons.Count > 0 ? $"（{string.Join(", ", ipp.Reasons)}）" : ""));
        if (ipp is null && pjl is not null)
        {
            var panel = PjlStatusParser.ShortLabel(pjl);
            if (pjl.Online == false || panel is "离线") blockers.Add("离线");
            else if (panel is not ("就绪" or "在线" or "正在打印" or "处理中" or "预热" or "缺粉"))
                blockers.Add($"设备面板：{panel}");
        }
        if (blockers.Count > 0) return ("● 不可打印", "不可打印：" + string.Join("；", blockers) + "。", 2);
        if (ipp?.AcceptingJobs == false &&
            ipp.ValidateJob is not (IppValidateJobOutcome.Accepted or IppValidateJobOutcome.Rejected))
            return ("● 未知", "无法确认是否可打印：IPP 自报不接受新作业，Validate-Job 未能复核。", 0);

        var hasState = backend is "打印中" or "处理中"
            || ipp?.State is 3 or 4
            || (ipp is null && pjl?.Online == true);
        if (!hasState)
            return ("● 未知", $"无法确认是否可打印：未取得 IPP/PJL 状态（后台状态：{backend}）。", 0);

        var notes = warnings.Select(w => w.Text).Where(t => t.Length > 0).Distinct().ToList();
        var tip = "当前可打印。" + (notes.Count > 0 ? "注意：" + string.Join("；", notes) + "（不影响其他纸盒/其他作业时仍可打印）。" : "");
        if (ipp is { AcceptingJobs: false, ValidateJob: IppValidateJobOutcome.Accepted })
            tip += "说明：IPP 自报不接受新作业，但 Validate-Job 复核成功，判定为固件误报。";
        return ("● 可打印", tip, 1);
    }

    private static string IppStateLabel(int state) => state switch { 3 => "空闲", 4 => "处理中", 5 => "已停止", _ => "未知" };

    private static string BuildCapabilities(IppStatusInfo ipp)
    {
        var parts = new List<string>();
        if (ipp.ColorSupported is bool color) parts.Add(color ? "彩色" : "黑白");
        if (ipp.SidesSupported.Count > 0)
        {
            var duplex = ipp.SidesSupported.Any(s => s.StartsWith("two-sided", StringComparison.OrdinalIgnoreCase));
            parts.Add(duplex ? "支持双面" : "仅单面");
        }
        if (ipp.PagesPerMinute is int ppm && ppm > 0) parts.Add($"{ppm} 页/分钟");
        if (ipp.IppVersions.Count > 0) parts.Add("IPP " + string.Join("/", ipp.IppVersions));
        if (ipp.DocumentFormats.Count > 0)
            parts.Add("格式 " + string.Join("/", ipp.DocumentFormats.Select(FormatDocumentFormat).Distinct()));
        if (ipp.UriSecurity.Count > 0)
            parts.Add(ipp.UriSecurity.All(s => s.Equals("none", StringComparison.OrdinalIgnoreCase))
                ? "无 IPPS/TLS"
                : "IPPS：" + string.Join("/", ipp.UriSecurity));
        if (ipp.MediaReady.Count > 0)
        {
            var media = ipp.MediaReady.Select(FriendlyMediaName).Where(x => x.Length > 0).Distinct().ToList();
            if (media.Count > 0) parts.Add("纸张 " + string.Join("/", media));
        }
        return string.Join("；", parts);
    }

    private static string FormatDocumentFormat(string mime) => mime.ToLowerInvariant() switch
    {
        "image/urf" => "URF",
        "application/pclm" => "PCLm",
        "application/octet-stream" => "自动检测",
        "image/jpeg" => "JPEG",
        "application/pdf" => "PDF",
        "image/pwg-raster" => "PWG Raster",
        _ => mime,
    };

    private static string FriendlyMediaName(string media)
    {
        var m = Regex.Match(media, @"^iso_a(\d+)_", RegexOptions.IgnoreCase);
        if (m.Success) return "A" + m.Groups[1].Value;
        if (media.StartsWith("na_letter", StringComparison.OrdinalIgnoreCase)) return "Letter";
        if (media.StartsWith("na_legal", StringComparison.OrdinalIgnoreCase)) return "Legal";
        return media;
    }

    private static string ExtractFirmware(string deviceId)
    {
        var m = Regex.Match(deviceId, @"FWVER:(\d{8})", RegexOptions.IgnoreCase);
        if (!m.Success) return string.Empty;
        var s = m.Groups[1].Value;
        return $"{s[..4]}-{s[4..6]}-{s[6..8]}";
    }

    private static string Join(params string[] lines) => string.Join(Environment.NewLine, lines);

    private static (string Text, string Tip, int Level) BuildSupplies(SnmpStatusInfo? snmp)
    {
        if (snmp is null || snmp.Supplies.Count == 0) return ("—", "暂无耗材数据（打印机不支持或未返回 SNMP 耗材信息）", 0);
        var parts = new List<string>();
        var tips = new List<string>();
        var level = 1;
        foreach (var s in snmp.Supplies)
        {
            var pct = s.Percent;
            parts.Add(pct is int p ? $"{s.DisplayName} {p}%" : $"{s.DisplayName} —");
            tips.Add(pct is int p2
                ? $"{s.DisplayName}：{p2}%（{s.Level} / {s.MaxCapacity}）"
                : $"{s.DisplayName}：未知（{s.Name}）");
            if (pct is int p3)
            {
                if (p3 <= 5) level = 3;
                else if (p3 <= 15 && level < 3) level = 2;
            }
        }
        return (string.Join(" · ", parts), string.Join(Environment.NewLine, tips), level);
    }

    private static (string Text, string Tip, int Level) BuildTrays(SnmpStatusInfo? snmp)
    {
        if (snmp is null || snmp.Trays.Count == 0) return ("—", "暂无纸盒数据（打印机不支持或未返回 SNMP 纸盒信息）", 0);
        var parts = new List<string>();
        var tips = new List<string>();
        var level = 1;
        foreach (var t in snmp.Trays)
        {
            var shortName = ShortTrayName(t.Name);
            var pct = t.Percent;
            parts.Add(pct is null ? $"{shortName} —" : pct.Value == 0 ? $"{shortName} 空" : $"{shortName} {pct}%");
            tips.Add($"{t.Name}：{(pct is int p ? $"{p}%" : "未知")}" + (t.MaxCapacity > 0 && t.Level >= 0 ? $"（{t.Level} / {t.MaxCapacity} 张" : "（") + $"，{FriendlyMedia(t.MediaName)}" + (string.IsNullOrWhiteSpace(t.MediaType) ? "" : $"，{t.MediaType}") + "）");
            if (!t.IsBypass)
            {
                // 单个纸盒空/低只是提醒（其他纸盒仍可打印），用橙色；只有整机停止/严重告警才红色。
                if ((t.Status & 16) != 0 || pct is 0) level = 2;
                else if (pct is int p2 && p2 <= 15 && level < 2) level = 2;
            }
        }
        return (string.Join(" · ", parts), string.Join(Environment.NewLine, tips), level);
    }

    private sealed record Issue(string Short, string Text, string Description, bool Critical);

    private static (string Text, string Tip, int Level, List<Issue> Issues) BuildAlerts(IppStatusInfo? ipp, SnmpStatusInfo? snmp, PjlStatus? pjl)
    {
        var issues = new List<Issue>();
        if (snmp is not null)
        {
            foreach (var a in snmp.Alerts)
            {
                var mapped = DescribeAlert(a, snmp);
                var supplyAlert = a.Group == 11 || mapped.Short is "缺粉" or "耗材尽" or "耗材低";
                issues.Add(new Issue(mapped.Short, mapped.Text, a.Description, a.Severity == 3 && !supplyAlert));
            }
        }
        // SNMP 告警表为空时才用 IPP 原因补；有 SNMP 时 IPP 的 media-empty-report 只是同一事件的概括。
        if (issues.Count == 0 && ipp is not null)
        {
            foreach (var reason in ipp.Reasons)
            {
                var mapped = DescribeIppReason(reason);
                if (mapped is not null) issues.Add(new Issue(mapped.Value.Short, mapped.Value.Text, reason, mapped.Value.Critical));
            }
            if (issues.Count == 0 && ipp.State == 5) issues.Add(new Issue("已停止", "已停止", "printer-state=5", true));
            if (issues.Count == 0 && ipp.Alerts.Count > 0)
                for (var i = 0; i < ipp.Alerts.Count; i++)
                    issues.Add(new Issue("注意", ipp.Alerts[i], i < ipp.AlertDescriptions.Count ? ipp.AlertDescriptions[i] : string.Empty, false));
        }
        if (snmp is not null)
        {
            // 告警表可能只报单个纸盒空；所有主纸盒都空提升为阻断级。
            // 耗材归零只补提醒，不阻断：打印机可能仍继续打印，是否收作业由 IPP/Validate-Job/后台状态决定。
            var mainTrays = snmp.Trays.Where(t => !t.IsBypass && t.MaxCapacity > 0 && t.Percent is not null).ToList();
            if (mainTrays.Count > 0 && mainTrays.All(t => t.Percent == 0) && !issues.Any(i => i.Critical))
                issues.Add(new Issue("缺纸", "所有主纸盒都缺纸", "SNMP 主纸盒余量均为 0", true));
            foreach (var emptySupply in snmp.Supplies.Where(s => s.Percent == 0))
            {
                var display = emptySupply.DisplayName;
                if (issues.Any(i => i.Text.Contains(display, StringComparison.OrdinalIgnoreCase))) continue;
                var supplyText = display == "碳粉" ? "碳粉已用尽（仍可试打）" : $"{display}为 0%（仍可试打）";
                issues.Add(new Issue(display == "碳粉" ? "缺粉" : "耗材尽", supplyText, emptySupply.Name, false));
            }
        }
        // 无 IPP 时，PJL 面板的纯耗材提示（“缺粉”，含“墨粉不足/TONER LOW”等）只作提醒，不阻断。
        // 面板文字分不清“余量低/已用尽”，但按现行规则两者都只是提醒；若 SNMP 已给出耗材提醒则不重复。
        if (ipp is null && pjl is not null && PjlStatusParser.ShortLabel(pjl) is "缺粉"
            && !issues.Any(i => i.Text.Contains("碳粉", StringComparison.OrdinalIgnoreCase) || i.Text.Contains("耗材", StringComparison.OrdinalIgnoreCase)))
        {
            var panel = string.IsNullOrWhiteSpace(pjl.Display) ? "PJL 面板提示耗材不足" : pjl.Display;
            issues.Add(new Issue("缺粉", "耗材不足（仍可试打）", panel, false));
        }
        if (issues.Count == 0)
        {
            var hasSource = snmp is not null || ipp is not null;
            return (hasSource ? "无" : "—", hasSource ? "当前没有告警" : "暂无告警数据（打印机未返回 IPP/SNMP）", 0, issues);
        }
        var text = string.Join("；", issues.Select(i => i.Text).Distinct());
        var tip = string.Join(Environment.NewLine, issues.Select(i => $"{(i.Critical ? "【严重】" : "【提醒】")}{i.Text}" + (string.IsNullOrWhiteSpace(i.Description) ? "" : $"：{i.Description}")));
        return (text, tip, issues.Any(i => i.Critical) ? 3 : 2, issues);
    }

    private static (string Short, string Text) DescribeAlert(SnmpAlert a, SnmpStatusInfo snmp)
    {
        var d = a.Description ?? string.Empty;
        var has = (params string[] keys) => keys.Any(k => d.Contains(k, StringComparison.OrdinalIgnoreCase));
        string? action = a.Code switch
        {
            8 => "卡纸",
            3 or 5 or 18 => "门盖打开",
            10 => "寿命将尽",
            11 => "寿命已尽",
            12 => "快用完了",
            13 => "用尽/缺纸",
            14 => "将满",
            15 => "已满",
            _ => null,
        };
        var group = a.Group switch { 5 => "设备", 6 => "门盖", 8 => "纸盒", 9 => "出纸区", 10 => "打印组件", 11 => "耗材", 13 => "纸路", _ => "设备" };
        switch (a.Group)
        {
            case 8 when a.Code is 12 or 13:
                var tray = ShortTrayName(snmp.Trays.Count >= a.GroupIndex && a.GroupIndex > 0 ? snmp.Trays[a.GroupIndex - 1].Name : a.GroupIndex.ToString(CultureInfo.InvariantCulture));
                var word = a.Code == 12 ? "纸量低" : "缺纸";
                return (word, $"纸盒{tray} {word}");
            case 6 when a.Code is 3 or 5 or 18: return ("门开", "门盖打开");
            case 13 when a.Code == 8: return ("卡纸", "纸路卡纸");
            case 9 when a.Code is 14 or 15 || has("full"): return ("输出区满", a.Code == 14 ? "出纸区将满" : "出纸区已满");
            case 11:
                var supply = SupplyWord(d);
                if (a.Code == 13) return (supply is "碳粉" ? "缺粉" : "耗材尽", supply + "用尽");
                if (a.Code is 10 or 11) return (supply is "碳粉" ? "缺粉" : "耗材低", supply + (a.Code == 10 ? "寿命将尽" : "寿命已尽"));
                if (a.Code == 12) return ("耗材低", supply + "不足");
                break;
        }
        if (a.Code == 8 || has("jam", "卡纸")) return ("卡纸", group + "卡纸");
        if (a.Code is 3 or 5 or 18 || has("cover open", "door open", "open the", "door is open", "门盖打开")) return ("门开", group + "门盖打开");
        if (has("out of paper", "load paper", "paper empty", "out of paper", "缺纸", "装纸")) return ("缺纸", group + "缺纸");
        if (has("toner", "碳粉", "墨粉", "缺粉")) return ("缺粉", "碳粉不足");
        if (has("drum", "感光鼓", "硒鼓", "opc")) return ("耗材低", "感光鼓不足");
        if (has("full", "已满", "满")) return ("输出区满", group + "已满");
        if (has("paper low", "low paper", "纸量低")) return ("纸量低", "纸量低");
        if (has("error", "fault", "service", "错误", "故障")) return (a.Severity == 3 ? "错误" : "注意", a.Severity == 3 ? "设备故障" : "设备提醒");
        var text = string.IsNullOrWhiteSpace(d) ? (action ?? "设备提醒") : (d.Length <= 24 ? d : d[..24] + "…");
        return (a.Severity == 3 ? "错误" : "注意", $"{group}：{text}");
    }

    private static string SupplyWord(string description)
    {
        if (description.Contains("drum", StringComparison.OrdinalIgnoreCase) || description.Contains("感光鼓") || description.Contains("硒鼓") || description.Contains("opc", StringComparison.OrdinalIgnoreCase)) return "感光鼓";
        if (description.Contains("waste", StringComparison.OrdinalIgnoreCase) || description.Contains("废")) return "废粉";
        return "碳粉";
    }

    private static (string Short, string Text, bool Critical)? DescribeIppReason(string reason)
    {
        var r = reason.ToLowerInvariant();
        if (r.Contains("media-jam") || r == "jam") return ("卡纸", "卡纸", true);
        if (r.Contains("cover-open") || r.Contains("door-open") || r.Contains("interlock-open")) return ("门开", "门盖打开", true);
        if (r.Contains("media-empty")) return ("缺纸", "缺纸", false);
        if (r.Contains("marker-supply-empty") || r.Contains("toner-empty")) return ("缺粉", "耗材用尽（仍可试打）", false);
        if (r.Contains("marker-supply-low") || r.Contains("toner-low")) return ("耗材低", "耗材不足", false);
        if (r.Contains("media-low")) return ("纸量低", "纸量低", false);
        if (r.Contains("output-area-full")) return ("输出区满", "出纸区已满", true);
        if (r.Contains("output-area-almost-full")) return ("输出区将满", "出纸区将满", false);
        if (r.Contains("pause")) return ("暂停", "已暂停", false);
        if (r.Contains("offline") || r.Contains("shutdown")) return ("离线", "离线", false);
        if (r == "none") return null;
        if (r == "other") return ("注意", "打印机提醒", false);
        return null;
    }

    private static string ShortTrayName(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return "?";
        var n = name.Trim();
        if (n.Contains("bypass", StringComparison.OrdinalIgnoreCase) || n.Contains("旁路") || n.Contains("手送")) return "旁路";
        var m = System.Text.RegularExpressions.Regex.Match(n, @"(?:tray|纸盒|纸盘)\s*(\d+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        return m.Success ? m.Groups[1].Value : n;
    }

    private static string FriendlyMedia(string media)
    {
        if (string.IsNullOrWhiteSpace(media)) return "未知纸张";
        var m = System.Text.RegularExpressions.Regex.Match(media, @"iso[_-]?a(\d+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (m.Success) return "A" + m.Groups[1].Value;
        return media;
    }
}
