using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;

namespace DocxPrint;

/// <summary>HP 嵌入式网页（EWS）只读补充信息。</summary>
public sealed record HpEwsInfo(
    string Serial,
    string ProductNumber,
    long? TotalImpressions,
    long? JamEvents,
    long? EstimatedPagesRemaining);

/// <summary>
/// HP EWS 只读补充探测：产品页给序列号/产品号，用量页给累计印量、卡纸事件和碳粉预计剩余页数。
/// 端点只存在于部分 HP 机型；404/超时/非 HP 都返回 null，不影响主探测。
/// </summary>
public static class HpEwsStatusProbe
{
    private static readonly HttpClient Http = CreateHttp();

    private static HttpClient CreateHttp()
    {
        var handler = new HttpClientHandler { UseProxy = false, AllowAutoRedirect = true };
        return new HttpClient(handler) { Timeout = Timeout.InfiniteTimeSpan };
    }

    public static async Task<HpEwsInfo?> TryProbeAsync(string host, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(1.5));
        try
        {
            var baseUrl = $"http://{host}";
            var configTask = TryGetAsync($"{baseUrl}/DevMgmt/ProductConfigDyn.xml", timeout.Token);
            var usageTask = TryGetAsync($"{baseUrl}/DevMgmt/ProductUsageDyn.xml", timeout.Token);
            await Task.WhenAll(configTask, usageTask).ConfigureAwait(false);
            return Parse(configTask.Result, usageTask.Result);
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { throw; }
        catch { return null; }
    }

    public static HpEwsInfo? Parse(string? configXml, string? usageXml)
    {
        var config = configXml ?? string.Empty;
        var usage = usageXml ?? string.Empty;
        var serial = Tag(config, "SerialNumber");
        var productNumber = Tag(config, "ProductNumber");
        var printer = Section(usage, "PrinterSubunit");
        var consumable = Section(usage, "ConsumableSubunit");
        var total = LongTag(printer, "TotalImpressions");
        var jams = LongTag(printer, "JamEvents");
        var remaining = LongTag(consumable, "EstimatedPagesRemaining");
        if (serial.Length == 0 && productNumber.Length == 0 && total is null && jams is null && remaining is null)
            return null;
        return new HpEwsInfo(serial, productNumber, total, jams, remaining);
    }

    private static async Task<string> TryGetAsync(string url, CancellationToken ct)
    {
        try
        {
            using var response = await Http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode) return string.Empty;
            return await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string Section(string xml, string name)
    {
        var escaped = Regex.Escape(name);
        var m = Regex.Match(xml, $"<pudyn:{escaped}>[\\s\\S]*?</pudyn:{escaped}>", RegexOptions.IgnoreCase);
        return m.Success ? m.Value : string.Empty;
    }

    private static string Tag(string xml, string name)
    {
        var escaped = Regex.Escape(name);
        var m = Regex.Match(xml, $"<(?:dd|pudyn|pldyn):{escaped}>([^<]*)</(?:dd|pudyn|pldyn):{escaped}>", RegexOptions.IgnoreCase);
        return m.Success ? WebUtility.HtmlDecode(m.Groups[1].Value).Trim() : string.Empty;
    }

    private static long? LongTag(string xml, string name)
    {
        var text = Tag(xml, name);
        return long.TryParse(text, out var value) ? value : null;
    }
}
