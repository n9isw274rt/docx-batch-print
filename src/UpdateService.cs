using System.Net;
using System.Text.Json;

namespace DocxPrint;

public sealed record UpdateInfo(
    string Tag,
    Version Version,
    string PageUrl,
    string Notes,
    string? AssetUrl,
    long AssetSize);

/// <summary>
/// 更新检查与下载。检查失败一律静默（内网、代理、被墙都当没有更新），
/// 只有用户点了"立即更新"才会真正下载。
/// </summary>
public static class UpdateService
{
    private static readonly HttpClient Http = CreateClient();

    private static HttpClient CreateClient()
    {
        var handler = new HttpClientHandler { AutomaticDecompression = DecompressionMethods.All };
        var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(15) };
        client.DefaultRequestHeaders.UserAgent.ParseAdd($"DocxPrint/{AppInfo.VersionText}");
        client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
        return client;
    }

    private const string ApiLatest =
        "https://api.github.com/repos/{0}/{1}/releases/latest";

    public static async Task<UpdateInfo?> CheckAsync(string? skippedVersion, CancellationToken ct)
    {
        try
        {
            var url = string.Format(ApiLatest, AppInfo.RepoOwner, AppInfo.RepoName);
            using var response = await Http.GetAsync(url, ct).ConfigureAwait(false);
            if (response.StatusCode != HttpStatusCode.OK) return null;

            var json = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;

            if (!root.TryGetProperty("tag_name", out var tagProp)) return null;
            var tag = tagProp.GetString();
            if (string.IsNullOrWhiteSpace(tag)) return null;

            var version = ParseVersion(tag);
            if (version is null || version <= AppInfo.Version) return null;
            if (!string.IsNullOrEmpty(skippedVersion) && version.ToString() == skippedVersion) return null;

            var pageUrl = root.TryGetProperty("html_url", out var p) ? p.GetString() : null;
            var notes = root.TryGetProperty("body", out var b) ? b.GetString() : null;

            string? assetUrl = null;
            long assetSize = 0;
            if (root.TryGetProperty("assets", out var assets) && assets.ValueKind == JsonValueKind.Array)
            {
                foreach (var asset in assets.EnumerateArray())
                {
                    var name = asset.TryGetProperty("name", out var n) ? n.GetString() : null;
                    if (name is null) continue;
                    if (!name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase)) continue;
                    // 优先框架依赖小包；自包含包体积大，仅在没有别的包时退而求其次
                    if (name.Contains("selfcontained", StringComparison.OrdinalIgnoreCase)) continue;

                    assetUrl = asset.TryGetProperty("browser_download_url", out var u) ? u.GetString() : null;
                    assetSize = asset.TryGetProperty("size", out var s) ? s.GetInt64() : 0;
                    break;
                }
            }

            return new UpdateInfo(tag, version, pageUrl ?? AppInfo.ReleasesUrl,
                notes ?? string.Empty, assetUrl, assetSize);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>下载更新包到指定路径，返回是否成功。</summary>
    public static async Task<bool> DownloadAsync(string url, string destination,
        IProgress<long>? progress, CancellationToken ct)
    {
        try
        {
            using var response = await Http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
            if (response.StatusCode != HttpStatusCode.OK) return false;

            var total = response.Content.Headers.ContentLength ?? 0;
            await using var source = await response.Content.ReadAsStreamAsync(ct).ConfigureAwait(false);
            await using var target = File.Create(destination);

            var buffer = new byte[81920];
            long received = 0;
            int read;
            while ((read = await source.ReadAsync(buffer, ct).ConfigureAwait(false)) > 0)
            {
                await target.WriteAsync(buffer.AsMemory(0, read), ct).ConfigureAwait(false);
                received += read;
                if (total > 0) progress?.Report(received * 100 / total);
            }
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>"v1.2.3" / "1.2" / "1.2.3-beta" 都能解析。</summary>
    public static Version? ParseVersion(string tag)
    {
        var text = tag.Trim().TrimStart('v', 'V');
        var cut = text.IndexOfAny(new[] { '-', '+' });
        if (cut >= 0) text = text[..cut];

        var parts = text.Split('.');
        if (parts.Length == 1) text += ".0.0";
        else if (parts.Length == 2) text += ".0";

        return Version.TryParse(text, out var version) ? version : null;
    }
}
