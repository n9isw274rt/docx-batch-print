using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace DocxPrint;

public sealed record UpdateInfo(
    string Tag,
    Version Version,
    string PageUrl,
    string Notes,
    string? AssetUrl,
    string AssetName,
    string? SumsUrl,
    long AssetSize);

/// <summary>UpdateCheck.Ok 为 false 表示检查本身失败（网络/解析），与“已是最新”区分。</summary>
public sealed record UpdateCheck(bool Ok, UpdateInfo? Info);

/// <summary>
/// 更新检查与下载。检查失败一律静默（内网、代理、被墙都当没有更新），
/// 只有用户点了"立即更新"或开启了自动下载才会真正下载。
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

    private const string ApiLatest = "https://api.github.com/repos/{0}/{1}/releases/latest";

    public static async Task<UpdateCheck> CheckAsync(string? skippedVersion, CancellationToken ct)
    {
        try
        {
            var url = string.Format(ApiLatest, AppInfo.RepoOwner, AppInfo.RepoName);
            using var response = await Http.GetAsync(url, ct).ConfigureAwait(false);
            if (response.StatusCode != HttpStatusCode.OK) return new UpdateCheck(false, null);

            var json = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;

            if (!root.TryGetProperty("tag_name", out var tagProp)) return new UpdateCheck(false, null);
            var tag = tagProp.GetString();
            if (string.IsNullOrWhiteSpace(tag)) return new UpdateCheck(true, null);

            // 预发布版本不作为升级目标
            if (root.TryGetProperty("prerelease", out var pre) && pre.ValueKind == JsonValueKind.True)
                return new UpdateCheck(true, null);
            if (tag.Contains('-') || tag.Contains('+')) return new UpdateCheck(true, null);

            var version = ParseVersion(tag);
            if (version is null || version <= AppInfo.Version) return new UpdateCheck(true, null);
            if (!string.IsNullOrEmpty(skippedVersion) && version.ToString() == skippedVersion)
                return new UpdateCheck(true, null);

            var pageUrl = root.TryGetProperty("html_url", out var p) ? p.GetString() : null;
            var notes = root.TryGetProperty("body", out var b) ? b.GetString() : null;

            string? assetUrl = null;
            string? assetName = null;
            string? sumsUrl = null;
            long assetSize = 0;
            var bestScore = int.MaxValue;

            if (root.TryGetProperty("assets", out var assets) && assets.ValueKind == JsonValueKind.Array)
            {
                foreach (var asset in assets.EnumerateArray())
                {
                    var name = asset.TryGetProperty("name", out var n) ? n.GetString() : null;
                    if (string.IsNullOrEmpty(name)) continue;

                    if (name.Equals("SHA256SUMS.txt", StringComparison.OrdinalIgnoreCase))
                    {
                        sumsUrl = asset.TryGetProperty("browser_download_url", out var su) ? su.GetString() : sumsUrl;
                        continue;
                    }

                    // 评分：框架依赖单文件 exe 最好；其次框架依赖 zip；自包含包最后
                    var isExe = name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase);
                    var isZip = name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase);
                    if (!isExe && !isZip) continue;

                    var selfContained = name.Contains("selfcontained", StringComparison.OrdinalIgnoreCase);
                    var score = (isExe ? 0 : 2) + (selfContained ? 4 : 0);
                    if (score >= bestScore) continue;

                    bestScore = score;
                    assetName = name;
                    assetUrl = asset.TryGetProperty("browser_download_url", out var u) ? u.GetString() : null;
                    assetSize = asset.TryGetProperty("size", out var s) ? s.GetInt64() : 0;
                }
            }

            return new UpdateCheck(true, new UpdateInfo(tag, version, pageUrl ?? AppInfo.ReleasesUrl,
                notes ?? string.Empty, assetUrl, assetName ?? string.Empty, sumsUrl, assetSize));
        }
        catch
        {
            return new UpdateCheck(false, null);
        }
    }

    /// <summary>下载更新包到指定路径，返回是否成功。</summary>
    public static async Task<bool> DownloadAsync(string url, string destination,
        IProgress<long>? progress, CancellationToken ct)
    {
        try
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
                uri.Scheme != Uri.UriSchemeHttps) return false;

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

            if (total > 0 && received != total) return false;   // 不完整，丢弃
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// 用 Release 里的 SHA256SUMS.txt 校验下载文件。返回 null 表示拿不到校验清单（无法验证）。
    /// </summary>
    public static async Task<bool?> VerifyAsync(string filePath, string assetName, string? sumsUrl, CancellationToken ct)
    {
        if (string.IsNullOrEmpty(sumsUrl) || string.IsNullOrEmpty(assetName)) return null;

        try
        {
            var text = await Http.GetStringAsync(sumsUrl, ct).ConfigureAwait(false);
            string? expected = null;
            foreach (var raw in text.Split('\n'))
            {
                var line = raw.Trim();
                if (line.Length == 0) continue;
                var parts = line.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length < 2) continue;
                var name = parts[^1].TrimStart('*');
                if (!name.Equals(assetName, StringComparison.OrdinalIgnoreCase)) continue;
                expected = parts[0].Trim().ToUpperInvariant();
                break;
            }

            if (expected is null) return null;

            await using var fs = File.OpenRead(filePath);
            var hash = await SHA256.HashDataAsync(fs, ct).ConfigureAwait(false);
            var actual = Convert.ToHexString(hash);
            return string.Equals(actual, expected, StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return null;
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
