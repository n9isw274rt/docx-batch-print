using System.Net;
using System.Text.Json;

namespace DocxPrint;

public sealed record UpdateInfo(string Tag, Version Version, string Url);

/// <summary>
/// 只做"发现新版本"，不做自更新（替换正在运行的 exe 会有权限/杀软/占用一堆麻烦）。
/// 失败一律静默：内网、代理、被墙，都当没有更新。
/// </summary>
public static class UpdateService
{
    private static readonly HttpClient Http = CreateClient();

    private static HttpClient CreateClient()
    {
        var client = new HttpClient { Timeout = TimeSpan.FromSeconds(6) };
        client.DefaultRequestHeaders.UserAgent.ParseAdd($"DocxPrint/{AppInfo.VersionText}");
        client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
        return client;
    }

    public static async Task<UpdateInfo?> CheckAsync(CancellationToken ct)
    {
        try
        {
            var api = $"https://api.github.com/repos/{AppInfo.RepoOwner}/{AppInfo.RepoName}/releases/latest";
            using var response = await Http.GetAsync(api, ct).ConfigureAwait(false);
            if (response.StatusCode != HttpStatusCode.OK) return null;

            var json = await response.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;

            if (!root.TryGetProperty("tag_name", out var tagProp)) return null;
            var tag = tagProp.GetString();
            if (string.IsNullOrWhiteSpace(tag)) return null;

            var url = root.TryGetProperty("html_url", out var urlProp) ? urlProp.GetString() : null;
            if (string.IsNullOrWhiteSpace(url)) url = AppInfo.ReleasesUrl;

            var version = ParseVersion(tag);
            if (version is null || version <= AppInfo.Version) return null;

            return new UpdateInfo(tag, version, url);
        }
        catch
        {
            return null;   // 网络问题不是错误，静默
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
