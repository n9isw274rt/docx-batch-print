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

/// <summary>下载结果；UsedGitee=true 表示更新包来自 Gitee 镜像（默认源）。</summary>
public sealed record UpdateDownload(bool Ok, bool UsedGitee);

public enum UpdateVerificationStatus { Verified, Mismatch, Unavailable }

/// <summary>校验结果；只有 Verified 才允许安装，缺失/损坏的清单绝不能当成通过。</summary>
public sealed record UpdateVerification(bool Ok, UpdateVerificationStatus Status, string Message);

/// <summary>
/// 更新检查与下载。检查失败一律静默（内网、代理、被墙都当没有更新），
/// 只有用户点了"立即更新"或开启了自动下载才会真正下载。
/// </summary>
public static class UpdateService
{
    private static readonly HttpClient Http = CreateClient(TimeSpan.FromSeconds(15));

    // 自包含更新包约 66MB，15 秒的 API 超时会把它掐断；下载单独给足时间，由调用方 CancellationToken 控制总时限。
    private static readonly HttpClient DownloadHttp = CreateClient(TimeSpan.FromMinutes(15));

    private const long SelfContainedExeMinBytes = 16L * 1024 * 1024;

    private static HttpClient CreateClient(TimeSpan timeout)
    {
        var handler = new HttpClientHandler { AutomaticDecompression = DecompressionMethods.All };
        var client = new HttpClient(handler) { Timeout = timeout };
        client.DefaultRequestHeaders.UserAgent.ParseAdd($"DocxPrint/{AppInfo.VersionText}");
        client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
        return client;
    }

    private const string ApiLatest = "https://api.github.com/repos/{0}/{1}/releases/latest";

    /// <summary>
    /// Gitee 发布镜像的同一文件名下载地址。app 的备用下载只认这个路径，
    /// 因此发布时要把 GitHub 的 exe / zip 与 SHA256SUMS.txt 原样镜像到 Gitee。
    /// </summary>
    public static string? GiteeMirrorUrl(string? tag, string? fileName)
    {
        if (string.IsNullOrWhiteSpace(tag) || string.IsNullOrWhiteSpace(fileName)) return null;
        var t = Uri.EscapeDataString(tag.Trim());
        var f = Uri.EscapeDataString(fileName.Trim());
        return $"https://gitee.com/{AppInfo.GiteeOwner}/{AppInfo.GiteeRepo}/releases/download/{t}/{f}";
    }

    /// <summary>校验清单必须跟更新包的实际下载来源一致，不能把 Gitee 包配 GitHub 清单或反之。</summary>
    public static string? ChecksumUrlForSource(UpdateInfo info, bool usedGitee) =>
        usedGitee ? GiteeMirrorUrl(info.Tag, "SHA256SUMS.txt") : info.SumsUrl;

    public static async Task<UpdateCheck> CheckAsync(CancellationToken ct)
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

            var pageUrl = root.TryGetProperty("html_url", out var p) ? p.GetString() : null;
            var notes = root.TryGetProperty("body", out var b) ? b.GetString() : null;

            string? assetUrl = null;
            string? assetName = null;
            string? sumsUrl = null;
            long assetSize = 0;
            var bestScore = int.MaxValue;
            var preferSelfContained = IsRunningSelfContained();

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

                    // 评分：优先选与当前部署方式一致的资产——框架依赖版选精简 exe，
                    // 带运行时版选 selfcontained exe；类型不匹配时 +4，仅作为没有匹配资产时的兜底。
                    var score = ScoreUpdateAsset(name, preferSelfContained);
                    if (score < 0 || score >= bestScore) continue;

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

    /// <summary>下载单个 URL（旧调用方/测试）；更新流程用下面的 DownloadUpdateAsync。</summary>
    public static Task<bool> DownloadAsync(string url, string destination,
        IProgress<long>? progress, CancellationToken ct) =>
        TryDownloadAsync(url, destination, progress, ct);

    /// <summary>
    /// 默认从 Gitee 发布镜像下载更新包；连接失败、超时或内容不完整时，自动回退 GitHub Release。
    /// 小包（约 300 KB）给 Gitee 40 秒，大包给 2 分钟；GitHub 兜底沿用调用方的总超时。
    /// 校验清单必须跟下载来源一致：UsedGitee 决定 VerifyAsync 用 Gitee 还是 GitHub 的 SHA256SUMS。
    /// </summary>
    public static async Task<UpdateDownload> DownloadUpdateAsync(UpdateInfo info, string destination,
        IProgress<long>? progress, CancellationToken ct)
    {
        var giteeUrl = GiteeMirrorUrl(info.Tag, info.AssetName);
        if (giteeUrl is not null)
        {
            using var primaryCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            primaryCts.CancelAfter(info.AssetSize >= SelfContainedExeMinBytes
                ? TimeSpan.FromMinutes(2)
                : TimeSpan.FromSeconds(40));
            if (await TryDownloadAsync(giteeUrl, destination, progress, primaryCts.Token).ConfigureAwait(false))
                return new UpdateDownload(true, true);
            if (ct.IsCancellationRequested) return new UpdateDownload(false, false);
        }

        if (info.AssetUrl is not null &&
            await TryDownloadAsync(info.AssetUrl, destination, progress, ct).ConfigureAwait(false))
            return new UpdateDownload(true, false);

        return new UpdateDownload(false, false);
    }

    private static async Task<bool> TryDownloadAsync(string url, string destination,
        IProgress<long>? progress, CancellationToken ct)
    {
        try
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
                uri.Scheme != Uri.UriSchemeHttps) return false;

            progress?.Report(0);
            using var response = await DownloadHttp.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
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
    /// 用 Release 里的 SHA256SUMS.txt 校验下载文件。失败关闭：清单/文件/请求任一不可用都返回 Ok=false。
    /// </summary>
    public static Task<UpdateVerification> VerifyAsync(string filePath, string assetName, string? sumsUrl, CancellationToken ct) =>
        VerifyAsync(filePath, assetName, sumsUrl, ct, static (url, token) => Http.GetStringAsync(url, token));

    internal static async Task<UpdateVerification> VerifyAsync(string filePath, string assetName, string? sumsUrl,
        CancellationToken ct, Func<string, CancellationToken, Task<string>> getManifest)
    {
        if (string.IsNullOrWhiteSpace(sumsUrl) || string.IsNullOrWhiteSpace(assetName))
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "缺少校验清单地址或文件名");
        if (!Uri.TryCreate(sumsUrl, UriKind.Absolute, out var sumsUri) || sumsUri.Scheme != Uri.UriSchemeHttps)
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "校验清单地址不是 HTTPS");

        string text;
        try
        {
            text = await getManifest(sumsUrl, ct).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "校验已取消或超时");
        }
        catch
        {
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "无法获取校验清单");
        }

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
        if (expected is null)
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "校验清单中没有该文件");

        try
        {
            await using var fs = File.OpenRead(filePath);
            var hash = await SHA256.HashDataAsync(fs, ct).ConfigureAwait(false);
            var actual = Convert.ToHexString(hash);
            if (string.Equals(actual, expected, StringComparison.OrdinalIgnoreCase))
                return new UpdateVerification(true, UpdateVerificationStatus.Verified, "SHA256 已验证");
            return new UpdateVerification(false, UpdateVerificationStatus.Mismatch, "SHA256 与校验清单不一致");
        }
        catch (OperationCanceledException)
        {
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "校验已取消或超时");
        }
        catch
        {
            return new UpdateVerification(false, UpdateVerificationStatus.Unavailable, "无法读取更新包");
        }
    }

    /// <summary>
    /// 当前进程是否来自带运行时的自包含版。框架依赖单文件只有几百 KB，
    /// 自包含单文件约 66MB，按 exe 体积粗判即可；判断失败按框架依赖处理。
    /// </summary>
    public static bool IsRunningSelfContained()
    {
        try
        {
            var path = Environment.ProcessPath;
            return !string.IsNullOrEmpty(path) && File.Exists(path) && IsSelfContainedExeSize(new FileInfo(path).Length);
        }
        catch
        {
            return false;
        }
    }

    public static bool IsSelfContainedExeSize(long bytes) => bytes >= SelfContainedExeMinBytes;

    /// <summary>
    /// 给 Release 资产打分：与当前部署方式匹配的 exe 最优（0），匹配的 zip 次之（2）；
    /// 类型不匹配 +4 仅作兜底。返回 -1 表示不是可下载资产（如 SHA256SUMS.txt）。
    /// </summary>
    public static int ScoreUpdateAsset(string? name, bool preferSelfContained)
    {
        if (string.IsNullOrEmpty(name)) return -1;
        var isExe = name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase);
        var isZip = name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase);
        if (!isExe && !isZip) return -1;

        var selfContained = name.Contains("selfcontained", StringComparison.OrdinalIgnoreCase);
        return (isExe ? 0 : 2) + (selfContained == preferSelfContained ? 0 : 4);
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
