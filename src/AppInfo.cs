namespace DocxPrint;

/// <summary>程序身份信息：名称、版本、仓库地址集中在这里。</summary>
public static class AppInfo
{
    /// <summary>对外展示的中文名。</summary>
    public const string DisplayName = "文印助手";

    public const string RepoOwner = "n9isw274rt";
    public const string RepoName = "docx-batch-print";

    // 更新包备用下载镜像（只用本机脚本发布，不在 CI 里上传）
    public const string GiteeOwner = "kjhg345tr";
    public const string GiteeRepo = "docx-batch-print";

    public static string RepoUrl => $"https://github.com/{RepoOwner}/{RepoName}";
    public static string ReleasesUrl => RepoUrl + "/releases";
    public static string GiteeReleasesUrl => $"https://gitee.com/{GiteeOwner}/{GiteeRepo}/releases";
    public static string IssuesUrl => RepoUrl + "/issues";
    public static string LicenseUrl => RepoUrl + "/blob/main/LICENSE";

    public static Version Version =>
        typeof(AppInfo).Assembly.GetName().Version ?? new Version(1, 0, 0, 0);

    public static string VersionText => FormatVersion(Version);

    /// <summary>
    /// 常规版本显示三段（1.4.4）；微小修复用第四位且非 0 时显示四段（1.4.4.1）。
    /// 不要改回 ToString(3)：四位修复版的标题/关于/更新弹窗会丢掉第四位。
    /// </summary>
    public static string FormatVersion(Version version)
    {
        if (version.Build < 0) return version.ToString(2);
        if (version.Revision > 0) return version.ToString(4);
        return version.ToString(3);
    }
}
