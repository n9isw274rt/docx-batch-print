using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace DocxPrint;

/// <summary>
/// 关于页与问题反馈用的运行环境/诊断信息。只读注册表和运行时，不创建 WPS COM 实例。
/// </summary>
public static class AppDiagnostics
{
    public static string AppDirectory
    {
        get
        {
            var path = Environment.ProcessPath;
            var dir = string.IsNullOrEmpty(path) ? null : Path.GetDirectoryName(path);
            return string.IsNullOrEmpty(dir) ? AppContext.BaseDirectory.TrimEnd('\\') : dir;
        }
    }

    public static string DataDirectory => AppSettings.DataDir;

    public static string LogDirectory => Path.Combine(AppSettings.DataDir, "logs");

    /// <summary>如 1.4.1+b2d946f... → 1.4.1（b2d946f）；没有构建信息时只返回版本。</summary>
    public static string BuildText
    {
        get
        {
            var info = typeof(AppInfo).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?
                .InformationalVersion;
            if (string.IsNullOrWhiteSpace(info)) return AppInfo.VersionText;
            var plus = info.IndexOf('+');
            if (plus < 0 || plus == info.Length - 1) return AppInfo.VersionText;
            var commit = info[(plus + 1)..].Trim();
            if (commit.Length > 7) commit = commit[..7];
            return $"{AppInfo.VersionText}（{commit}）";
        }
    }

    public static string OsText()
    {
        var text = RuntimeInformation.OSDescription.Trim();
        if (text.StartsWith("Microsoft ", StringComparison.OrdinalIgnoreCase)) text = text["Microsoft ".Length..];
        return text + (Environment.Is64BitOperatingSystem ? "（64 位）" : "（32 位）");
    }

    public static string RuntimeText() => RuntimeInformation.FrameworkDescription;

    /// <summary>
    /// 是否可用只看当前 Word 后端 ProgID 的注册；WPS 版本只读注册表，不启动程序。
    /// </summary>
    public static string WpsText()
    {
        var progId = ExternalTools.ResolveWordProgId(AppSettings.ReadSnapshot().ExternalWordProgId);
        var registered = ExternalTools.IsRegistered(progId);
        var version = ReadWpsVersion();

        if (!string.Equals(progId, ExternalTools.WpsWordProgId, StringComparison.OrdinalIgnoreCase))
            return registered
                ? $"{ExternalTools.WordDisplayName(progId)}（{progId}，版本未知）"
                : $"未检测到 {ExternalTools.WordDisplayName(progId)}（{progId} 未注册）";

        if (version is not null)
            return registered
                ? $"WPS Office {version}"
                : $"WPS {version}（未注册 KWPS.Application，可能无法打印）";

        return registered
            ? "WPS（KWPS.Application 已注册，版本未知）"
            : "未检测到（需要安装 WPS Office）";
    }

    public static string BuildTextForClipboard()
    {
        var lines = new List<string>
        {
            $"{AppInfo.DisplayName} {AppInfo.VersionText}",
            $"构建: {BuildText}",
            $"系统: {OsText()}",
            $"运行时: {RuntimeText()}",
            $"WPS: {WpsText()}",
            $"程序: {Path.Combine(AppDirectory, Path.GetFileName(Environment.ProcessPath ?? "DocxPrint.exe"))}",
            $"数据: {DataDirectory}",
            $"日志: {LogDirectory}",
        };
        return string.Join(Environment.NewLine, lines);
    }

    private static string? ReadWpsVersion()
    {
        return ReadCommon("Version", RegistryHive.CurrentUser, RegistryView.Default)
               ?? ReadCommon("Version", RegistryHive.LocalMachine, RegistryView.Registry64)
               ?? ReadCommon("Version", RegistryHive.LocalMachine, RegistryView.Registry32);
    }

    private static string? ReadCommon(string valueName, RegistryHive hive, RegistryView view)
    {
        try
        {
            using var baseKey = RegistryKey.OpenBaseKey(hive, view);
            using var key = baseKey.OpenSubKey(@"Software\Kingsoft\Office\6.0\Common");
            return (key?.GetValue(valueName) as string)?.Trim() is { Length: > 0 } value ? value : null;
        }
        catch
        {
            return null;
        }
    }
}
