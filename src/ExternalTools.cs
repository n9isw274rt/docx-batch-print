using Microsoft.Win32;

namespace DocxPrint;

/// <summary>外部工具设置（全部留空 = 自动检测；用户覆盖值保存在 settings.json）。</summary>
public sealed record ExternalToolSettings(
    string WordProgId,
    string WordProcessName,
    string SpreadsheetProgId,
    string SpreadsheetProcessName,
    string PdfEditorPath)
{
    public static ExternalToolSettings From(AppSettings cfg) => new(
        cfg.ExternalWordProgId ?? string.Empty,
        cfg.ExternalWordProcessName ?? string.Empty,
        cfg.ExternalSpreadsheetProgId ?? string.Empty,
        cfg.ExternalSpreadsheetProcessName ?? string.Empty,
        cfg.ExternalPdfEditorPath ?? string.Empty);

    public void ApplyTo(AppSettings cfg)
    {
        cfg.ExternalWordProgId = (WordProgId ?? string.Empty).Trim();
        cfg.ExternalWordProcessName = (WordProcessName ?? string.Empty).Trim();
        cfg.ExternalSpreadsheetProgId = (SpreadsheetProgId ?? string.Empty).Trim();
        cfg.ExternalSpreadsheetProcessName = (SpreadsheetProcessName ?? string.Empty).Trim();
        cfg.ExternalPdfEditorPath = (PdfEditorPath ?? string.Empty).Trim().Trim('"');
    }
}

public sealed record ExternalToolStatus(
    string Effective,
    string ProcessName,
    string DisplayName,
    bool Available,
    string Detail,
    bool WatchdogReady = true);

/// <summary>
/// 外部程序/COM 后端的解析与自动检测。所有检测只读注册表/文件系统，不启动 WPS、Word 或其他程序。
/// 自动策略：Word 按 .docx 的 Windows 默认打开程序映射 WPS/Word，判断不出才 WPS→Word；
/// 表格保留已验证的 WPS（KET.Application）优先，未注册才按 .xlsx 默认关联回退 Excel；
/// PDF 依次从 .pdf 默认程序、类关联、App Paths、卸载信息与常见安装目录找 PDFXEdit.exe。
/// 用户可在设置 → 外部工具中覆盖 ProgID / 进程名 / PDF 路径。
/// </summary>
public static class ExternalTools
{
    public const string WpsWordProgId = "KWPS.Application";
    public const string WordProgId = "Word.Application";
    public const string WpsSpreadsheetProgId = "KET.Application";
    public const string ExcelProgId = "Excel.Application";

    public static string Normalize(string? value) => string.IsNullOrWhiteSpace(value) ? string.Empty : value.Trim();

    public static string ResolveWordProgId(string? configured)
    {
        var text = Normalize(configured);
        if (text.Length > 0) return text;
        var associated = DetectAssociatedProgId(".docx", isSpreadsheet: false);
        if (associated is not null && IsRegistered(associated)) return associated;
        if (IsRegistered(WpsWordProgId)) return WpsWordProgId;
        if (IsRegistered(WordProgId)) return WordProgId;
        return WpsWordProgId;
    }

    public static string ResolveSpreadsheetProgId(string? configured)
    {
        var text = Normalize(configured);
        if (text.Length > 0) return text;
        // 表格的 WPS 专用打印路径已验证，微软 Excel 后端未回归；两者都装时优先 WPS，
        // 只有 WPS 表格未注册时才回退到系统默认关联对应的 Excel。
        if (IsRegistered(WpsSpreadsheetProgId)) return WpsSpreadsheetProgId;
        var associated = DetectAssociatedProgId(".xlsx", isSpreadsheet: true);
        if (associated is not null && IsRegistered(associated)) return associated;
        if (IsRegistered(ExcelProgId)) return ExcelProgId;
        return WpsSpreadsheetProgId;
    }

    /// <summary>按 Windows 的 .docx/.xlsx 默认打开程序（UserChoice，其次 HKCR 扩展名）推断对应的已支持后端。</summary>
    private static string? DetectAssociatedProgId(string extension, bool isSpreadsheet)
    {
        try
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var progId in EnumerateDefaultProgIds(extension))
            {
                if (!seen.Add(progId)) continue;
                var exe = ReadProgIdExecutable(progId);
                var mapped = MapDefaultHandler(progId, exe, isSpreadsheet);
                if (mapped is not null) return mapped;
            }
        }
        catch { }
        return null;
    }

    /// <summary>纯映射：默认打开程序 exe / ProgID 到本程序支持的 Word 或表格 ProgID。</summary>
    internal static string? MapDefaultHandler(string? progId, string? executablePath, bool isSpreadsheet)
    {
        var exe = Path.GetFileNameWithoutExtension(executablePath ?? string.Empty);
        var id = Normalize(progId);
        if (isSpreadsheet)
        {
            if (exe.Equals("et", StringComparison.OrdinalIgnoreCase) ||
                Path.GetFileNameWithoutExtension(id).Equals("et", StringComparison.OrdinalIgnoreCase) ||
                id.Contains("ket", StringComparison.OrdinalIgnoreCase) ||
                id.Contains("wps", StringComparison.OrdinalIgnoreCase) ||
                id.Contains("kingsoft", StringComparison.OrdinalIgnoreCase))
                return WpsSpreadsheetProgId;
            if (exe.Equals("excel", StringComparison.OrdinalIgnoreCase) ||
                id.Contains("excel", StringComparison.OrdinalIgnoreCase))
                return ExcelProgId;
            return null;
        }
        if (exe.Equals("wps", StringComparison.OrdinalIgnoreCase) ||
            id.Contains("kwps", StringComparison.OrdinalIgnoreCase) ||
            id.Contains("wps", StringComparison.OrdinalIgnoreCase) ||
            id.Contains("kingsoft", StringComparison.OrdinalIgnoreCase))
            return WpsWordProgId;
        if (exe.Equals("winword", StringComparison.OrdinalIgnoreCase) ||
            id.Contains("word", StringComparison.OrdinalIgnoreCase))
            return WordProgId;
        return null;
    }

    private static List<string> EnumerateDefaultProgIds(string extension)
    {
        var ids = new List<string>();
        foreach (var view in RegistryViews())
        {
            try
            {
                using var cu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view);
                using var choice = cu.OpenSubKey($@"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\{extension}\UserChoice");
                if (Normalize(choice?.GetValue("ProgId") as string) is { Length: > 0 } chosen)
                    ids.Add(chosen);
            }
            catch { }
        }
        foreach (var view in RegistryViews())
        {
            try
            {
                using var cr = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view);
                using var cu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view);
                using var cuClasses = cu.OpenSubKey(@"Software\Classes");
                foreach (var root in new[] { cr, cuClasses })
                {
                    if (root is null) continue;
                    var id = string.Empty;
                    try
                    {
                        using var extKey = root.OpenSubKey(extension);
                        id = Normalize(extKey?.GetValue(null) as string);
                    }
                    catch { }
                    if (id.Length > 0) ids.Add(id);
                }
            }
            catch { }
        }
        return ids;
    }

    private static string? ReadProgIdExecutable(string progId)
    {
        foreach (var view in RegistryViews())
        {
            foreach (var hive in new[] { RegistryHive.ClassesRoot, RegistryHive.CurrentUser })
            {
                try
                {
                    using var root = RegistryKey.OpenBaseKey(hive, view);
                    var sub = hive == RegistryHive.CurrentUser ? $@"Software\Classes\{progId}" : progId;
                    using var key = root.OpenSubKey(sub + @"\shell\open\command");
                    var exe = ExtractExecutable(key?.GetValue(null) as string);
                    if (exe is not null) return exe;
                }
                catch { }
            }
        }
        return null;
    }

    private static IEnumerable<RegistryView> RegistryViews()
    {
        yield return RegistryView.Registry64;
        if (Environment.Is64BitOperatingSystem) yield return RegistryView.Registry32;
    }

    private static string? ExtractExecutable(string? command)
    {
        if (string.IsNullOrWhiteSpace(command)) return null;
        var s = command.Trim();
        if (s.StartsWith('"'))
        {
            var end = s.IndexOf('"', 1);
            return end > 1 ? s[1..end] : null;
        }
        var i = s.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
        return i > 0 ? s[..(i + 4)].Trim() : null;
    }

    public static string ResolveWordProcessName(string? configured, string resolvedProgId)
    {
        var text = Normalize(configured);
        if (text.Length > 0) return text;
        return DefaultProcessName(resolvedProgId, isSpreadsheet: false);
    }

    public static string ResolveSpreadsheetProcessName(string? configured, string resolvedProgId)
    {
        var text = Normalize(configured);
        if (text.Length > 0) return text;
        return DefaultProcessName(resolvedProgId, isSpreadsheet: true);
    }

    private static string DefaultProcessName(string progId, bool isSpreadsheet)
    {
        var id = Normalize(progId);
        if (isSpreadsheet)
        {
            if (string.Equals(id, WpsSpreadsheetProgId, StringComparison.OrdinalIgnoreCase) ||
                id.Contains("ket", StringComparison.OrdinalIgnoreCase)) return "et";
            if (string.Equals(id, ExcelProgId, StringComparison.OrdinalIgnoreCase) ||
                id.Contains("excel", StringComparison.OrdinalIgnoreCase)) return "EXCEL";
            return string.Empty;
        }
        if (string.Equals(id, WpsWordProgId, StringComparison.OrdinalIgnoreCase) ||
            id.Contains("kwps", StringComparison.OrdinalIgnoreCase)) return "wps";
        if (string.Equals(id, WordProgId, StringComparison.OrdinalIgnoreCase) ||
            id.Contains("word.application", StringComparison.OrdinalIgnoreCase)) return "WINWORD";
        return ProcessNameFromProgId(id);
    }

    /// <summary>自定义 ProgID 的兜底：从 HKCR\CLSID\{...}\LocalServer32 的 exe 路径推导进程名（只读注册表）。</summary>
    private static string ProcessNameFromProgId(string progId)
    {
        foreach (var view in RegistryViews())
        {
            try
            {
                using var root = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view);
                using var prog = root.OpenSubKey(progId);
                if (prog is null) continue;
                var clsid = prog.GetValue(null) as string;
                if (string.IsNullOrWhiteSpace(clsid))
                {
                    using var clsidKey = prog.OpenSubKey("CLSID");
                    clsid = clsidKey?.GetValue(null) as string;
                }
                if (string.IsNullOrWhiteSpace(clsid)) continue;
                using var server = root.OpenSubKey($@"CLSID\{clsid.Trim()}\LocalServer32");
                var command = (server?.GetValue(null) as string)?.Trim();
                if (string.IsNullOrWhiteSpace(command)) continue;
                string path;
                if (command.StartsWith('"'))
                {
                    var end = command.IndexOf('"', 1);
                    path = end > 1 ? command[1..end] : command.Trim('"');
                }
                else
                {
                    var space = command.IndexOfAny(new[] { ' ', '\t' });
                    path = space > 0 ? command[..space] : command;
                }
                var exe = Path.GetFileNameWithoutExtension(path.Trim());
                if (!string.Equals(exe, "rundll32", StringComparison.OrdinalIgnoreCase) && exe.Length > 0)
                    return exe;
            }
            catch
            {
                // 换下一个注册表视图
            }
        }
        return string.Empty;
    }

    public static bool IsRegistered(string? progId) =>
        !string.IsNullOrWhiteSpace(progId) && Type.GetTypeFromProgID(progId) is not null;

    public static string WordDisplayName(string? progId)
    {
        var id = Normalize(progId);
        if (string.Equals(id, WordProgId, StringComparison.OrdinalIgnoreCase)) return "Microsoft Word";
        if (string.Equals(id, WpsWordProgId, StringComparison.OrdinalIgnoreCase)) return "WPS 文字";
        return string.IsNullOrEmpty(id) ? "Word" : id;
    }

    public static string SpreadsheetDisplayName(string? progId)
    {
        var id = Normalize(progId);
        if (string.Equals(id, ExcelProgId, StringComparison.OrdinalIgnoreCase)) return "Microsoft Excel";
        if (string.Equals(id, WpsSpreadsheetProgId, StringComparison.OrdinalIgnoreCase)) return "WPS 表格";
        return string.IsNullOrEmpty(id) ? "表格" : id;
    }

    public static ExternalToolStatus ProbeWord(ExternalToolSettings settings)
    {
        var progId = ResolveWordProgId(settings.WordProgId);
        var process = ResolveWordProcessName(settings.WordProcessName, progId);
        var registered = IsRegistered(progId);
        var detail = registered
            ? $"已注册；进程名：{(process.Length > 0 ? process : "（未推导，可手填）")}"
            : "COM 未注册：请安装 WPS / Microsoft Word，或在上面填写可用的 ProgID。";
        if (registered && process.Length == 0)
            detail += "；进程名未知：卡死时无法自动重启或强制停止，请手填进程名";
        return new ExternalToolStatus(progId, process, WordDisplayName(progId), registered, detail, process.Length > 0);
    }

    public static ExternalToolStatus ProbeSpreadsheet(ExternalToolSettings settings)
    {
        var progId = ResolveSpreadsheetProgId(settings.SpreadsheetProgId);
        var process = ResolveSpreadsheetProcessName(settings.SpreadsheetProcessName, progId);
        var registered = IsRegistered(progId);
        var detail = registered
            ? $"已注册；进程名：{(process.Length > 0 ? process : "（未推导，可手填）")}"
            : "COM 未注册：请安装 WPS 表格 / Microsoft Excel，或在上面填写可用的 ProgID。";
        if (registered && process.Length == 0)
            detail += "；进程名未知：卡死时无法自动重启或强制停止，请手填进程名";
        return new ExternalToolStatus(progId, process, SpreadsheetDisplayName(progId), registered, detail, process.Length > 0);
    }

    public static ExternalToolStatus ProbePdf(ExternalToolSettings settings)
    {
        var path = PdfXChangeCli.FindEditorPath(settings.PdfEditorPath);
        if (path is null)
        {
            var configured = Normalize(settings.PdfEditorPath).Trim('"');
            return new ExternalToolStatus(
                configured.Length > 0 ? configured : "PDFXEdit.exe",
                string.Empty,
                "PDF-XChange Editor",
                false,
                configured.Length > 0 ? "手动填写的路径不存在，或不是 PDF-XChange Editor。" : "自动检测未找到 PDFXEdit.exe；请安装或手动填写路径。");
        }
        return new ExternalToolStatus(path, Path.GetFileNameWithoutExtension(path), "PDF-XChange Editor", true, "路径存在");
    }
}
