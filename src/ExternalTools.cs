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
/// 自动策略：留空优先 WPS（KWPS.Application / KET.Application），未注册时回退 Microsoft Office
/// （Word.Application / Excel.Application）。用户可在设置 → 外部工具中覆盖 ProgID / 进程名 / PDF 路径。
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
        if (IsRegistered(WpsWordProgId)) return WpsWordProgId;
        if (IsRegistered(WordProgId)) return WordProgId;
        return WpsWordProgId;
    }

    public static string ResolveSpreadsheetProgId(string? configured)
    {
        var text = Normalize(configured);
        if (text.Length > 0) return text;
        if (IsRegistered(WpsSpreadsheetProgId)) return WpsSpreadsheetProgId;
        if (IsRegistered(ExcelProgId)) return ExcelProgId;
        return WpsSpreadsheetProgId;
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
        try
        {
            using var prog = Registry.ClassesRoot.OpenSubKey(progId);
            if (prog is null) return string.Empty;
            var clsid = prog.GetValue(null) as string;
            if (string.IsNullOrWhiteSpace(clsid))
            {
                using var clsidKey = prog.OpenSubKey("CLSID");
                clsid = clsidKey?.GetValue(null) as string;
            }
            if (string.IsNullOrWhiteSpace(clsid)) return string.Empty;
            using var server = Registry.ClassesRoot.OpenSubKey($@"CLSID\{clsid.Trim()}\LocalServer32");
            var command = (server?.GetValue(null) as string)?.Trim();
            if (string.IsNullOrWhiteSpace(command)) return string.Empty;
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
            return string.Equals(exe, "rundll32", StringComparison.OrdinalIgnoreCase) ? string.Empty : exe;
        }
        catch { return string.Empty; }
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
