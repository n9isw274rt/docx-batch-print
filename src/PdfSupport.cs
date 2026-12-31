using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace DocxPrint;

/// <summary>轻量 PDF 页数探测：扫描页面对象；同时解压 FlateDecode 的对象流（ObjStm），覆盖压缩 xref 的 PDF。</summary>
public static class PdfPageCounter
{
    private static readonly Regex PageToken = new(@"/Type\s*/Page(?![A-Za-z])", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public static bool TryGetPageCount(string path, out int pages, out string? error)
    {
        pages = 0;
        error = null;
        try
        {
            var data = File.ReadAllBytes(path);
            if (data.Length < 8)
            {
                error = "PDF 文件为空或太小。";
                return false;
            }
            var raw = Encoding.Latin1.GetString(data);
            var count = PageToken.Matches(raw).Count;
            count += CountCompressedPageObjects(data);
            if (count <= 0)
            {
                error = "无法读取 PDF 页数（文件可能已加密、损坏或不是标准 PDF）。";
                return false;
            }
            pages = count;
            return true;
        }
        catch (Exception ex)
        {
            error = "读取 PDF 失败：" + ex.Message;
            return false;
        }
    }

    private static int CountCompressedPageObjects(byte[] data)
    {
        var count = 0;
        var pos = 0;
        while (pos < data.Length)
        {
            var streamPos = IndexOfAscii(data, "stream", pos);
            if (streamPos < 0) break;
            // 跳过 endstream 中的 stream
            if (streamPos >= 3 && data[streamPos - 1] == 'd' && data[streamPos - 2] == 'n' && data[streamPos - 3] == 'e')
            {
                pos = streamPos + 6;
                continue;
            }
            // 对象流字典通常就在 stream 前面；只解压 /Type /ObjStm + /FlateDecode 的流，避免把页面内容文本误当对象。
            var prefixStart = Math.Max(0, streamPos - 1600);
            var prefix = Encoding.Latin1.GetString(data, prefixStart, streamPos - prefixStart);
            if (!prefix.Contains("/ObjStm", StringComparison.OrdinalIgnoreCase) ||
                !prefix.Contains("/FlateDecode", StringComparison.OrdinalIgnoreCase))
            {
                pos = streamPos + 6;
                continue;
            }
            var start = streamPos + 6;
            if (start < data.Length && data[start] == '\r') start++;
            if (start < data.Length && data[start] == '\n') start++;
            var end = IndexOfAscii(data, "endstream", start);
            if (end < 0) break;
            try
            {
                var length = end - start;
                while (length > 0 && (data[start + length - 1] == '\n' || data[start + length - 1] == '\r')) length--;
                using var ms = new MemoryStream(data, start, length, writable: false);
                using var z = new ZLibStream(ms, CompressionMode.Decompress);
                using var reader = new StreamReader(z, Encoding.Latin1);
                count += PageToken.Matches(reader.ReadToEnd()).Count;
            }
            catch { /* 损坏/非标准压缩流跳过；原文计数仍可用 */ }
            pos = end + 9;
        }
        return count;
    }

    private static int IndexOfAscii(byte[] data, string needle, int start)
    {
        ReadOnlySpan<byte> pattern = Encoding.ASCII.GetBytes(needle);
        var span = data.AsSpan();
        var i = start;
        while (i <= data.Length - pattern.Length)
        {
            var found = span[i..].IndexOf(pattern);
            if (found < 0) return -1;
            return i + found;
        }
        return -1;
    }
}

/// <summary>一批 PDF 打印调用的份数与该批完整的参数串。</summary>
public sealed record PdfArgumentBatch(int Copies, string Arguments);

/// <summary>
/// 使用系统默认 PDF 工具（PDF-XChange Editor）的命令行静默打印。
/// 实测（Editor 10.7）：必须带 default=no;showui=no 才按 printer/pages 参数工作；它没有 copies 参数，
/// 无间隔时用重复文件路径一次输出多份（超过命令行安全长度再分批），设了间隔时仍每份单独调用。
/// </summary>
public static class PdfXChangeCli
{
    /// <summary>传给 PDFXEdit.exe 的参数串安全上限，低于 Windows 命令行 32767 字符限制。</summary>
    public const int MaxArgumentsLength = 30000;

    /// <summary>手动覆盖路径必须是存在的 PDFXEdit.exe，或其版本信息明确表明是 PDF-XChange Editor；不把任意 exe 当作 PDF 工具。</summary>
    public static bool IsPdfXChangeEditor(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return false;
        try
        {
            var full = Path.GetFullPath(path);
            if (!File.Exists(full)) return false;
            if (string.Equals(Path.GetFileName(full), "PDFXEdit.exe", StringComparison.OrdinalIgnoreCase)) return true;
            var info = FileVersionInfo.GetVersionInfo(full);
            return (info.OriginalFilename ?? string.Empty).Contains("PDFXEdit", StringComparison.OrdinalIgnoreCase) ||
                   (info.ProductName ?? string.Empty).Contains("PDF-XChange Editor", StringComparison.OrdinalIgnoreCase) ||
                   (info.FileDescription ?? string.Empty).Contains("PDF-XChange", StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    public static string? FindEditorPath(string? overridePath = null)
    {
        if (!string.IsNullOrWhiteSpace(overridePath))
        {
            try
            {
                var custom = Path.GetFullPath(overridePath.Trim().Trim('"'));
                return IsPdfXChangeEditor(custom) ? custom : null;
            }
            catch
            {
                return null;
            }
        }

        // 1) 用户当前的 .pdf 默认打开程序（UserChoice 指向 Applications\PDFXEdit.exe 或自定义 ProgID）
        foreach (var view in RegistryViews())
        {
            try
            {
                var progId = ReadRegistryString(RegistryHive.CurrentUser, view,
                    @"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.pdf\UserChoice", "ProgId");
                if (!string.IsNullOrWhiteSpace(progId) && ExistingEditor(FindExecutableForProgId(progId, view)) is { } fromChoice)
                    return fromChoice;
            }
            catch { }
        }

        // 2) 老系统/策略环境下没有 UserChoice 时，看 .pdf 的类关联默认 ProgID
        foreach (var view in RegistryViews())
        {
            try
            {
                var progId = ReadRegistryString(RegistryHive.ClassesRoot, view, ".pdf")
                             ?? ReadRegistryString(RegistryHive.CurrentUser, view, @"Software\Classes\.pdf");
                if (!string.IsNullOrWhiteSpace(progId) && ExistingEditor(FindExecutableForProgId(progId, view)) is { } fromClass)
                    return fromClass;
            }
            catch { }
        }

        // 3) App Paths（同时看 64/32 位视图和 HKLM/HKCU）
        foreach (var view in RegistryViews())
        {
            foreach (var hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                var value = ReadRegistryString(hive, view,
                    @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\PDFXEdit.exe");
                if (ExistingEditor(ExtractExecutable(value)) is { } fromAppPaths) return fromAppPaths;
                if (Directory.Exists(value) && ExistingEditor(Path.Combine(value, "PDFXEdit.exe")) is { } fromAppDir) return fromAppDir;
            }
        }

        // 4) 未安装到 App Paths 的安装（卸载信息/安装目录），覆盖自定义盘符/用户目录安装
        foreach (var view in RegistryViews())
        {
            foreach (var hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (var exe in FindFromUninstall(hive, view))
                    if (ExistingEditor(exe) is { } fromUninstall) return fromUninstall;
            }
        }

        // 5) 常见安装目录（环境变量优先，不写死系统盘）
        var folders = new List<string>();
        foreach (var root in new[]
                 {
                     Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                     Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                     Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                 })
        {
            if (string.IsNullOrWhiteSpace(root)) continue;
            folders.Add(Path.Combine(root, "Tracker Software", "PDF Editor"));
            folders.Add(Path.Combine(root, "PDF-XChange Editor"));
            folders.Add(Path.Combine(root, "Programs", "PDF-XChange Editor"));
        }
        folders.AddRange(new[]
        {
            @"D:\Program Files\PDFEditor", @"C:\Program Files\PDFEditor",
        });
        foreach (var folder in folders.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (ExistingEditor(Path.Combine(folder, "PDFXEdit.exe")) is { } direct) return direct;
            if (ExistingEditor(Path.Combine(folder, "bin", "PDFXEdit.exe")) is { } bin) return bin;
        }
        return null;
    }

    private static IEnumerable<RegistryView> RegistryViews()
    {
        yield return RegistryView.Registry64;
        if (Environment.Is64BitOperatingSystem) yield return RegistryView.Registry32;
    }

    private static string? ReadRegistryString(RegistryHive hive, RegistryView view, string subKey, string? valueName = null)
    {
        try
        {
            using var root = RegistryKey.OpenBaseKey(hive, view);
            using var key = root.OpenSubKey(subKey);
            return key?.GetValue(valueName) as string;
        }
        catch { return null; }
    }

    private static string? FindExecutableForProgId(string progId, RegistryView view)
    {
        var command = ReadRegistryString(RegistryHive.ClassesRoot, view, progId + @"\shell\open\command")
                      ?? ReadRegistryString(RegistryHive.CurrentUser, view, @"Software\Classes\" + progId + @"\shell\open\command");
        return ExtractExecutable(command);
    }

    private static string? ExistingEditor(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return null;
        try
        {
            var full = Path.GetFullPath(path.Trim().Trim('"'));
            return IsPdfXChangeEditor(full) ? full : null;
        }
        catch { return null; }
    }

    private static IEnumerable<string> FindFromUninstall(RegistryHive hive, RegistryView view)
    {
        var found = new List<string>();
        foreach (var basePath in new[]
                 {
                     @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
                     @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall",
                 })
        {
            try
            {
                using var root = RegistryKey.OpenBaseKey(hive, view);
                using var uninstall = root.OpenSubKey(basePath);
                if (uninstall is null) continue;
                foreach (var name in uninstall.GetSubKeyNames())
                {
                    try
                    {
                        using var key = uninstall.OpenSubKey(name);
                        if (key is null) continue;
                        var display = (key.GetValue("DisplayName") as string) ?? string.Empty;
                        var publisher = (key.GetValue("Publisher") as string) ?? string.Empty;
                        var isPdfXChange = display.Contains("PDF-XChange", StringComparison.OrdinalIgnoreCase) ||
                                           publisher.Contains("Tracker Software", StringComparison.OrdinalIgnoreCase) ||
                                           name.Contains("PDFXEdit", StringComparison.OrdinalIgnoreCase);
                        if (!isPdfXChange) continue;
                        foreach (var valueName in new[] { "DisplayIcon", "InstallLocation", "UninstallString" })
                        {
                            var raw = key.GetValue(valueName) as string;
                            if (string.IsNullOrWhiteSpace(raw)) continue;
                            var cleaned = raw.Trim().Trim('"');
                            var comma = cleaned.LastIndexOf(',');
                            if (comma > 0 && int.TryParse(cleaned[(comma + 1)..].Trim(), out _)) cleaned = cleaned[..comma].Trim().Trim('"');
                            if (cleaned.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                            {
                                var dir = Path.GetDirectoryName(cleaned);
                                if (!string.IsNullOrEmpty(dir)) found.Add(Path.Combine(dir, "PDFXEdit.exe"));
                            }
                            else if (Directory.Exists(cleaned))
                            {
                                found.Add(Path.Combine(cleaned, "PDFXEdit.exe"));
                                found.Add(Path.Combine(cleaned, "bin", "PDFXEdit.exe"));
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }
        return found;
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

    public static ProcessStartInfo BuildStartInfo(string editorPath, string pdfPath, string printerName, int pageCount,
        IReadOnlyList<PageRange> ranges, int copies = 1)
    {
        return BuildStartInfo(editorPath, BuildArguments(printerName, pdfPath, pageCount, ranges, copies));
    }

    public static ProcessStartInfo BuildStartInfo(string editorPath, string arguments)
    {
        var psi = new ProcessStartInfo(editorPath)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = Path.GetDirectoryName(editorPath) ?? string.Empty,
            Arguments = arguments,
        };
        return psi;
    }

    /// <summary>
    /// PDF-XChange Editor 的自定义命令行解析不认 .NET ArgumentList 转义的 \"：实测必须直接给出带引号的原始参数串。
    /// 参数值里的空格/中文用双引号包住（文件路径同样包住），否则带空格的打印机名会被静默忽略。
    /// 已实测：pages 支持逗号多段（1,3）；同一文件路径重复 N 次可一次调用输出 N 份，所以 interval=0 时每份不需要各起一个进程。
    /// </summary>
    public static string BuildArguments(string printerName, string pdfPath, int pageCount,
        IReadOnlyList<PageRange> ranges, int copies = 1)
    {
        var prefix = BuildArgumentPrefix(printerName, pageCount, ranges);
        return AppendPdfCopies(prefix, pdfPath, Math.Max(1, copies));
    }

    /// <summary>
    /// 计算无间隔 PDF 打印的安全分批：每批一次调用，重复文件路径 Copies 次。
    /// 每批完整参数串均不超过 MaxArgumentsLength；单份本身超长等错误返回 false 和明确原因，不产生超长批次。
    /// </summary>
    public static bool TryBuildArgumentBatches(string printerName, string pdfPath, int pageCount,
        IReadOnlyList<PageRange> ranges, int copies,
        out IReadOnlyList<PdfArgumentBatch> batches, out string? error)
    {
        batches = Array.Empty<PdfArgumentBatch>();
        error = null;
        if (copies < 1)
        {
            error = "份数必须大于 0。";
            return false;
        }

        var prefix = BuildArgumentPrefix(printerName, pageCount, ranges);
        var perCopyLength = pdfPath.Length + 3; // 一个前导空格 + 一对引号 + 路径
        var firstCopyLength = prefix.Length + perCopyLength;
        if (firstCopyLength > MaxArgumentsLength)
        {
            error = $"PDF 打印命令过长：单份参数约 {firstCopyLength} 字符，超过安全上限 {MaxArgumentsLength} 字符。请缩短 PDF 文件路径或打印机名称，或减少页范围后重试。";
            return false;
        }

        var maxCopiesPerBatch = (MaxArgumentsLength - prefix.Length) / perCopyLength;
        var result = new List<PdfArgumentBatch>();
        var remaining = copies;
        while (remaining > 0)
        {
            var take = Math.Min(remaining, maxCopiesPerBatch);
            var arguments = AppendPdfCopies(prefix, pdfPath, take);
            if (arguments.Length > MaxArgumentsLength)
            {
                error = $"PDF 打印命令过长：单批参数 {arguments.Length} 字符，超过安全上限 {MaxArgumentsLength} 字符。";
                return false;
            }
            result.Add(new PdfArgumentBatch(take, arguments));
            remaining -= take;
        }

        batches = result;
        return true;
    }

    private static string BuildArgumentPrefix(string printerName, int pageCount, IReadOnlyList<PageRange> ranges)
    {
        var safePrinter = printerName.Replace("\"", string.Empty);
        return $"/print:default=no;showui=no;printer=\"{safePrinter}\";pages={BuildPagesSpec(ranges, pageCount)}";
    }

    private static string AppendPdfCopies(string prefix, string pdfPath, int copies)
    {
        var text = new StringBuilder(prefix);
        for (var i = 0; i < copies; i++)
        {
            text.Append(' ');
            text.Append('"').Append(pdfPath).Append('"');
        }
        return text.ToString();
    }

    public static string BuildPagesSpec(IReadOnlyList<PageRange> ranges, int pageCount)
    {
        var parts = new List<string>();
        foreach (var pages in ranges)
        {
            if (pages.Kind == PageRangeKind.All)
                parts.Add(pageCount <= 1 ? "1" : $"1-{pageCount}");
            else
                parts.Add(pages.From == pages.To ? pages.From.ToString() : $"{pages.From}-{pages.To}");
        }
        return parts.Count == 0 ? (pageCount <= 1 ? "1" : $"1-{pageCount}") : string.Join(",", parts);
    }
}
