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

/// <summary>
/// 使用系统默认 PDF 工具（PDF-XChange Editor）的命令行静默打印。
/// 实测（Editor 10.7）：必须带 default=no;showui=no 才按 printer/pages 参数工作；它没有 copies 参数，所以每份单独调用一次。
/// </summary>
public static class PdfXChangeCli
{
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

        // 优先用户当前的 .pdf 默认程序（UserChoice 指向 Applications\PDFXEdit.exe）
        try
        {
            using var choice = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.pdf\UserChoice");
            var progId = choice?.GetValue("ProgId") as string;
            if (!string.IsNullOrWhiteSpace(progId))
            {
                using var cmdKey = Registry.ClassesRoot.OpenSubKey(progId + @"\shell\open\command");
                var exe = ExtractExecutable(cmdKey?.GetValue("") as string);
                if (exe is not null && File.Exists(exe) && Path.GetFileName(exe).Equals("PDFXEdit.exe", StringComparison.OrdinalIgnoreCase))
                    return exe;
            }
        }
        catch { /* 读注册表失败则尝试常见安装位置 */ }

        foreach (var root in new[] { Registry.LocalMachine, Registry.CurrentUser })
        {
            try
            {
                using var key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\PDFXEdit.exe");
                var exe = ExtractExecutable(key?.GetValue("") as string);
                if (exe is not null && File.Exists(exe)) return exe;
            }
            catch { }
        }

        foreach (var folder in new[]
                 {
                     @"D:\Program Files\PDFEditor", @"C:\Program Files\PDFEditor",
                     @"C:\Program Files\Tracker Software\PDF Editor", @"C:\Program Files (x86)\Tracker Software\PDF Editor",
                 })
        {
            var exe = Path.Combine(folder, "PDFXEdit.exe");
            if (File.Exists(exe)) return exe;
        }
        return null;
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
        var psi = new ProcessStartInfo(editorPath)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            WorkingDirectory = Path.GetDirectoryName(editorPath) ?? string.Empty,
            Arguments = BuildArguments(printerName, pdfPath, pageCount, ranges, copies),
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
        var safePrinter = printerName.Replace("\"", string.Empty);
        var files = string.Join(" ", Enumerable.Repeat($"\"{pdfPath}\"", Math.Max(1, copies)));
        return $"/print:default=no;showui=no;printer=\"{safePrinter}\";pages={BuildPagesSpec(ranges, pageCount)} {files}";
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
