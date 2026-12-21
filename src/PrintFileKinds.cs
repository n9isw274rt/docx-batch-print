namespace DocxPrint;

/// <summary>当前支持打印的文件类型。</summary>
public enum PrintFileKind
{
    Word,
    Spreadsheet,
    Pdf,
}

/// <summary>按扩展名识别文件类型。表格只支持 xlsx/xls；PDF 使用系统默认的 PDF-XChange Editor 打印。</summary>
public static class PrintFileKinds
{
    public static readonly string[] Extensions = { ".docx", ".doc", ".xlsx", ".xls", ".pdf" };

    public static bool TryGetKind(string? path, out PrintFileKind kind)
    {
        kind = default;
        if (string.IsNullOrWhiteSpace(path)) return false;
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx":
            case ".doc":
                kind = PrintFileKind.Word;
                return true;
            case ".xlsx":
            case ".xls":
                kind = PrintFileKind.Spreadsheet;
                return true;
            case ".pdf":
                kind = PrintFileKind.Pdf;
                return true;
            default:
                return false;
        }
    }

    public static bool IsSupported(string? path) => TryGetKind(path, out _);
    public static bool IsWord(string? path) => TryGetKind(path, out var k) && k == PrintFileKind.Word;
}
