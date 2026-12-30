using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace DocxPrint;

public sealed class SetSchemeStoreException : Exception
{
    public SetSchemeStoreException(string message) : base(message) { }
    public SetSchemeStoreException(string message, Exception inner) : base(message, inner) { }
}

public sealed record SchemeLibraryLoadResult(IReadOnlyList<SetScheme> Schemes, string? Warning);

/// <summary>
/// 方案持久化：本机方案库（%LOCALAPPDATA%\DocxPrint\set-schemes.json）与单方案导出/导入
/// （.set-scheme.json）。只存规则，不含源路径/文件清单；写文件走同目录临时文件再替换。
/// </summary>
public sealed class SetSchemeStore
{
    public const string SchemeKind = "docxprint.set-scheme";
    public const string LibraryKind = "docxprint.set-schemes";
    public const int SchemaVersion = 1;
    public const long MaxImportBytes = 1024 * 1024;
    public const string ExportExtension = ".set-scheme.json";

    public string LibraryPath { get; }

    private static readonly JsonSerializerOptions JsonOptions = CreateOptions();

    public SetSchemeStore(string? libraryPath = null)
    {
        LibraryPath = libraryPath ?? Path.Combine(AppSettings.DataDir, "set-schemes.json");
    }

    private static JsonSerializerOptions CreateOptions() => new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        WriteIndented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
        Converters = { new JsonStringEnumConverter(JsonNamingPolicy.CamelCase, allowIntegerValues: false) },
    };

    private sealed class LibraryFileDto
    {
        public string? Kind { get; set; }
        public int SchemaVersion { get; set; }
        public List<SetScheme>? Schemes { get; set; }
    }

    private sealed class SchemeFileDto
    {
        public string? Kind { get; set; }
        public int SchemaVersion { get; set; }
        public SetScheme? Scheme { get; set; }
    }

    /// <summary>读取本机方案库；文件不存在返回空库。损坏/版本过高/条目不合法时保留原文件并给出提示。</summary>
    public SchemeLibraryLoadResult LoadLibrary()
    {
        if (!File.Exists(LibraryPath)) return new SchemeLibraryLoadResult(Array.Empty<SetScheme>(), null);
        string text;
        try { text = File.ReadAllText(LibraryPath, Encoding.UTF8); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return new SchemeLibraryLoadResult(Array.Empty<SetScheme>(),
                $"读取方案库失败：{ex.Message}（原文件未改动）。");
        }

        LibraryFileDto? dto;
        try { dto = JsonSerializer.Deserialize<LibraryFileDto>(text, JsonOptions); }
        catch (Exception ex) when (ex is JsonException or NotSupportedException)
        {
            return new SchemeLibraryLoadResult(Array.Empty<SetScheme>(),
                $"方案库文件损坏或不是有效 JSON：{ex.Message}\r\n原文件未改动；下次保存前会先备份为 .corrupt-时间.bak。");
        }
        if (dto is null || !string.Equals(dto.Kind, LibraryKind, StringComparison.Ordinal))
            return new SchemeLibraryLoadResult(Array.Empty<SetScheme>(),
                "方案库文件格式不匹配（不是文印助手的方案库）；原文件未改动。");
        if (dto.SchemaVersion > SchemaVersion)
            return new SchemeLibraryLoadResult(Array.Empty<SetScheme>(),
                $"方案库由更新版本的程序创建（schemaVersion={dto.SchemaVersion}），当前仅支持 {SchemaVersion}；原文件未改动。");
        if (dto.SchemaVersion != SchemaVersion)
            return new SchemeLibraryLoadResult(Array.Empty<SetScheme>(),
                $"方案库版本不支持（schemaVersion={dto.SchemaVersion}）；原文件未改动。");

        var list = new List<SetScheme>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var skipped = new List<string>();
        var entries = dto.Schemes ?? new List<SetScheme>();
        for (var i = 0; i < entries.Count; i++)
        {
            var scheme = entries[i];
            if (!SetBatchPlanner.ValidateScheme(scheme, out var error))
            {
                skipped.Add($"第 {i + 1} 条：{error}");
                continue;
            }
            var normalized = SetBatchPlanner.NormalizeScheme(scheme);
            if (!names.Add(normalized.Name))
            {
                skipped.Add($"第 {i + 1} 条：方案名「{normalized.Name}」重复");
                continue;
            }
            list.Add(normalized);
        }
        return new SchemeLibraryLoadResult(list, skipped.Count > 0
            ? "方案库中有条目未载入（原文件未改动）：" + string.Join("；", skipped.Take(4)) +
              (skipped.Count > 4 ? $"；另有 {skipped.Count - 4} 条" : string.Empty)
            : null);
    }

    /// <summary>原子写回本机方案库；若现有文件已损坏/格式不符，先备份为 .corrupt-时间.bak 再写。</summary>
    public void SaveLibrary(IReadOnlyList<SetScheme> schemes)
    {
        if (schemes is null) throw new SetSchemeStoreException("方案列表为空。");
        var normalized = new List<SetScheme>(schemes.Count);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var scheme in schemes)
        {
            if (!SetBatchPlanner.ValidateScheme(scheme, out var error))
                throw new SetSchemeStoreException("方案无效：" + error);
            var item = SetBatchPlanner.NormalizeScheme(scheme);
            if (!names.Add(item.Name))
                throw new SetSchemeStoreException($"方案名重复：「{item.Name}」");
            normalized.Add(item);
        }
        try
        {
            if (File.Exists(LibraryPath)) BackupInvalidLibrary();
            var dir = Path.GetDirectoryName(LibraryPath);
            if (!string.IsNullOrEmpty(dir)) System.IO.Directory.CreateDirectory(dir);
            var json = JsonSerializer.Serialize(new LibraryFileDto
            {
                Kind = LibraryKind,
                SchemaVersion = SchemaVersion,
                Schemes = normalized,
            }, JsonOptions);
            WriteAtomic(LibraryPath, json);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new SetSchemeStoreException($"保存方案库失败：{ex.Message}", ex);
        }
    }

    private void BackupInvalidLibrary()
    {
        try
        {
            var text = File.ReadAllText(LibraryPath, Encoding.UTF8);
            var dto = JsonSerializer.Deserialize<LibraryFileDto>(text, JsonOptions);
            if (dto is not null && string.Equals(dto.Kind, LibraryKind, StringComparison.Ordinal) &&
                dto.SchemaVersion == SchemaVersion)
                return;
        }
        catch (Exception ex) when (ex is JsonException or NotSupportedException or IOException or UnauthorizedAccessException)
        {
            // 无法解析 → 下面备份
        }
        var stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss");
        var backup = $"{LibraryPath}.corrupt-{stamp}.bak";
        var n = 2;
        while (File.Exists(backup)) backup = $"{LibraryPath}.corrupt-{stamp}-{n++}.bak";
        try { File.Copy(LibraryPath, backup); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw new SetSchemeStoreException($"原方案库损坏且无法备份：{ex.Message}", ex);
        }
    }

    /// <summary>导出单个方案为 .set-scheme.json；失败抛 SetSchemeStoreException。</summary>
    public void Export(SetScheme scheme, string path)
    {
        if (!SetBatchPlanner.ValidateScheme(scheme, out var error))
            throw new SetSchemeStoreException("方案无效，不能导出：" + error);
        if (string.IsNullOrWhiteSpace(path)) throw new SetSchemeStoreException("导出路径为空。");
        try
        {
            var json = JsonSerializer.Serialize(new SchemeFileDto
            {
                Kind = SchemeKind,
                SchemaVersion = SchemaVersion,
                Scheme = SetBatchPlanner.NormalizeScheme(scheme),
            }, JsonOptions);
            WriteAtomic(path, json);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            throw new SetSchemeStoreException($"导出方案失败：{ex.Message}", ex);
        }
    }

    /// <summary>读取并校验单个方案文件；不修改本机方案库，冲突由调用方处理。</summary>
    public SetScheme Import(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) throw new SetSchemeStoreException("导入路径为空。");
        try
        {
            var info = new FileInfo(path);
            if (!info.Exists) throw new SetSchemeStoreException("方案文件不存在。");
            if (info.Length > MaxImportBytes)
                throw new SetSchemeStoreException($"方案文件过大（{info.Length} 字节，上限 {MaxImportBytes} 字节）。");
            var text = File.ReadAllText(path, Encoding.UTF8);
            SchemeFileDto? dto;
            try { dto = JsonSerializer.Deserialize<SchemeFileDto>(text, JsonOptions); }
            catch (Exception ex) when (ex is JsonException or NotSupportedException)
            {
                throw new SetSchemeStoreException("不是有效的 JSON 方案文件：" + ex.Message, ex);
            }
            if (dto is null || !string.Equals(dto.Kind, SchemeKind, StringComparison.Ordinal))
                throw new SetSchemeStoreException("不是文印助手导出的方案文件（文件类型标识不匹配）。");
            if (dto.SchemaVersion > SchemaVersion)
                throw new SetSchemeStoreException(
                    $"方案文件由更新版本创建（schemaVersion={dto.SchemaVersion}），请升级文印助手后再导入。");
            if (dto.SchemaVersion != SchemaVersion)
                throw new SetSchemeStoreException($"不支持的方案文件版本（schemaVersion={dto.SchemaVersion}）。");
            if (dto.Scheme is null) throw new SetSchemeStoreException("方案文件里没有方案内容。");
            if (!SetBatchPlanner.ValidateScheme(dto.Scheme, out var error))
                throw new SetSchemeStoreException("方案内容无效：" + error);
            return SetBatchPlanner.NormalizeScheme(dto.Scheme);
        }
        catch (SetSchemeStoreException)
        {
            throw;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            throw new SetSchemeStoreException($"读取方案文件失败：{ex.Message}", ex);
        }
    }

    /// <summary>导出默认文件名：方案名里的非法文件名字符替换为下划线，再加扩展名。</summary>
    public static string SuggestExportFileName(string? schemeName)
    {
        var name = (schemeName ?? string.Empty).Trim();
        var invalid = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(name.Length);
        foreach (var ch in name) sb.Append(invalid.Contains(ch) ? '_' : ch);
        name = sb.ToString().Trim().TrimEnd('.');
        if (name.Length == 0) name = "方案";
        if (name.Length > 80) name = name[..80];
        return name + ExportExtension;
    }

    /// <summary>重名时生成 “名字 (2)” 这样的唯一副本名（忽略大小写）。</summary>
    public static string MakeUniqueName(string? desired, IEnumerable<string> existingNames)
    {
        var existing = new HashSet<string>(existingNames ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
        var name = (desired ?? string.Empty).Trim();
        if (name.Length == 0) name = "方案";
        if (!existing.Contains(name)) return name;
        for (var n = 2; n < 10000; n++)
        {
            var suffix = $" ({n})";
            var maxBase = Math.Max(1, SetBatchPlanner.MaxNameLength - suffix.Length);
            var baseName = name.Length > maxBase ? name[..maxBase] : name;
            var candidate = baseName + suffix;
            if (!existing.Contains(candidate)) return candidate;
        }
        return name;
    }

    private static void WriteAtomic(string path, string content)
    {
        var full = Path.GetFullPath(path);
        var dir = Path.GetDirectoryName(full);
        if (!string.IsNullOrEmpty(dir)) System.IO.Directory.CreateDirectory(dir);
        var temp = full + ".tmp-" + Guid.NewGuid().ToString("N");
        try
        {
            File.WriteAllText(temp, content, new UTF8Encoding(false));
            File.Move(temp, full, overwrite: true);
        }
        finally
        {
            try { if (File.Exists(temp)) File.Delete(temp); } catch { }
        }
    }
}
