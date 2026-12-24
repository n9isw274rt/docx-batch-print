using System.Text.Json;

namespace DocxPrint;

/// <summary>设置文件的导出、导入校验与原子安装（保留导入前备份）；不启动任何外部程序。</summary>
public static class SettingsTransfer
{
    private static readonly JsonSerializerOptions Pretty = new() { WriteIndented = true };
    private static readonly JsonSerializerOptions ImportJson = new() { PropertyNameCaseInsensitive = true };
    private static readonly HashSet<string> KnownSettingNames = new(
        typeof(AppSettings).GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance)
            .Select(p => p.Name), StringComparer.OrdinalIgnoreCase);

    public static AppSettings Clone(AppSettings source)
    {
        var clone = JsonSerializer.Deserialize<AppSettings>(JsonSerializer.Serialize(source))!;
        clone.NormalizeForUse();
        return clone;
    }

    public static string Serialize(AppSettings settings)
    {
        var clone = Clone(settings);
        clone.SchemaVersion = AppSettings.CurrentSchemaVersion;
        return JsonSerializer.Serialize(clone, Pretty);
    }

    /// <summary>解析并校验导入文本；不接受更新版本的设置文件，也不接受非对象/空对象。</summary>
    public static AppSettings? Parse(string json, out string? error)
    {
        error = null;
        try
        {
            using (var doc = JsonDocument.Parse(json))
            {
                if (doc.RootElement.ValueKind != JsonValueKind.Object)
                {
                    error = "不是 DocxPrint 设置文件：JSON 顶层必须是对象。";
                    return null;
                }
                if (!doc.RootElement.EnumerateObject().Any())
                {
                    error = "不是有效的 DocxPrint 设置文件：文件为空对象。";
                    return null;
                }
                if (!doc.RootElement.EnumerateObject().Any(p => KnownSettingNames.Contains(p.Name)))
                {
                    error = "不是 DocxPrint 设置文件：没有识别到任何已知设置字段（例如 Printer、SchemaVersion）。";
                    return null;
                }
            }
            var settings = JsonSerializer.Deserialize<AppSettings>(json, ImportJson);
            if (settings is null)
            {
                error = "设置文件为空。";
                return null;
            }
            settings.NormalizeForUse();
            if (settings.SchemaVersion > AppSettings.CurrentSchemaVersion)
            {
                error = $"这个设置文件由更新的程序版本生成（v{settings.SchemaVersion}）；当前只支持到 v{AppSettings.CurrentSchemaVersion}，为免未知字段丢失已拒绝导入。";
                return null;
            }
            if (settings.SchemaVersion <= 0)
                settings.SchemaVersion = AppSettings.CurrentSchemaVersion;
            return settings;
        }
        catch (Exception ex)
        {
            error = "读取设置文件失败：" + ex.Message;
            return null;
        }
    }

    public static bool Export(AppSettings settings, string path, out string? error)
    {
        error = null;
        try
        {
            var full = Path.GetFullPath(path);
            var directory = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
            File.WriteAllText(full, Serialize(settings));
            return true;
        }
        catch (Exception ex)
        {
            error = "导出设置失败：" + ex.Message;
            return false;
        }
    }

    public static AppSettings? ImportFile(string path, out string? error)
    {
        error = null;
        try
        {
            return Parse(File.ReadAllText(path), out error);
        }
        catch (Exception ex)
        {
            error = "无法读取设置文件：" + ex.Message;
            return null;
        }
    }

    /// <summary>把导入的设置写入目标 settings.json，覆盖前复制 .before-import-时间.bak；返回备份路径。</summary>
    public static string? InstallToFile(AppSettings imported, string targetPath, out string? error)
    {
        error = null;
        try
        {
            var full = Path.GetFullPath(targetPath);
            var directory = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
            string? backup = null;
            if (File.Exists(full))
            {
                backup = full + $".before-import-{DateTime.Now:yyyyMMdd-HHmmss}.bak";
                File.Copy(full, backup, overwrite: false);
            }
            var clone = Clone(imported);
            clone.SchemaVersion = AppSettings.CurrentSchemaVersion;
            var tmp = full + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(clone, Pretty));
            if (File.Exists(full)) File.Replace(tmp, full, null);
            else File.Move(tmp, full);
            return backup;
        }
        catch (Exception ex)
        {
            error = "安装导入设置失败：" + ex.Message;
            return null;
        }
    }
}
