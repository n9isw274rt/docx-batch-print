using System.Text.Json;

namespace DocxPrint;

/// <summary>一个可选的打印方案：规则类型 + 该规则的参数；内置方案固定 Id，用户另存为的方案 BuiltIn=false。</summary>
public sealed class PrintSchemeSettings
{
    public string Id { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string RuleId { get; set; } = PrintRuleCatalog.DailyId;
    public Dictionary<string, int> Values { get; set; } = new();
    public bool BuiltIn { get; set; }

    public override string ToString() => Name;
}

public sealed class AppSettings
{
    public string Printer { get; set; } = string.Empty;

    /// <summary>所有打印方案（内置三条 + 用户另存为的）；旧配置首次加载时由 PrintMode 和旧参数迁移。</summary>
    public List<PrintSchemeSettings> Schemes { get; set; } = new();

    /// <summary>上次选中的方案 Id（模式记忆的通用形式）。</summary>
    public string SelectedSchemeId { get; set; } = string.Empty;

    /// <summary>上次选择的打印模式：0 日常 / 1 封面内容分打 / 2 封皮按页分打；启动时恢复。</summary>
    public int PrintMode { get; set; }

    /// <summary>日常整份打印的份数（顶部「份数」）。</summary>
    public int Copies { get; set; } = 1;

    /// <summary>旧「封面/内容分打」模式：封皮份数（默认 4；第 1 页封皮，皮内穿插）。</summary>
    public int CoverCopies { get; set; } = 4;

    /// <summary>旧「封面/内容分打」模式：内容份数（默认 3）。</summary>
    public int ContentCopies { get; set; } = 3;

    /// <summary>新「封皮按页分打」模式：前几页为封皮（默认 3）。</summary>
    public int PageCoverPages { get; set; } = 3;

    /// <summary>新「封皮按页分打」模式：封皮每页份数（默认 4）。</summary>
    public int PageCoverCopies { get; set; } = 4;

    /// <summary>新「封皮按页分打」模式：内容份数（默认 1）。</summary>
    public int PageContentCopies { get; set; } = 1;

    public int TimeoutSec { get; set; } = 180;

    /// <summary>单份多久没进展就认为 WPS 卡死（秒）。看门狗会重启 WPS 并重试这一份。</summary>
    public int HangSeconds { get; set; } = 120;

    /// <summary>日志保留天数，0 表示不清理。</summary>
    public int LogRetentionDays { get; set; } = 30;

    /// <summary>启动后是否检查更新。</summary>
    public bool AutoCheckUpdate { get; set; } = true;

    /// <summary>发现新版本后是否自动下载（下载完再提示用户点一下安装）。</summary>
    public bool AutoInstallUpdate { get; set; } = true;

    public int Width { get; set; } = 1000;
    public int Height { get; set; } = 700;
    public int X { get; set; } = int.MinValue;
    public int Y { get; set; } = int.MinValue;
    public bool Maximized { get; set; }
    public int LogHeight { get; set; } = 150;

    /// <summary>用户点了"跳过此版本"；只抑制自动提醒，手动检查仍可看到。</summary>
    public string SkippedVersion { get; set; } = string.Empty;

    public static string DataDir => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocxPrint");

    public static string FilePath => Path.Combine(DataDir, "settings.json");

    public static AppSettings Load()
    {
        try
        {
            if (File.Exists(FilePath))
            {
                var s = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath));
                if (s is not null)
                {
                    s.EnsureSchemes();
                    return s;
                }
            }
        }
        catch { /* 配置坏了就用默认值，别让程序起不来 */ }
        var fresh = new AppSettings();
        fresh.EnsureSchemes();
        return fresh;
    }

    /// <summary>
    /// 保证方案列表存在且合法：首次加载/旧配置由 PrintMode + 旧参数迁移出三个内置方案；
    /// 自定义方案保留；参数按规则定义 clamp；最后校正 SelectedSchemeId。
    /// </summary>
    public void EnsureSchemes()
    {
        Schemes ??= new List<PrintSchemeSettings>();

        var clean = new List<PrintSchemeSettings>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var s in Schemes)
        {
            if (s is null || string.IsNullOrWhiteSpace(s.Id) || string.IsNullOrWhiteSpace(s.Name)) continue;
            var def = PrintRuleCatalog.Find(s.RuleId);
            if (def is null) continue;
            if (!seen.Add(s.Id)) continue;
            s.RuleId = def.Id;
            s.Values = def.Normalize(s.Values);
            s.BuiltIn = IsBuiltInId(s.Id);
            clean.Add(s);
        }
        Schemes = clean;

        void EnsureBuiltIn(string id, string name, Dictionary<string, int> legacy)
        {
            var existing = Schemes.FirstOrDefault(s => s.Id.Equals(id, StringComparison.OrdinalIgnoreCase));
            if (existing is not null)
            {
                existing.RuleId = id;
                existing.BuiltIn = true;
                existing.Values = PrintRuleCatalog.Find(id)!.Normalize(existing.Values);
                if (string.IsNullOrWhiteSpace(existing.Name)) existing.Name = name;
                return;
            }
            var def = PrintRuleCatalog.Find(id)!;
            Schemes.Add(new PrintSchemeSettings
            {
                Id = id,
                Name = name,
                RuleId = id,
                BuiltIn = true,
                Values = def.Normalize(legacy),
            });
        }

        // 旧配置字段 → 内置方案参数（仅缺方案时作为初值；已有内置方案不会被覆盖）
        EnsureBuiltIn(PrintRuleCatalog.DailyId, "日常打印", new Dictionary<string, int> { ["copies"] = Copies });
        EnsureBuiltIn(PrintRuleCatalog.CoverId, "封面/内容分打", new Dictionary<string, int>
        {
            ["coverCopies"] = CoverCopies, ["contentCopies"] = ContentCopies,
        });
        EnsureBuiltIn(PrintRuleCatalog.PageGroupedId, "封皮按页分打", new Dictionary<string, int>
        {
            ["coverPages"] = PageCoverPages, ["coverCopies"] = PageCoverCopies, ["contentCopies"] = PageContentCopies,
        });

        // 内置方案排前面，自定义方案保持原有顺序
        Schemes = Schemes
            .OrderBy(s => s.BuiltIn ? BuiltInOrder(s.Id) : 99)
            .ToList();

        if (string.IsNullOrWhiteSpace(SelectedSchemeId) || !Schemes.Any(s => s.Id == SelectedSchemeId))
        {
            var legacyId = PrintRuleCatalog.RuleIdForLegacyMode(PrintMode);
            SelectedSchemeId = Schemes.FirstOrDefault(s => s.Id == legacyId)?.Id ?? Schemes[0].Id;
        }
    }

    /// <summary>把选中方案同步回旧字段（PrintMode/Copies/各模式参数），便于旧版本/诊断读取。</summary>
    public void SyncLegacy(PrintSchemeSettings scheme)
    {
        SelectedSchemeId = scheme.Id;
        PrintMode = PrintRuleCatalog.LegacyModeForRule(scheme.RuleId);
        var def = PrintRuleCatalog.Find(scheme.RuleId);
        var v = def?.Normalize(scheme.Values);
        if (v is null) return;
        switch (scheme.RuleId)
        {
            case PrintRuleCatalog.DailyId:
                Copies = v["copies"];
                break;
            case PrintRuleCatalog.CoverId:
                CoverCopies = v["coverCopies"];
                ContentCopies = v["contentCopies"];
                break;
            case PrintRuleCatalog.PageGroupedId:
                PageCoverPages = v["coverPages"];
                PageCoverCopies = v["coverCopies"];
                PageContentCopies = v["contentCopies"];
                break;
        }
    }

    private static bool IsBuiltInId(string id) =>
        id.Equals(PrintRuleCatalog.DailyId, StringComparison.OrdinalIgnoreCase) ||
        id.Equals(PrintRuleCatalog.CoverId, StringComparison.OrdinalIgnoreCase) ||
        id.Equals(PrintRuleCatalog.PageGroupedId, StringComparison.OrdinalIgnoreCase);

    private static int BuiltInOrder(string id) => id switch
    {
        PrintRuleCatalog.DailyId => 0,
        PrintRuleCatalog.CoverId => 1,
        PrintRuleCatalog.PageGroupedId => 2,
        _ => 9,
    };

    public void Save()
    {
        // 先写临时文件再替换，避免写一半崩溃留下损坏的配置
        try
        {
            Directory.CreateDirectory(DataDir);
            var tmp = FilePath + ".tmp";
            File.WriteAllText(tmp, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));

            if (File.Exists(FilePath)) File.Replace(tmp, FilePath, null);
            else File.Move(tmp, FilePath);
        }
        catch { }
    }
}




