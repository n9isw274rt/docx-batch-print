using System.Text.Json;

namespace DocxPrint;

/// <summary>某台打印机的专属调度配置；存在时覆盖对应位置的全局参数（其余设置仍用全局值）。</summary>
public sealed class PrinterProfile
{
    public int TimeoutSec { get; set; } = 180;
    public int HangSeconds { get; set; } = 120;
    public int CoverPairStepIntervalMs { get; set; } = 1000;
    public bool CoverPairWaitDrainEachStep { get; set; } = true;
    public int QueueGraceMs { get; set; } = 2500;
    public int QueuePollMs { get; set; } = 250;
}

public sealed class AppSettings
{
    public const int CurrentSchemaVersion = 2;

    /// <summary>配置格式版本。旧文件没有该字段时为 0，Load 会备份并迁移到当前版本。</summary>
    public int SchemaVersion { get; set; }

    /// <summary>最近一次 Load 的迁移/损坏恢复/版本兼容提示（仅内存，不保存）；正常加载为 null。</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public static string? LastLoadNotice { get; private set; }

    /// <summary>最近一次 Save 的失败原因（仅内存，不保存）；成功时为 null。</summary>
    [System.Text.Json.Serialization.JsonIgnore]
    public static string? LastSaveError { get; private set; }

    public string Printer { get; set; } = string.Empty;

    /// <summary>上次选择的打印模式：0 日常 / 1 封面内容分打 / 2 封皮按页分打 / 3 成套打印；启动时恢复。</summary>
    public int PrintMode { get; set; }

    /// <summary>日常整份打印的份数（顶部「份数」）。</summary>
    public int Copies { get; set; } = 1;

    /// <summary>日常模式：每份/每个作业之间的等待秒数（0=不等待）。仅日常打印生效。</summary>
    public int DailyIntervalSec { get; set; }

    /// <summary>日常模式只打印指定页：如 "3"、"2-5"、"1,3,5-7"；空=整份。仅日常打印生效。</summary>
    public string DailyPages { get; set; } = string.Empty;

    /// <summary>旧「封面/内容分打」模式：封皮份数（默认 4；第 1 页封皮，皮内穿插）。</summary>
    public int CoverCopies { get; set; } = 4;

    /// <summary>旧「封面/内容分打」模式：内容份数（默认 3）。</summary>
    public int ContentCopies { get; set; } = 3;

    /// <summary>
    /// 「封面/内容分打」的封皮来源：0=同一文档第 1 页（默认），1=两个独立文件（封皮 + 内容）。
    /// 仅该模式生效；旧配置缺省为 0。
    /// </summary>
    public int CoverSource { get; set; }

    /// <summary>
    /// 封面/内容顺序模板（同一文档与两个文件通用）：每一步送印并（默认）等队列清空后，再等待多久才送下一步（毫秒）。
    /// 默认 1000；0=不额外等待。范围 0–60000，设置页可调。
    /// </summary>
    public int CoverPairStepIntervalMs { get; set; } = 1000;

    /// <summary>
    /// 顺序模板每一步送印后是否先等本机队列清空，再等待 <see cref="CoverPairStepIntervalMs"/>。
    /// 默认 true；关闭仅供调试，可能再次快速堆积作业。
    /// </summary>
    public bool CoverPairWaitDrainEachStep { get; set; } = true;

    /// <summary>
    /// 「封面/内容分打」的自定义输出顺序模板（保存在设置里，新增规则不需要改代码）。
    /// 一个「皮」= 1 份封皮（同一文档第 1 页 / 两个文件为封皮文件），「内」= 1 份内容（其余页 / 内容文件）；
    /// 支持 皮3 / 皮×3 / (皮皮内皮)×3。
    /// </summary>
    public List<CoverSequenceTemplate> CoverSequenceTemplates { get; set; } = new()
    {
        new CoverSequenceTemplate
        {
            Id = "builtin-6c3n-321",
            Name = "6皮3内（3-2-1）",
            Pattern = "皮皮皮内皮皮内皮内",
        },
    };

    /// <summary>当前选中的自定义顺序模板 Id；空字符串 = 内置默认规则（先补 P−N 份封皮，再循环 N 次 封皮→内容）。</summary>
    public string CoverSequenceTemplateId { get; set; } = string.Empty;

    /// <summary>外部 Word COM 后端 ProgID 覆盖；空=自动（按 .docx Windows 默认打开程序映射，判断不出才 WPS→Word）。</summary>
    public string ExternalWordProgId { get; set; } = string.Empty;

    /// <summary>Word 后端进程名（WPS=wps，Word=WINWORD）；空=按 ProgID 自动推导。</summary>
    public string ExternalWordProcessName { get; set; } = string.Empty;

    /// <summary>外部表格 COM 后端 ProgID 覆盖；空=自动（优先已验证的 KET.Application，未注册才按 .xlsx 默认关联回退 Excel）。</summary>
    public string ExternalSpreadsheetProgId { get; set; } = string.Empty;

    /// <summary>表格后端进程名（WPS=et，Excel=EXCEL）；空=按 ProgID 自动推导。</summary>
    public string ExternalSpreadsheetProcessName { get; set; } = string.Empty;

    /// <summary>PDF-XChange Editor 可执行文件路径覆盖；空=自动检测。</summary>
    public string ExternalPdfEditorPath { get; set; } = string.Empty;

    /// <summary>新「封皮按页分打」模式：前几页为封皮（默认 3）。</summary>
    public int PageCoverPages { get; set; } = 3;

    /// <summary>新「封皮按页分打」模式：封皮每页份数（默认 4）。</summary>
    public int PageCoverCopies { get; set; } = 4;

    /// <summary>新「封皮按页分打」模式：内容份数（默认 1）。</summary>
    public int PageContentCopies { get; set; } = 1;

    public int TimeoutSec { get; set; } = 180;

    /// <summary>单份多久没进展就认为 WPS 卡死（秒）。看门狗会重启 WPS 并重试这一份。</summary>
    public int HangSeconds { get; set; } = 120;

    /// <summary>刚送印时打印队列可能尚未出现作业的宽限（毫秒）；WaitDrain 用。默认 2500。</summary>
    public int QueueGraceMs { get; set; } = 2500;

    /// <summary>等待队列清空时的轮询间隔（毫秒）。默认 250。</summary>
    public int QueuePollMs { get; set; } = 250;

    /// <summary>前台空闲时自动刷新打印机状态的间隔（秒）。默认 10。</summary>
    public int StatusRefreshSec { get; set; } = 10;

    /// <summary>运行期间自动检查更新的间隔（分钟）。默认 30。</summary>
    public int UpdateCheckIntervalMin { get; set; } = 30;

    /// <summary>按打印机名称保存的专属配置档（键忽略大小写；开始打印时优先覆盖全局调度参数）。</summary>
    public Dictionary<string, PrinterProfile> PrinterProfiles { get; set; } = new(StringComparer.OrdinalIgnoreCase);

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

    /// <summary>只读快照：不迁移、不备份、不写盘；文件缺失/损坏/无法读取时返回默认值。供诊断/关于页使用。</summary>
    public static AppSettings ReadSnapshot()
    {
        try
        {
            if (!File.Exists(FilePath)) return new AppSettings();
            var settings = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath));
            if (settings is null) return new AppSettings();
            settings.NormalizeForUse();
            return settings;
        }
        catch { return new AppSettings(); }
    }

    public static AppSettings Load()
    {
        LastLoadNotice = null;
        try
        {
            if (!File.Exists(FilePath)) return new AppSettings { SchemaVersion = CurrentSchemaVersion };
            var s = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath));
            if (s is null) throw new JsonException("设置文件为空或不是 JSON 对象");
            s.NormalizeForUse();
            if (s.SchemaVersion < CurrentSchemaVersion)
            {
                var from = s.SchemaVersion;
                var backup = BackupExisting($"v{from}-{DateTime.Now:yyyyMMdd-HHmmss}");
                s.SchemaVersion = CurrentSchemaVersion;
                s.Save();
                LastLoadNotice = backup is null
                    ? $"旧版设置（v{from}）已迁移到 v{CurrentSchemaVersion}。"
                    : $"旧版设置（v{from}）已迁移到 v{CurrentSchemaVersion}；原文件备份为 {Path.GetFileName(backup)}。";
            }
            else if (s.SchemaVersion > CurrentSchemaVersion)
            {
                LastLoadNotice = $"设置文件版本 v{s.SchemaVersion} 比当前程序（v{CurrentSchemaVersion}）新，已按兼容方式加载，未知字段会被忽略。";
            }
            return s;
        }
        catch (Exception ex)
        {
            var backup = BackupExisting($"corrupt-{DateTime.Now:yyyyMMdd-HHmmss}");
            LastLoadNotice = backup is null
                ? $"设置文件无法读取，已使用默认设置：{ex.Message}"
                : $"设置文件损坏，已备份为 {Path.GetFileName(backup)} 并恢复默认设置：{ex.Message}";
            return new AppSettings { SchemaVersion = CurrentSchemaVersion };
        }
    }

    /// <summary>把旧版/手改 JSON 里的 null 集合和字符串字段规整为可用值；不改变任何用户意图。</summary>
    public void NormalizeForUse()
    {
        Printer ??= string.Empty;
        DailyPages ??= string.Empty;
        CoverSequenceTemplateId ??= string.Empty;
        ExternalWordProgId ??= string.Empty;
        ExternalWordProcessName ??= string.Empty;
        ExternalSpreadsheetProgId ??= string.Empty;
        ExternalSpreadsheetProcessName ??= string.Empty;
        ExternalPdfEditorPath ??= string.Empty;
        SkippedVersion ??= string.Empty;
        CoverSequenceTemplates ??= new List<CoverSequenceTemplate>();
        CoverSequenceTemplates = CoverSequenceTemplates.Where(t => t is not null).ToList();
        foreach (var template in CoverSequenceTemplates)
        {
            template.Id ??= string.Empty;
            template.Name ??= string.Empty;
            template.Pattern ??= string.Empty;
        }
        PrinterProfiles ??= new Dictionary<string, PrinterProfile>(StringComparer.OrdinalIgnoreCase);
        var normalizedProfiles = new Dictionary<string, PrinterProfile>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in PrinterProfiles)
        {
            if (string.IsNullOrWhiteSpace(pair.Key) || pair.Value is null) continue;
            normalizedProfiles[pair.Key.Trim()] = pair.Value;
        }
        PrinterProfiles = normalizedProfiles;
    }

    /// <summary>返回该打印机生效的调度参数：有专属配置档用档，否则用全局超时/间隔值。</summary>
    public PrinterProfile ResolveTuning(string? printerName)
    {
        if (!string.IsNullOrWhiteSpace(printerName) && PrinterProfiles is not null &&
            PrinterProfiles.TryGetValue(printerName.Trim(), out var profile) && profile is not null)
            return profile;
        return new PrinterProfile
        {
            TimeoutSec = TimeoutSec,
            HangSeconds = HangSeconds,
            CoverPairStepIntervalMs = CoverPairStepIntervalMs,
            CoverPairWaitDrainEachStep = CoverPairWaitDrainEachStep,
            QueueGraceMs = QueueGraceMs,
            QueuePollMs = QueuePollMs,
        };
    }

    private static string? BackupExisting(string tag)
    {
        try
        {
            if (!File.Exists(FilePath)) return null;
            var backup = FilePath + $".{tag}.bak";
            File.Copy(FilePath, backup, overwrite: false);
            return backup;
        }
        catch
        {
            return null;
        }
    }

    public void Save()
    {
        // 先写进程/调用唯一的临时文件再原子替换，避免写一半崩溃留下损坏的配置；
        // 多开时各窗口不再共用同一个 .tmp，后保存者生效（整文件替换，不会互相写花）。
        LastSaveError = null;
        try
        {
            SchemaVersion = CurrentSchemaVersion;
            Directory.CreateDirectory(DataDir);
            var json = JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true });
            WriteTextAtomic(FilePath, json);
        }
        catch (Exception ex)
        {
            LastSaveError = ex.Message;
        }
    }

    /// <summary>写同目录唯一临时文件后原子替换；被其他进程短暂占用时重试，失败抛出。</summary>
    internal static void WriteTextAtomic(string path, string contents)
    {
        var tmp = $"{path}.{Environment.ProcessId}.{Guid.NewGuid():N}.tmp";
        try
        {
            File.WriteAllText(tmp, contents);
            for (var attempt = 0; ; attempt++)
            {
                try
                {
                    // 同目录 rename 覆盖（MoveFileEx REPLACE_EXISTING）：原子替换，且不像 File.Replace
                    // 那样在高并发下额外留下 ~RF*.TMP 临时文件。
                    File.Move(tmp, path, overwrite: true);
                    return;
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 3)
                {
                    Thread.Sleep(40 * (attempt + 1));
                }
            }
        }
        finally
        {
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
        }
    }
}
