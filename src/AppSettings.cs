using System.Text.Json;

namespace DocxPrint;

public sealed class AppSettings
{
    public string Printer { get; set; } = string.Empty;

    /// <summary>上次选择的打印模式：0 日常 / 1 封面内容分打 / 2 封皮按页分打；启动时恢复。</summary>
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

    /// <summary>外部 Word COM 后端 ProgID 覆盖；空=自动（优先 KWPS.Application，未注册时 Word.Application）。</summary>
    public string ExternalWordProgId { get; set; } = string.Empty;

    /// <summary>Word 后端进程名（WPS=wps，Word=WINWORD）；空=按 ProgID 自动推导。</summary>
    public string ExternalWordProcessName { get; set; } = string.Empty;

    /// <summary>外部表格 COM 后端 ProgID 覆盖；空=自动（优先 KET.Application，未注册时 Excel.Application）。</summary>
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
                if (s is not null) return s;
            }
        }
        catch { /* 配置坏了就用默认值，别让程序起不来 */ }
        return new AppSettings();
    }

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
