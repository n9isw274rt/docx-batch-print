namespace DocxPrint;

internal static class Program
{
    /// <summary>从进程启动开始计时，用于在日志里记录首屏耗时。</summary>
    public static readonly System.Diagnostics.Stopwatch StartupClock = System.Diagnostics.Stopwatch.StartNew();

    [STAThread]
    private static void Main(string[] args)
    {
        StartupClock.Restart();
        // 自检模式：DocxPrint.exe --selftest <文件夹> <打印机> [份数] [页码范围]
        if (args.Length > 0 && args[0].Equals("--selftest", StringComparison.OrdinalIgnoreCase))
        {
            Environment.Exit(SelfTest(args));
            return;
        }

        // 更新器模式：等旧进程退出后覆盖文件并重启（不建窗口，必须在单实例检查之前）
        if (args.Length > 0 && args[0].Equals(UpdateInstaller.ApplyFlag, StringComparison.OrdinalIgnoreCase))
        {
            Environment.Exit(UpdateInstaller.Apply(args));
            return;
        }

        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        // 经典 Win32 的观感来自"系统对话框字体 + 紧凑间距"，字体别自己换成 9pt 雅黑 UI
        var uiFont = SystemFonts.MessageBoxFont;
        if (uiFont is null || uiFont.SizeInPoints < 6f) uiFont = Control.DefaultFont;
        Application.SetDefaultFont(uiFont);

        // 任何未处理异常都别弹 CLR 崩溃框吓人
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => ReportFatal(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) => ReportFatal(e.ExceptionObject as Exception);

        using var mutex = new Mutex(true, @"Local\DocxPrint.SingleInstance", out var isFirst);
        if (!isFirst)
        {
            MessageBox.Show($"「{AppInfo.DisplayName}」已经在运行了，别开两个抢打印机。", "提示",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        // 后台清理旧的更新临时目录（旧版遗留的整目录副本立即清掉，新版的保留一天）。
        // 延迟执行，避免和刚刚完成替换、尚未退出的更新器抢文件；失败时下次启动再试。
        _ = Task.Run(async () =>
        {
            await Task.Delay(TimeSpan.FromSeconds(2)).ConfigureAwait(false);
            UpdateInstaller.CleanupOldTempDirs();
            await Task.Delay(TimeSpan.FromSeconds(3)).ConfigureAwait(false);
            UpdateInstaller.CleanupOldTempDirs();
        });

        // 支持 DocxPrint.exe "D:\某文件夹"，也支持直接把文件夹拖到 exe 图标上
        var startupPaths = args.Where(a => !a.StartsWith("--", StringComparison.Ordinal)).ToArray();
        Application.Run(new MainForm(startupPaths));
    }

    private static void ReportFatal(Exception? ex)
    {
        if (ex is null) return;
        try
        {
            var dir = Path.Combine(AppSettings.DataDir, "logs");
            Directory.CreateDirectory(dir);
            File.AppendAllText(Path.Combine(dir, $"{DateTime.Now:yyyyMMdd}.log"),
                $"{DateTime.Now:HH:mm:ss}  [崩溃] {ex}{Environment.NewLine}");
        }
        catch { }

        MessageBox.Show("程序遇到未处理的错误：\r\n\r\n" + ex.Message, "错误",
            MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private static int SelfTest(string[] args)
    {
        try { Console.OutputEncoding = System.Text.Encoding.UTF8; } catch { }

        if (args.Length < 3)
        {
            Console.WriteLine("用法: DocxPrint.exe --selftest <文件夹> <打印机> [份数] [页码范围]");
            return 2;
        }

        var folder = args[1];
        var printer = args[2];
        var copies = args.Length > 3 && int.TryParse(args[3], out var c) ? c : 1;
        var pages = args.Length > 4 ? args[4] : string.Empty;

        var all = Spooler.ListPrinters();
        var entry = all.FirstOrDefault(p => p.Name.Equals(printer, StringComparison.OrdinalIgnoreCase))
                    ?? all.FirstOrDefault(p => p.Name.StartsWith(printer, StringComparison.OrdinalIgnoreCase))
                    ?? all.FirstOrDefault(p => p.Name.Contains(printer, StringComparison.OrdinalIgnoreCase));

        var files = Directory.Exists(folder)
            ? Directory.EnumerateFiles(folder, "*.*", SearchOption.TopDirectoryOnly)
                .Where(f => f.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                            f.EndsWith(".doc", StringComparison.OrdinalIgnoreCase))
                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                .OrderBy(f => f, StringComparer.CurrentCulture)
                .ToList()
            : new List<string> { folder };

        Console.WriteLine($"打印机 : {entry?.Name ?? printer}");
        Console.WriteLine($"文件数 : {files.Count}  份数: {copies}  页码: {(pages.Length == 0 ? "全部" : pages)}");
        Console.WriteLine();

        var opt = new PrintOptions(entry?.Name ?? printer, entry?.Port ?? string.Empty, copies, pages, 180, 120);
        var progress = new Progress<JobUpdate>(u =>
            Console.WriteLine($"  [{u.Index + 1}] {u.State,-8} 页数={u.PageCount} 用时={u.Elapsed.TotalSeconds:F1}s {u.Message}"));

        try
        {
            var tasks = files.Select((f, i) => new PrintTask(i, f)).ToList();
            var summary = PrintEngine.RunAsync(tasks, opt, progress, CancellationToken.None).GetAwaiter().GetResult();
            Thread.Sleep(200);
            Console.WriteLine();
            Console.WriteLine($"完成：成功 {summary.Ok}，失败 {summary.Failed}，跳过 {summary.Skipped}，用时 {summary.Elapsed.TotalSeconds:F1}s");
            return summary.Failed == 0 ? 0 : 1;
        }
        catch (Exception ex)
        {
            Console.WriteLine("异常: " + ex.Message);
            return 3;
        }
    }
}



