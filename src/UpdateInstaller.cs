using System.Diagnostics;
using System.IO.Compression;

namespace DocxPrint;

/// <summary>
/// 就地更新：主程序把新版本准备到临时目录，再从临时副本启动"更新器"模式，
/// 等主程序退出后覆盖文件并重新启动。之所以要临时副本，是因为运行中的 exe 无法被覆盖。
/// </summary>
public static class UpdateInstaller
{
    public const string ApplyFlag = "--apply-update";

    /// <summary>
    /// 准备更新文件：下载下来的可能是单文件 exe，也可能是 zip。
    /// 统一整理成 files 目录（内含 DocxPrint.exe）。失败返回 null。
    /// </summary>
    public static string? Prepare(string downloadedPath, string tempRoot)
    {
        try
        {
            var dir = Path.Combine(tempRoot, "files");
            Directory.CreateDirectory(dir);
            var targetExe = Path.Combine(dir, "DocxPrint.exe");

            if (downloadedPath.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            {
                ZipFile.ExtractToDirectory(downloadedPath, dir, overwriteFiles: true);
            }
            else
            {
                File.Copy(downloadedPath, targetExe, overwrite: true);
            }

            return File.Exists(targetExe) ? dir : null;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>更新器进程入口。参数：更新文件目录、安装目录、父进程 PID、临时根目录。</summary>
    public static int Apply(string[] args)
    {
        if (args.Length < 5) return 2;

        var sourceDir = args[1];
        var targetDir = args[2];
        var tempRoot = args[4];
        var exeName = args.Length >= 6 ? args[5] : "DocxPrint.exe";
        // 只接受纯文件名，防止参数被用来拼路径
        if (string.IsNullOrEmpty(exeName) || exeName != Path.GetFileName(exeName) ||
            exeName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            return 5;

        var sourceExe = Path.Combine(sourceDir, "DocxPrint.exe");
        if (!File.Exists(sourceExe))
            return 3;

        try
        {
            if (int.TryParse(args[3], out var pid) && pid > 0)
            {
                try
                {
                    using var parent = Process.GetProcessById(pid);
                    // 最多等 30 秒；父进程没退就放弃更新，避免覆盖一个还在运行的 exe
                    if (!parent.WaitForExit(30_000))
                    {
                        MessageBox.Show("原程序没有退出，更新已取消。请关闭程序后重试。",
                            "更新取消", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return 4;
                    }
                }
                catch (Exception)
                {
                    // 父进程已经退出，或没有权限查询它：继续
                }
            }

            // 备份当前安装，覆盖失败时还原
            var backup = Path.Combine(tempRoot, "backup");
            CopyDirectory(targetDir, backup);

            void CopyUpdate()
            {
                CopyDirectory(sourceDir, targetDir, skipRootFile: "DocxPrint.exe");
                File.Copy(sourceExe, Path.Combine(targetDir, exeName), overwrite: true);
            }

            try
            {
                for (var attempt = 0; attempt < 15; attempt++)
                {
                    try
                    {
                        CopyUpdate();
                        break;
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException && attempt < 14)
                    {
                        Thread.Sleep(500);
                    }
                }
            }
            catch (Exception)
            {
                try { CopyDirectory(backup, targetDir); } catch { }
                throw;
            }

            var exe = Path.Combine(targetDir, exeName);
            if (!File.Exists(exe)) throw new IOException("更新后的程序文件不存在：" + exeName);
            Process.Start(new ProcessStartInfo(exe) { WorkingDirectory = targetDir, UseShellExecute = true });
            return 0;
        }
        catch (Exception ex)
        {
            TryLog("DocxPrint-update-error.log", $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {ex}");

            MessageBox.Show("更新失败：" + ex.Message + "\r\n\r\n可以直接到 Release 页面手动下载新版。",
                "更新失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
        // 不在这里删临时目录：更新器自身就在 tempRoot 里运行，删不掉；
        // 留到下次启动由 CleanupOldTempDirs 清理。
    }

    /// <summary>启动时清掉一天前的更新临时目录。</summary>
    public static void CleanupOldTempDirs()
    {
        try
        {
            var cutoff = DateTime.Now.AddDays(-1);
            foreach (var dir in Directory.EnumerateDirectories(Path.GetTempPath(), "DocxPrint-update-*"))
            {
                try
                {
                    if (Directory.GetLastWriteTime(dir) < cutoff) Directory.Delete(dir, recursive: true);
                }
                catch { }
            }
        }
        catch { }
    }

    private static void CopyDirectory(string source, string target, string? skipRootFile = null)
    {
        Directory.CreateDirectory(target);

        foreach (var dir in Directory.EnumerateDirectories(source, "*", SearchOption.AllDirectories))
            Directory.CreateDirectory(Path.Combine(target, Path.GetRelativePath(source, dir)));

        foreach (var file in Directory.EnumerateFiles(source, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(source, file);
            if (skipRootFile is not null && rel.Equals(skipRootFile, StringComparison.OrdinalIgnoreCase)) continue;
            File.Copy(file, Path.Combine(target, rel), overwrite: true);
        }
    }

    private static void TryLog(string fileName, string text)
    {
        try { File.AppendAllText(Path.Combine(Path.GetTempPath(), fileName), text + Environment.NewLine); }
        catch { }
    }

    /// <summary>把当前程序复制到临时目录，作为更新器启动（更新器自己不会被覆盖）。</summary>
    public static bool TryLaunchUpdater(string extractedDir, string tempRoot, out string error)
    {
        error = string.Empty;
        try
        {
            var stage = Path.Combine(tempRoot, "app");
            CopyDirectory(AppContext.BaseDirectory, stage);

            // 程序可能被改成任意文件名（发布资产就是 DocxPrint-v1.2.0-win-x64.exe），不能写死 DocxPrint.exe
            var exeName = Path.GetFileName(Environment.ProcessPath);
            if (string.IsNullOrEmpty(exeName)) exeName = "DocxPrint.exe";
            var exe = Path.Combine(stage, exeName);
            if (!File.Exists(exe)) { error = $"临时副本创建失败（找不到 {exeName}）。"; return false; }

            // 用 ArgumentList 传参：BaseDirectory 末尾的反斜杠 + 手写引号会把引号转义掉
            var psi = new ProcessStartInfo(exe) { UseShellExecute = false, WorkingDirectory = stage };
            psi.ArgumentList.Add(ApplyFlag);
            psi.ArgumentList.Add(extractedDir);
            psi.ArgumentList.Add(AppContext.BaseDirectory);
            psi.ArgumentList.Add(Environment.ProcessId.ToString());
            psi.ArgumentList.Add(tempRoot);
            psi.ArgumentList.Add(exeName);
            Process.Start(psi);
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }
}

