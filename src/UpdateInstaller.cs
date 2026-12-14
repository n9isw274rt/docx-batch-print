using System.Diagnostics;
using System.IO.Compression;

namespace DocxPrint;

/// <summary>
/// 就地更新：主程序把新文件解压到临时目录，然后从临时副本启动"更新器"模式，
/// 等主程序退出后覆盖文件并重新启动。
/// 之所以要临时副本，是因为正在运行的 exe/dll 无法被覆盖。
/// </summary>
public static class UpdateInstaller
{
    public const string ApplyFlag = "--apply-update";

    /// <summary>更新器进程入口。参数：解压目录、安装目录、父进程 PID、临时根目录。</summary>
    public static int Apply(string[] args)
    {
        if (args.Length < 5)
        {
            return 2;
        }

        var sourceDir = args[1];
        var targetDir = args[2];
        var tempRoot = args[4];

        try
        {
            if (int.TryParse(args[3], out var pid) && pid > 0)
            {
                try
                {
                    using var parent = Process.GetProcessById(pid);
                    // 最多等 30 秒；绝不允许把更新器卡在这里
                    if (!parent.WaitForExit(30_000))
                    {
                        File.AppendAllText(Path.Combine(Path.GetTempPath(), "DocxPrint-update.log"),
                            $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} 等待进程 {pid} 超时，继续更新{Environment.NewLine}");
                    }
                }
                catch (Exception)
                {
                    // 父进程已退出、或没有权限查询：都不该阻塞更新
                }
            }

            for (var attempt = 0; attempt < 15; attempt++)
            {
                try
                {
                    CopyDirectory(sourceDir, targetDir);
                    break;
                }
                catch (IOException) when (attempt < 14)
                {
                    Thread.Sleep(500);      // 文件可能还被占用，重试
                }
            }

            var exe = Path.Combine(targetDir, "DocxPrint.exe");
            if (File.Exists(exe))
                Process.Start(new ProcessStartInfo(exe) { WorkingDirectory = targetDir, UseShellExecute = true });

            return 0;
        }
        catch (Exception ex)
        {
            try
            {
                File.AppendAllText(Path.Combine(Path.GetTempPath(), "DocxPrint-update-error.log"),
                    $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {ex}{Environment.NewLine}");
            }
            catch { }

            MessageBox.Show("更新失败：" + ex.Message + "\r\n\r\n可以直接到 Release 页面手动下载新版。",
                "更新失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
        finally
        {
            TryDelete(tempRoot);
        }
    }

    private static void CopyDirectory(string source, string target)
    {
        Directory.CreateDirectory(target);

        foreach (var dir in Directory.EnumerateDirectories(source, "*", SearchOption.AllDirectories))
            Directory.CreateDirectory(Path.Combine(target, Path.GetRelativePath(source, dir)));

        foreach (var file in Directory.EnumerateFiles(source, "*", SearchOption.AllDirectories))
        {
            var dest = Path.Combine(target, Path.GetRelativePath(source, file));
            File.Copy(file, dest, overwrite: true);
        }
    }

    private static void TryDelete(string path)
    {
        for (var attempt = 0; attempt < 5; attempt++)
        {
            try
            {
                if (Directory.Exists(path)) Directory.Delete(path, recursive: true);
                return;
            }
            catch { Thread.Sleep(300); }
        }
    }

    /// <summary>把当前程序复制到临时目录，作为更新器启动（更新器自己不会被覆盖）。</summary>
    public static bool TryLaunchUpdater(string extractedDir, string tempRoot, out string error)
    {
        error = string.Empty;
        try
        {
            var stage = Path.Combine(tempRoot, "app");
            CopyDirectory(AppContext.BaseDirectory, stage);

            var exe = Path.Combine(stage, "DocxPrint.exe");
            if (!File.Exists(exe)) { error = "临时副本创建失败。"; return false; }

            var args = $"{ApplyFlag} \"{extractedDir}\" \"{AppContext.BaseDirectory}\" {Environment.ProcessId} \"{tempRoot}\"";
            Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false, WorkingDirectory = stage });
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }

    /// <summary>解压更新包，返回解压目录。</summary>
    public static string? Extract(string zipPath, string tempRoot)
    {
        try
        {
            var dir = Path.Combine(tempRoot, "files");
            Directory.CreateDirectory(dir);
            ZipFile.ExtractToDirectory(zipPath, dir, overwriteFiles: true);
            return dir;
        }
        catch
        {
            return null;
        }
    }
}


