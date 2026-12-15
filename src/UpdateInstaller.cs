using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;

namespace DocxPrint;

/// <summary>
/// 就地更新。设计原则：
/// 1. 更新只安装**主程序 exe**；安装目录里的其他文件一律不复制、不备份、不删除。
/// 2. 更新器只是当前程序 exe 的最小临时副本；临时目录里只会有更新器、新 exe 和旧 exe 备份，不再整目录搬运。
/// 3. 新 exe 先复制到目标目录旁的临时文件并核对哈希，再同卷改名覆盖；启动失败时用备份还原。
/// </summary>
public static class UpdateInstaller
{
    public const string ApplyFlag = "--apply-update";

    private const int WaitParentSeconds = 30;
    private const int ReplaceAttempts = 15;
    private const int ReplaceRetryDelayMs = 500;
    private const long MaxExecutableBytes = 256L * 1024 * 1024;

    /// <summary>每次更新一个独立的临时根目录，避免两次尝试撞车。</summary>
    public static string CreateTempRoot()
    {
        var tag = Guid.NewGuid().ToString("N")[..8];
        return Path.Combine(Path.GetTempPath(),
            $"DocxPrint-update-{DateTime.Now:yyyyMMddHHmmssfff}-{Environment.ProcessId}-{tag}");
    }

    /// <summary>
    /// 从下载文件（可能是单文件 exe，也可能是 zip 包）里取出**唯一要安装的主程序 exe**。
    /// zip 只提取其中的 exe，包内其他文件一律忽略。返回临时目录里的新 exe 路径；失败返回 null。
    /// </summary>
    public static string? Prepare(string downloadedPath, string assetName, string tempRoot)
    {
        try
        {
            var newDir = Path.Combine(tempRoot, "new");
            Directory.CreateDirectory(newDir);
            var newExe = Path.Combine(newDir, "DocxPrint.exe");

            if (assetName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            {
                using var archive = ZipFile.OpenRead(downloadedPath);
                var candidates = archive.Entries
                    .Where(e => !string.IsNullOrEmpty(e.Name) &&
                                e.Name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                var entry = candidates.FirstOrDefault(e => e.Name.Equals("DocxPrint.exe", StringComparison.OrdinalIgnoreCase))
                            ?? (candidates.Count == 1 ? candidates[0] : null);
                if (entry is null || entry.Length <= 0 || entry.Length > MaxExecutableBytes) return null;
                entry.ExtractToFile(newExe, overwrite: true);
            }
            else
            {
                if (new FileInfo(downloadedPath).Length > MaxExecutableBytes) return null;
                File.Copy(downloadedPath, newExe, overwrite: true);
            }

            if (!IsWindowsExecutable(newExe))
            {
                TryDeleteFile(newExe);
                return null;
            }

            return newExe;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// 把运行更新器所需的最小文件集复制到临时目录（绝不会复制安装目录里的其他内容）。
    /// 单文件发布只需要 exe 本身；开发构建等框架依赖形态再带上本程序集的 dll / deps / runtimeconfig。
    /// </summary>
    public static void CopyUpdaterRuntime(string baseDir, string exePath, string stageDir, bool includeRuntimeFiles)
    {
        Directory.CreateDirectory(stageDir);
        var exeName = Path.GetFileName(exePath);
        File.Copy(exePath, Path.Combine(stageDir, exeName), overwrite: true);

        if (!includeRuntimeFiles) return;

        foreach (var suffix in new[] { ".dll", ".deps.json", ".runtimeconfig.json" })
        {
            var source = Path.Combine(baseDir, AssemblyName + suffix);
            if (File.Exists(source)) File.Copy(source, Path.Combine(stageDir, AssemblyName + suffix), overwrite: true);
        }
    }

    /// <summary>把当前程序的最小运行副本放进临时目录，作为更新器进程的可执行文件。</summary>
    public static bool StageUpdater(string tempRoot, out string updaterExe, out string error)
    {
        error = string.Empty;
        updaterExe = string.Empty;
        try
        {
            var currentExe = Environment.ProcessPath;
            if (string.IsNullOrEmpty(currentExe) || !File.Exists(currentExe))
            {
                error = "找不到当前程序文件。";
                return false;
            }

            var stage = Path.Combine(tempRoot, "updater");
            if (Directory.Exists(stage)) Directory.Delete(stage, recursive: true);

            // 单文件发布目录里只有 exe，只需要复制 exe；开发构建等多文件形态再带上同名的 dll / 配置文件。
            var includeRuntime = File.Exists(Path.Combine(AppContext.BaseDirectory, AssemblyName + ".dll"));
            CopyUpdaterRuntime(AppContext.BaseDirectory, currentExe, stage, includeRuntime);

            var exeName = Path.GetFileName(currentExe);
            updaterExe = Path.Combine(stage, exeName);
            if (!File.Exists(updaterExe))
            {
                error = $"临时副本创建失败（找不到 {exeName}）。";
                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }

    /// <summary>
    /// 启动更新器：临时副本带上新 exe 路径、目标目录、父进程 PID、临时根目录和当前 exe 文件名。
    /// 更新器是**当前版本**的副本，所以后续版本只需要继续提供同样的 --apply-update 入口即可。
    /// </summary>
    public static bool TryLaunchUpdater(string newExePath, string tempRoot, out string error)
    {
        error = string.Empty;
        try
        {
            var newExeFull = Path.GetFullPath(newExePath);
            var tempRootFull = NormalizeDir(tempRoot);
            if (!IsUnder(newExeFull, tempRootFull))
            {
                error = "更新文件不在临时目录内。";
                return false;
            }
            if (!File.Exists(newExeFull))
            {
                error = "更新文件不存在。";
                return false;
            }

            if (!StageUpdater(tempRootFull, out var updaterExe, out error)) return false;

            var exeName = Path.GetFileName(Environment.ProcessPath);
            if (string.IsNullOrEmpty(exeName))
            {
                error = "找不到当前程序文件名。";
                return false;
            }

            // 用 ArgumentList 传参：BaseDirectory 末尾的反斜杠 + 手写引号会把引号转义掉
            var psi = new ProcessStartInfo(updaterExe)
            {
                UseShellExecute = false,
                WorkingDirectory = Path.GetDirectoryName(updaterExe)!,
            };
            psi.ArgumentList.Add(ApplyFlag);
            psi.ArgumentList.Add(newExeFull);
            psi.ArgumentList.Add(NormalizeDir(AppContext.BaseDirectory));
            psi.ArgumentList.Add(Environment.ProcessId.ToString());
            psi.ArgumentList.Add(tempRootFull);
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

    /// <summary>
    /// 更新器进程入口。参数：新 exe 路径、安装目录、父进程 PID、临时根目录、当前 exe 文件名。
    /// 只替换安装目录中的主程序 exe，不触碰目录里的其他文件；失败时用备份还原。
    /// </summary>
    public static int Apply(string[] args)
    {
        if (args.Length < 6) return 2;

        var exeName = args[5];
        if (!IsValidExeName(exeName)) return 5;

        string newExe;
        string targetDir;
        string tempRoot;
        try
        {
            newExe = Path.GetFullPath(args[1]);
            targetDir = NormalizeDir(args[2]);
            tempRoot = NormalizeDir(args[4]);
        }
        catch
        {
            return 5;
        }

        // 只允许安装临时目录里的文件，且目标 exe 必须真实存在；防止 --apply-update 被误用成任意文件覆盖。
        if (!IsUnder(newExe, tempRoot)) return 5;
        if (!File.Exists(newExe)) return 3;
        if (!Directory.Exists(targetDir)) return 6;

        var targetExe = Path.Combine(targetDir, exeName);
        if (!File.Exists(targetExe)) return 7;

        if (!int.TryParse(args[3], out var pid) || pid <= 0) return 4;
        if (!WaitForParent(pid))
        {
            MessageBox.Show("原程序没有退出，更新已取消。请关闭程序后重试。",
                "更新取消", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return 4;
        }

        string? backup = null;
        try
        {
            backup = ReplaceExecutable(newExe, targetDir, tempRoot, exeName);
            Process.Start(new ProcessStartInfo(targetExe) { WorkingDirectory = targetDir, UseShellExecute = true });
            return 0;
        }
        catch (Exception ex)
        {
            var detail = ex.Message;
            if (backup is not null)
            {
                try
                {
                    RestoreExecutable(backup, targetDir, exeName);
                    detail += "\r\n已还原旧版本。";
                }
                catch (Exception restoreEx)
                {
                    detail += "\r\n还原旧版本失败：" + restoreEx.Message + "\r\n备份位置：" + backup;
                }
            }

            TryLog("DocxPrint-update-error.log", $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {ex}");
            MessageBox.Show("更新失败：" + detail + "\r\n\r\n可以直接到 Release 页面手动下载新版。",
                "更新失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    /// <summary>
    /// 只替换目标目录中的主程序 exe。步骤：
    /// 先把新 exe 复制到目标目录旁的临时文件并核对哈希 → 备份旧 exe 到 tempRoot\backup → 同卷改名覆盖。
    /// 任何一步失败都不会改动目标目录里的其他文件；返回旧 exe 的备份路径。
    /// </summary>
    public static string ReplaceExecutable(string newExePath, string targetDir, string tempRoot, string exeName)
    {
        if (!IsValidExeName(exeName)) throw new ArgumentException("无效的程序文件名。", nameof(exeName));

        var targetDirFull = NormalizeDir(targetDir);
        var targetExe = Path.Combine(targetDirFull, exeName);
        var newExeFull = Path.GetFullPath(newExePath);
        if (!File.Exists(newExeFull)) throw new FileNotFoundException("更新文件不存在。", newExeFull);
        if (!File.Exists(targetExe)) throw new FileNotFoundException("当前程序文件不存在。", targetExe);

        // 备份只保存旧的主程序 exe，不复制安装目录里的其他内容。
        var backupDir = Path.Combine(NormalizeDir(tempRoot), "backup");
        Directory.CreateDirectory(backupDir);
        var backupExe = Path.Combine(backupDir, exeName);

        // 临时文件必须与目标 exe 同目录（同卷），rename 才是原子的；名字以当前 exe 为前缀便于排查/清理。
        var staging = Path.Combine(targetDirFull, $".{exeName}.{Guid.NewGuid():N}.tmp");
        try
        {
            File.Copy(newExeFull, staging, overwrite: true);
            if (!FilesHaveSameHash(newExeFull, staging))
                throw new IOException("新版本文件复制后校验不一致。");

            File.Copy(targetExe, backupExe, overwrite: true);

            for (var attempt = 0; ; attempt++)
            {
                try
                {
                    // 微信等接收的文件常带“只读”属性；只读目标会让 File.Move 覆盖报
                    // “Access to the path is denied.”。更新前清掉只读，替换后再确保新文件可写。
                    ClearReadOnly(targetExe);
                    File.Move(staging, targetExe, overwrite: true);
                    ClearReadOnly(targetExe);
                    break;
                }
                catch (Exception ex) when ((ex is IOException or UnauthorizedAccessException) && attempt < ReplaceAttempts - 1)
                {
                    Thread.Sleep(ReplaceRetryDelayMs);
                }
            }
        }
        catch
        {
            TryDeleteFile(staging);
            throw;
        }

        return backupExe;
    }

    /// <summary>用备份还原旧的主程序 exe（只在替换成功后启动新版本失败时使用）。</summary>
    public static void RestoreExecutable(string backupExe, string targetDir, string exeName)
    {
        if (!IsValidExeName(exeName)) throw new ArgumentException("无效的程序文件名。", nameof(exeName));
        if (!File.Exists(backupExe)) throw new FileNotFoundException("找不到旧版本备份。", backupExe);

        var targetExe = Path.Combine(NormalizeDir(targetDir), exeName);
        for (var attempt = 0; ; attempt++)
        {
            try
            {
                ClearReadOnly(targetExe);
                File.Copy(backupExe, targetExe, overwrite: true);
                ClearReadOnly(targetExe);
                break;
            }
            catch (Exception ex) when ((ex is IOException or UnauthorizedAccessException) && attempt < ReplaceAttempts - 1)
            {
                Thread.Sleep(ReplaceRetryDelayMs);
            }
        }
    }

    /// <summary>
    /// 启动时后台清理更新临时目录：
    /// - 旧版曾把整个安装目录复制进 app/，这种遗留目录立即清掉；
    /// - 新版的临时目录只含更新器、新 exe 与旧 exe 备份，保留一天便于排查。
    /// 位于正在运行的程序目录之内的目录绝不删除。
    /// </summary>
    public static void CleanupOldTempDirs()
    {
        try
        {
            var selfDir = NormalizeDir(AppContext.BaseDirectory);
            var cutoff = DateTime.Now.AddDays(-1);
            foreach (var dir in Directory.EnumerateDirectories(Path.GetTempPath(), "DocxPrint-update-*"))
            {
                try
                {
                    var full = NormalizeDir(dir);
                    if (full.Equals(selfDir, StringComparison.OrdinalIgnoreCase) || IsUnder(selfDir, full)) continue;

                    var legacy = Directory.Exists(Path.Combine(full, "app"));   // 1.2.2 及更早：整目录副本
                    var old = Directory.GetLastWriteTime(full) < cutoff;
                    if (!legacy && !old) continue;

                    Directory.Delete(full, recursive: true);
                }
                catch { }
            }

            CleanupStaleStagingFiles(selfDir);
        }
        catch { }
    }

    /// <summary>清理上次更新异常中断后可能留在安装目录里的 .&lt;exe&gt;.&lt;guid&gt;.tmp 文件（只删一天前的）。</summary>
    private static void CleanupStaleStagingFiles(string appDir)
    {
        try
        {
            var exeName = Path.GetFileName(Environment.ProcessPath ?? string.Empty);
            if (string.IsNullOrEmpty(exeName)) return;

            var prefix = "." + exeName + ".";
            var cutoff = DateTime.Now.AddDays(-1);
            foreach (var file in Directory.EnumerateFiles(appDir))
            {
                try
                {
                    var name = Path.GetFileName(file);
                    if (!name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
                        !name.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase)) continue;
                    if (File.GetLastWriteTime(file) < cutoff) File.Delete(file);
                }
                catch { }
            }
        }
        catch { }
    }

    private static string AssemblyName => typeof(UpdateInstaller).Assembly.GetName().Name ?? "DocxPrint";

    private static bool WaitForParent(int pid)
    {
        try
        {
            using var parent = Process.GetProcessById(pid);
            return parent.WaitForExit(WaitParentSeconds * 1000);
        }
        catch
        {
            // 父进程已经退出，或没有权限查询它：继续；文件被占用时由复制重试兜底
            return true;
        }
    }

    private static bool IsValidExeName(string name) =>
        !string.IsNullOrEmpty(name) &&
        name is not "." and not ".." &&
        name == Path.GetFileName(name) &&
        name.IndexOfAny(Path.GetInvalidFileNameChars()) < 0;

    /// <summary>只做最基础的 PE 头校验，挡住把 HTML 错误页或损坏内容当成程序安装上去。</summary>
    private static bool IsWindowsExecutable(string path)
    {
        try
        {
            using var fs = File.OpenRead(path);
            if (fs.Length < 1024) return false;

            using var reader = new BinaryReader(fs);
            if (reader.ReadUInt16() != 0x5A4D) return false;   // "MZ"

            fs.Position = 0x3C;
            var peOffset = reader.ReadInt32();
            if (peOffset <= 0 || peOffset > fs.Length - 4) return false;

            fs.Position = peOffset;
            return reader.ReadUInt32() == 0x00004550;         // "PE\0\0"
        }
        catch
        {
            return false;
        }
    }

    private static bool FilesHaveSameHash(string left, string right)
    {
        using var a = File.OpenRead(left);
        using var b = File.OpenRead(right);
        return SHA256.HashData(a).AsSpan().SequenceEqual(SHA256.HashData(b));
    }

    private static string NormalizeDir(string path) =>
        Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));

    private static bool IsUnder(string path, string dir)
    {
        var full = Path.GetFullPath(path);
        var root = NormalizeDir(dir);
        var prefix = root.EndsWith(Path.DirectorySeparatorChar) ? root : root + Path.DirectorySeparatorChar;
        return full.Length > root.Length && full.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 清除文件的只读属性（微信接收的 exe 常带只读）。只读不构成安全边界，
    /// 但会让 File.Move/File.Copy 覆盖时报 UnauthorizedAccessException。
    /// 失败时保持原状，由后续文件操作按原逻辑报错/重试。
    /// </summary>
    private static void ClearReadOnly(string path)
    {
        try
        {
            if (!File.Exists(path)) return;
            var attrs = File.GetAttributes(path);
            if ((attrs & FileAttributes.ReadOnly) == 0) return;
            File.SetAttributes(path, attrs & ~FileAttributes.ReadOnly);
        }
        catch { }
    }

    private static void TryDeleteFile(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { }
    }

    private static void TryLog(string fileName, string text)
    {
        try { File.AppendAllText(Path.Combine(Path.GetTempPath(), fileName), text + Environment.NewLine); }
        catch { }
    }
}
