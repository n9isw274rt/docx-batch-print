using System.IO.Compression;
using System.Text;
using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public sealed class UpdateInstallerTests : IDisposable
{
    private readonly string _root;

    public UpdateInstallerTests()
    {
        _root = Path.Combine(Path.GetTempPath(), "DocxPrint-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_root);
    }

    public void Dispose()
    {
        // 个别用例会把文件设为只读，清理前先恢复可删
        try
        {
            foreach (var file in Directory.EnumerateFiles(_root, "*", SearchOption.AllDirectories))
            {
                try
                {
                    var attrs = File.GetAttributes(file);
                    if ((attrs & FileAttributes.ReadOnly) != 0)
                        File.SetAttributes(file, attrs & ~FileAttributes.ReadOnly);
                }
                catch { }
            }
        }
        catch { }
        try { Directory.Delete(_root, recursive: true); } catch { }
    }

    private string P(params string[] parts) => Path.Combine(new[] { _root }.Concat(parts).ToArray());

    /// <summary>够通过 PE 头校验的最小假 exe；内容按 marker 区分，便于断言替换结果。</summary>
    private static byte[] FakeExe(byte marker)
    {
        var bytes = new byte[4096];
        bytes[0] = (byte)'M';
        bytes[1] = (byte)'Z';
        BitConverter.GetBytes(0x80).CopyTo(bytes, 0x3C);
        bytes[0x80] = (byte)'P';
        bytes[0x81] = (byte)'E';
        for (var i = 0x90; i < bytes.Length; i++) bytes[i] = (byte)(marker + (i % 13));
        return bytes;
    }

    private static void WriteZipEntry(ZipArchive zip, string name, byte[] data)
    {
        var entry = zip.CreateEntry(name);
        using var stream = entry.Open();
        stream.Write(data, 0, data.Length);
    }

    private (string TargetDir, string TargetExe, string ExeName) CreateInstall(byte marker, params string[] extraFiles)
    {
        var target = P("install");
        Directory.CreateDirectory(target);
        var exeName = "DocxPrint-v9.9.9-win-x64.exe";
        var exe = Path.Combine(target, exeName);
        File.WriteAllBytes(exe, FakeExe(marker));
        foreach (var file in extraFiles)
        {
            var full = Path.Combine(target, file);
            Directory.CreateDirectory(Path.GetDirectoryName(full)!);
            File.WriteAllText(full, "keep me: " + file);
        }

        return (target, exe, exeName);
    }

    [Fact]
    public void Prepare_ExeAsset_CopiesOnlyExecutable()
    {
        var tempRoot = P("temp1");
        Directory.CreateDirectory(tempRoot);
        var download = P("download.bin");
        File.WriteAllBytes(download, FakeExe(0x41));

        var newExe = UpdateInstaller.Prepare(download, "DocxPrint-v9.9.9-win-x64.exe", tempRoot);

        Assert.NotNull(newExe);
        Assert.Equal("DocxPrint.exe", Path.GetFileName(newExe));
        Assert.Equal(FakeExe(0x41), File.ReadAllBytes(newExe));
        Assert.Equal(new[] { newExe! }, Directory.GetFiles(tempRoot, "*", SearchOption.AllDirectories));
    }

    [Fact]
    public void Prepare_ZipAsset_ExtractsOnlyExecutable()
    {
        var tempRoot = P("temp2");
        Directory.CreateDirectory(tempRoot);
        var download = P("download.bin");
        using (var zip = ZipFile.Open(download, ZipArchiveMode.Create))
        {
            WriteZipEntry(zip, "DocxPrint.exe", FakeExe(0x5A));
            WriteZipEntry(zip, "README.txt", Encoding.UTF8.GetBytes("not part of the app"));
            WriteZipEntry(zip, "data/unrelated.bin", new byte[] { 1, 2, 3 });
        }

        // 注意：下载文件统一叫 update.bin，必须以资产名判断是不是 zip，不能看下载路径的扩展名
        var newExe = UpdateInstaller.Prepare(download, "DocxPrint-v9.9.9-win-x64.zip", tempRoot);

        Assert.NotNull(newExe);
        Assert.Equal(FakeExe(0x5A), File.ReadAllBytes(newExe));
        Assert.Equal(new[] { newExe! }, Directory.GetFiles(tempRoot, "*", SearchOption.AllDirectories));
    }

    [Fact]
    public void Prepare_ZipWithAmbiguousExecutables_ReturnsNull()
    {
        var tempRoot = P("temp3");
        Directory.CreateDirectory(tempRoot);
        var download = P("download.bin");
        using (var zip = ZipFile.Open(download, ZipArchiveMode.Create))
        {
            WriteZipEntry(zip, "a.exe", FakeExe(0x01));
            WriteZipEntry(zip, "b.exe", FakeExe(0x02));
        }

        Assert.Null(UpdateInstaller.Prepare(download, "update.zip", tempRoot));
    }

    [Fact]
    public void Prepare_NonExecutableContent_ReturnsNull()
    {
        var tempRoot = P("temp4");
        Directory.CreateDirectory(tempRoot);
        var download = P("download.bin");
        File.WriteAllText(download, "<html>404 not a program</html>");

        Assert.Null(UpdateInstaller.Prepare(download, "DocxPrint-v9.9.9-win-x64.exe", tempRoot));
    }

    [Fact]
    public void CopyUpdaterRuntime_CopiesOnlyMinimalAppFiles()
    {
        var app = P("app");
        Directory.CreateDirectory(app);
        Directory.CreateDirectory(Path.Combine(app, "sub"));
        var exe = Path.Combine(app, "DocxPrint-v9.9.9-win-x64.exe");
        File.WriteAllBytes(exe, new byte[] { 1 });
        File.WriteAllBytes(Path.Combine(app, "DocxPrint.dll"), new byte[] { 2 });
        File.WriteAllText(Path.Combine(app, "DocxPrint.deps.json"), "{}");
        File.WriteAllText(Path.Combine(app, "DocxPrint.runtimeconfig.json"), "{}");
        File.WriteAllText(Path.Combine(app, "personal.txt"), "must not be copied");
        File.WriteAllText(Path.Combine(app, "sub", "photo.jpg"), "must not be copied");

        var stage = P("stage");
        UpdateInstaller.CopyUpdaterRuntime(app, exe, stage, includeRuntimeFiles: true);

        var names = Directory.GetFiles(stage).Select(f => Path.GetFileName(f)!).OrderBy(n => n).ToArray();
        Assert.Equal(
            new[]
            {
                "DocxPrint-v9.9.9-win-x64.exe", "DocxPrint.deps.json", "DocxPrint.dll",
                "DocxPrint.runtimeconfig.json",
            },
            names);
        Assert.False(Directory.Exists(Path.Combine(stage, "sub")));
        Assert.False(File.Exists(Path.Combine(stage, "personal.txt")));

        // 单文件发布：只复制 exe，即便目录里碰巧躺着同名的 dll 也不带
        var singleStage = P("stage-single");
        UpdateInstaller.CopyUpdaterRuntime(app, exe, singleStage, includeRuntimeFiles: false);
        Assert.Equal(
            new[] { "DocxPrint-v9.9.9-win-x64.exe" },
            Directory.GetFiles(singleStage).Select(f => Path.GetFileName(f)!).ToArray());
    }

    [Fact]
    public void ReplaceExecutable_ReplacesOnlyTheExecutable()
    {
        var (target, exe, exeName) = CreateInstall(0x4F, "notes.txt", Path.Combine("docs", "user.dat"));
        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);
        var newExe = P("new.exe");
        File.WriteAllBytes(newExe, FakeExe(0x4E));

        var backup = UpdateInstaller.ReplaceExecutable(newExe, target, tempRoot, exeName);

        Assert.Equal(FakeExe(0x4E), File.ReadAllBytes(exe));
        Assert.Equal(FakeExe(0x4F), File.ReadAllBytes(backup));
        Assert.Equal("keep me: notes.txt", File.ReadAllText(Path.Combine(target, "notes.txt")));
        Assert.Equal("keep me: docs\\user.dat", File.ReadAllText(Path.Combine(target, "docs", "user.dat")));
        Assert.Equal(
            new[] { exeName, "notes.txt" },
            Directory.GetFiles(target).Select(f => Path.GetFileName(f)!).OrderBy(n => n).ToArray());
        Assert.Empty(Directory.EnumerateFiles(target, "*.tmp", SearchOption.AllDirectories));
    }

    [Fact]
    public void ReplaceExecutable_ReadOnlyTarget_IsReplaced()
    {
        // 微信接收的 exe 常带只读属性；只读目标不能让自动更新失败
        var (target, exe, exeName) = CreateInstall(0x4F, "notes.txt");
        File.SetAttributes(exe, File.GetAttributes(exe) | FileAttributes.ReadOnly);
        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);
        var newExe = P("new.exe");
        File.WriteAllBytes(newExe, FakeExe(0x4E));

        var backup = UpdateInstaller.ReplaceExecutable(newExe, target, tempRoot, exeName);

        Assert.Equal(FakeExe(0x4E), File.ReadAllBytes(exe));
        Assert.Equal(FakeExe(0x4F), File.ReadAllBytes(backup));
        Assert.False(File.GetAttributes(exe).HasFlag(FileAttributes.ReadOnly));
        Assert.Equal("keep me: notes.txt", File.ReadAllText(Path.Combine(target, "notes.txt")));
    }

    [Fact]
    public void ReplaceExecutable_ReadOnlyNewFile_LeavesTargetWritable()
    {
        var (target, exe, exeName) = CreateInstall(0x4F);
        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);
        var newExe = P("new.exe");
        File.WriteAllBytes(newExe, FakeExe(0x4E));
        File.SetAttributes(newExe, File.GetAttributes(newExe) | FileAttributes.ReadOnly);

        UpdateInstaller.ReplaceExecutable(newExe, target, tempRoot, exeName);

        Assert.Equal(FakeExe(0x4E), File.ReadAllBytes(exe));
        Assert.False(File.GetAttributes(exe).HasFlag(FileAttributes.ReadOnly));
    }

    [Fact]
    public void ReplaceExecutable_MissingNewFile_LeavesInstallUntouched()
    {
        var (target, exe, exeName) = CreateInstall(0x4F, "notes.txt");
        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);

        Assert.Throws<FileNotFoundException>(() =>
            UpdateInstaller.ReplaceExecutable(P("missing.exe"), target, tempRoot, exeName));

        Assert.Equal(FakeExe(0x4F), File.ReadAllBytes(exe));
        Assert.Equal("keep me: notes.txt", File.ReadAllText(Path.Combine(target, "notes.txt")));
        Assert.Empty(Directory.EnumerateFiles(target, "*.tmp", SearchOption.AllDirectories));
    }

    [Fact]
    public void RestoreExecutable_PutsBackupBack()
    {
        var (target, exe, exeName) = CreateInstall(0x4F, "notes.txt");
        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);
        var newExe = P("new.exe");
        File.WriteAllBytes(newExe, FakeExe(0x4E));

        var backup = UpdateInstaller.ReplaceExecutable(newExe, target, tempRoot, exeName);
        UpdateInstaller.RestoreExecutable(backup, target, exeName);

        Assert.Equal(FakeExe(0x4F), File.ReadAllBytes(exe));
        Assert.Equal("keep me: notes.txt", File.ReadAllText(Path.Combine(target, "notes.txt")));
    }

    [Fact]
    public void RestoreExecutable_ReadOnlyTargetAndBackup_IsRestoredWritable()
    {
        var (target, exe, exeName) = CreateInstall(0x4F);
        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);
        var newExe = P("new.exe");
        File.WriteAllBytes(newExe, FakeExe(0x4E));

        var backup = UpdateInstaller.ReplaceExecutable(newExe, target, tempRoot, exeName);
        File.SetAttributes(exe, File.GetAttributes(exe) | FileAttributes.ReadOnly);
        File.SetAttributes(backup, File.GetAttributes(backup) | FileAttributes.ReadOnly);

        UpdateInstaller.RestoreExecutable(backup, target, exeName);

        Assert.Equal(FakeExe(0x4F), File.ReadAllBytes(exe));
        Assert.False(File.GetAttributes(exe).HasFlag(FileAttributes.ReadOnly));
    }

    [Fact]
    public void Apply_RejectsInvalidArguments()
    {
        Assert.Equal(2, UpdateInstaller.Apply(new[] { UpdateInstaller.ApplyFlag }));

        var tempRoot = P("temp");
        Directory.CreateDirectory(tempRoot);
        var (target, _, exeName) = CreateInstall(0x4F);
        var newExe = Path.Combine(tempRoot, "new.exe");
        File.WriteAllBytes(newExe, FakeExe(0x4E));
        var outside = P("outside.exe");
        File.WriteAllBytes(outside, FakeExe(0x4D));

        // 新 exe 不在临时目录里
        Assert.Equal(5, UpdateInstaller.Apply(new[] { UpdateInstaller.ApplyFlag, outside, target, "1", tempRoot, exeName }));
        // 新 exe 不存在
        Assert.Equal(3, UpdateInstaller.Apply(new[]
        {
            UpdateInstaller.ApplyFlag, Path.Combine(tempRoot, "missing.exe"), target, "1", tempRoot, exeName,
        }));
        // PID 非法
        Assert.Equal(4, UpdateInstaller.Apply(new[] { UpdateInstaller.ApplyFlag, newExe, target, "not-a-pid", tempRoot, exeName }));
        // 文件名不是纯文件名
        Assert.Equal(5, UpdateInstaller.Apply(new[] { UpdateInstaller.ApplyFlag, newExe, target, "1", tempRoot, ".." }));
        Assert.Equal(5, UpdateInstaller.Apply(new[]
        {
            UpdateInstaller.ApplyFlag, newExe, target, "1", tempRoot, Path.Combine("sub", exeName),
        }));
        // 这些路径都不应触发任何替换
        Assert.Equal(FakeExe(0x4F), File.ReadAllBytes(Path.Combine(target, exeName)));
    }

    [Fact]
    public void CreateTempRoot_IsUniqueUnderSystemTemp()
    {
        var a = UpdateInstaller.CreateTempRoot();
        var b = UpdateInstaller.CreateTempRoot();

        Assert.NotEqual(a, b);
        var tempRoot = Path.TrimEndingDirectorySeparator(Path.GetFullPath(Path.GetTempPath()));
        Assert.StartsWith(tempRoot + Path.DirectorySeparatorChar, a);
        Assert.StartsWith("DocxPrint-update-", Path.GetFileName(a));
    }
}
