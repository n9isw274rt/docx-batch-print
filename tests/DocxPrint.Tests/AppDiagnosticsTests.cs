using Xunit;

namespace DocxPrint.Tests;

public class AppDiagnosticsTests
{
    [Fact]
    public void ClipboardTextContainsVersionRuntimeAndPaths()
    {
        var text = AppDiagnostics.BuildTextForClipboard();

        Assert.Contains(AppInfo.DisplayName, text);
        Assert.Contains(AppInfo.VersionText, text);
        Assert.Contains("系统:", text);
        Assert.Contains("运行时:", text);
        Assert.Contains("WPS:", text);
        Assert.Contains("程序:", text);
        Assert.Contains("数据:", text);
        Assert.Contains("日志:", text);
        Assert.Contains(AppDiagnostics.DataDirectory, text);
        Assert.Contains(AppDiagnostics.LogDirectory, text);
    }

    [Fact]
    public void EnvironmentDescriptionsAreNonEmpty()
    {
        Assert.Contains("Windows", AppDiagnostics.OsText());
        Assert.False(string.IsNullOrWhiteSpace(AppDiagnostics.RuntimeText()));
        Assert.False(string.IsNullOrWhiteSpace(AppDiagnostics.WpsText()));
        Assert.False(string.IsNullOrWhiteSpace(AppDiagnostics.AppDirectory));
        Assert.False(string.IsNullOrWhiteSpace(AppDiagnostics.BuildText));
    }
}
