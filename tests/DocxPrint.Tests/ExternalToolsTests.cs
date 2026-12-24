using Xunit;

namespace DocxPrint.Tests;

public class ExternalToolsTests
{
    [Fact]
    public void Settings_DefaultExternalToolOverrides_AreEmpty()
    {
        var s = new AppSettings();
        Assert.Equal(string.Empty, s.ExternalWordProgId);
        Assert.Equal(string.Empty, s.ExternalWordProcessName);
        Assert.Equal(string.Empty, s.ExternalSpreadsheetProgId);
        Assert.Equal(string.Empty, s.ExternalSpreadsheetProcessName);
        Assert.Equal(string.Empty, s.ExternalPdfEditorPath);
    }

    [Theory]
    [InlineData("KWPS.Application", "KWPS.Application")]
    [InlineData(" Word.Application ", "Word.Application")]
    [InlineData("Custom.WordApp", "Custom.WordApp")]
    public void WordProgId_ExplicitOverride_IsUsedVerbatimAfterTrim(string configured, string expected)
    {
        Assert.Equal(expected, ExternalTools.ResolveWordProgId(configured));
    }

    [Theory]
    [InlineData("KET.Application", "et")]
    [InlineData("Excel.Application", "EXCEL")]
    [InlineData("KWPS.Application", "wps")]
    [InlineData("Word.Application", "WINWORD")]
    public void ProcessName_IsDerivedFromProgId(string progId, string expected)
    {
        var sheet = progId is "KET.Application" or "Excel.Application";
        Assert.Equal(expected, sheet
            ? ExternalTools.ResolveSpreadsheetProcessName("", progId)
            : ExternalTools.ResolveWordProcessName("", progId));
    }

    [Fact]
    public void ExplicitProcessName_OverridesDerivedValue()
    {
        Assert.Equal("MYAPP", ExternalTools.ResolveWordProcessName(" MYAPP ", "Word.Application"));
        Assert.Equal("MYET", ExternalTools.ResolveSpreadsheetProcessName("MYET", "Excel.Application"));
    }

    [Fact]
    public void SettingsOverride_ApplyAndFrom_RoundTripAndTrim()
    {
        var settings = new ExternalToolSettings(
            " Word.Application ",
            " WINWORD ",
            " Excel.Application ",
            " EXCEL ",
            " \"C:\\Tools\\PDFXEdit.exe\" ");
        var cfg = new AppSettings();
        settings.ApplyTo(cfg);

        Assert.Equal("Word.Application", cfg.ExternalWordProgId);
        Assert.Equal("WINWORD", cfg.ExternalWordProcessName);
        Assert.Equal("Excel.Application", cfg.ExternalSpreadsheetProgId);
        Assert.Equal("EXCEL", cfg.ExternalSpreadsheetProcessName);
        Assert.Equal("C:\\Tools\\PDFXEdit.exe", cfg.ExternalPdfEditorPath);
        Assert.Equal(new ExternalToolSettings("Word.Application", "WINWORD", "Excel.Application", "EXCEL", "C:\\Tools\\PDFXEdit.exe"),
            ExternalToolSettings.From(cfg));
    }

    [Fact]
    public void PdfOverride_ExistingFileIsUsed_InvalidOverrideIsRejected()
    {
        var dir = Path.Combine(Path.GetTempPath(), "DocxPrintPdfTest-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        var temp = Path.Combine(dir, "PDFXEdit.exe");
        File.WriteAllText(temp, string.Empty);
        try
        {
            Assert.Equal(Path.GetFullPath(temp), PdfXChangeCli.FindEditorPath(temp));
            var probe = ExternalTools.ProbePdf(new ExternalToolSettings("", "", "", "", temp));
            Assert.True(probe.Available);
            Assert.Equal("PDF-XChange Editor", probe.DisplayName);

            var arbitrary = Path.Combine(dir, "Other.exe");
            File.WriteAllText(arbitrary, string.Empty);
            Assert.Null(PdfXChangeCli.FindEditorPath(arbitrary));
            var wrongExe = ExternalTools.ProbePdf(new ExternalToolSettings("", "", "", "", arbitrary));
            Assert.False(wrongExe.Available);
            Assert.Contains("PDF-XChange", wrongExe.Detail);
        }
        finally
        {
            try { Directory.Delete(dir, recursive: true); } catch { }
        }

        var missing = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".exe");
        Assert.Null(PdfXChangeCli.FindEditorPath(missing));
        var bad = ExternalTools.ProbePdf(new ExternalToolSettings("", "", "", "", missing));
        Assert.False(bad.Available);
        Assert.Contains("不存在", bad.Detail);
    }

    [Fact]
    public void UnknownCustomProgId_WithoutProcessName_IsReportedAsWatchdogNotReady()
    {
        var settings = new ExternalToolSettings("No.Such.DocxPrint.CustomWord", "", "", "", "");
        var probe = ExternalTools.ProbeWord(settings);
        Assert.False(probe.Available);
        Assert.Equal(string.Empty, probe.ProcessName);
        Assert.False(probe.WatchdogReady);
    }

    [Fact]
    public void Probe_ExplicitWordProbe_ReportsAvailabilityFromRegistry()
    {
        var settings = new ExternalToolSettings("KWPS.Application", "", "", "", "");
        var probe = ExternalTools.ProbeWord(settings);
        Assert.Equal("KWPS.Application", probe.Effective);
        Assert.Equal("wps", probe.ProcessName);
        Assert.Equal("WPS 文字", probe.DisplayName);
        // 本机是否安装 WPS 不应让单测依赖：只验证探测结果与实际注册表一致。
        Assert.Equal(Type.GetTypeFromProgID("KWPS.Application") is not null, probe.Available);
    }

    [Fact]
    public void Settings_ExternalToolProperties_RoundTripThroughJson()
    {
        var original = new AppSettings
        {
            ExternalWordProgId = "Word.Application",
            ExternalWordProcessName = "WINWORD",
            ExternalSpreadsheetProgId = "Excel.Application",
            ExternalSpreadsheetProcessName = "EXCEL",
            ExternalPdfEditorPath = "D:\\Tools\\PDFXEdit.exe",
        };
        var loaded = System.Text.Json.JsonSerializer.Deserialize<AppSettings>(
            System.Text.Json.JsonSerializer.Serialize(original))!;
        Assert.Equal("Word.Application", loaded.ExternalWordProgId);
        Assert.Equal("WINWORD", loaded.ExternalWordProcessName);
        Assert.Equal("Excel.Application", loaded.ExternalSpreadsheetProgId);
        Assert.Equal("EXCEL", loaded.ExternalSpreadsheetProcessName);
        Assert.Equal("D:\\Tools\\PDFXEdit.exe", loaded.ExternalPdfEditorPath);
    }
}
