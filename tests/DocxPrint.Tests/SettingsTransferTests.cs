using System.Text.Json;
using Xunit;

namespace DocxPrint.Tests;

public class SettingsTransferTests
{
    [Fact]
    public void Parse_LegacyJsonWithoutSchema_GetsCurrentVersionAndNormalizesNulls()
    {
        const string json = """
        {
          "Printer": "HP",
          "TimeoutSec": 123,
          "DailyPages": null,
          "CoverSequenceTemplateId": null,
          "ExternalWordProgId": null,
          "CoverSequenceTemplates": [
            { "Id": "a", "Name": "规则", "Pattern": "皮内皮内" },
            null
          ]
        }
        """;
        var settings = SettingsTransfer.Parse(json, out var error);

        Assert.Null(error);
        Assert.NotNull(settings);
        Assert.Equal(AppSettings.CurrentSchemaVersion, settings!.SchemaVersion);
        Assert.Equal("HP", settings.Printer);
        Assert.Equal(string.Empty, settings.DailyPages);
        Assert.Equal(string.Empty, settings.CoverSequenceTemplateId);
        Assert.Equal(string.Empty, settings.ExternalWordProgId);
        Assert.Single(settings.CoverSequenceTemplates);
        Assert.Equal("皮内皮内", settings.CoverSequenceTemplates[0].Pattern);
    }

    [Theory]
    [InlineData("[]")]
    [InlineData("{}")]
    [InlineData("not json")]
    [InlineData("null")]
    public void Parse_InvalidInput_GivesError(string json)
    {
        var settings = SettingsTransfer.Parse(json, out var error);
        Assert.Null(settings);
        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public void Parse_UnknownJsonObject_IsRejectedInsteadOfBecomingDefaults()
    {
        var settings = SettingsTransfer.Parse("""{"name":"package","version":"1.0.0","scripts":{"test":"x"}}""", out var error);
        Assert.Null(settings);
        Assert.Contains("没有识别到任何已知设置字段", error);
    }

    [Fact]
    public void Parse_KnownPropertyNames_AreCaseInsensitive()
    {
        var settings = SettingsTransfer.Parse("""{"printer":"HP 测试","timeoutsec":123}""", out var error);
        Assert.Null(error);
        Assert.NotNull(settings);
        Assert.Equal("HP 测试", settings!.Printer);
        Assert.Equal(123, settings.TimeoutSec);
        Assert.Equal(AppSettings.CurrentSchemaVersion, settings.SchemaVersion);
    }

    [Fact]
    public void Parse_NewerSchema_IsRejectedWithClearError()
    {
        var json = JsonSerializer.Serialize(new AppSettings { SchemaVersion = AppSettings.CurrentSchemaVersion + 1 });
        var settings = SettingsTransfer.Parse(json, out var error);
        Assert.Null(settings);
        Assert.Contains("更新", error);
    }

    [Fact]
    public void ExportAndImportFile_RoundTripAllKeyFields()
    {
        var original = new AppSettings
        {
            Printer = "HP 测试",
            PrintMode = 1,
            CoverSource = 1,
            CoverCopies = 6,
            ContentCopies = 3,
            TimeoutSec = 321,
            HangSeconds = 99,
            ExternalWordProgId = "Word.Application",
            ExternalSpreadsheetProgId = "Excel.Application",
            ExternalPdfEditorPath = @"D:\Tools\PDFXEdit.exe",
            CoverSequenceTemplateId = "custom-1",
            CoverSequenceTemplates = new List<CoverSequenceTemplate>
            {
                new() { Id = "custom-1", Name = "3-2-1", Pattern = "皮3 内 皮2 内 皮 内" },
            },
        };
        var tempDir = Path.Combine(Path.GetTempPath(), "DocxPrintTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        var path = Path.Combine(tempDir, "export.json");
        try
        {
            Assert.True(SettingsTransfer.Export(original, path, out var exportError));
            Assert.Null(exportError);

            var loaded = SettingsTransfer.ImportFile(path, out var importError);
            Assert.Null(importError);
            Assert.NotNull(loaded);
            Assert.Equal("HP 测试", loaded!.Printer);
            Assert.Equal(1, loaded.PrintMode);
            Assert.Equal(6, loaded.CoverCopies);
            Assert.Equal(321, loaded.TimeoutSec);
            Assert.Equal(99, loaded.HangSeconds);
            Assert.Equal("Word.Application", loaded.ExternalWordProgId);
            Assert.Equal("Excel.Application", loaded.ExternalSpreadsheetProgId);
            Assert.Equal(@"D:\Tools\PDFXEdit.exe", loaded.ExternalPdfEditorPath);
            Assert.Equal("custom-1", loaded.CoverSequenceTemplateId);
            Assert.Equal("皮3 内 皮2 内 皮 内", Assert.Single(loaded.CoverSequenceTemplates).Pattern);
            Assert.Equal(AppSettings.CurrentSchemaVersion, loaded.SchemaVersion);
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public void InstallToFile_BacksUpExistingSettingsAndWritesAtomically()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "DocxPrintTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        var target = Path.Combine(tempDir, "settings.json");
        File.WriteAllText(target, """{"Printer":"旧设置","SchemaVersion":1}""");
        try
        {
            var imported = new AppSettings { Printer = "新设置", TimeoutSec = 456, SchemaVersion = 0 };
            var backup = SettingsTransfer.InstallToFile(imported, target, out var error);

            Assert.Null(error);
            Assert.NotNull(backup);
            Assert.True(File.Exists(backup));
            Assert.Contains("旧设置", File.ReadAllText(backup));

            var installed = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(target))!;
            Assert.Equal("新设置", installed.Printer);
            Assert.Equal(456, installed.TimeoutSec);
            Assert.Equal(AppSettings.CurrentSchemaVersion, installed.SchemaVersion);
            Assert.False(File.Exists(target + ".tmp"));
        }
        finally
        {
            try { Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }

    [Fact]
    public void Clone_IsDeepForTemplatesAndExternalSettings()
    {
        var source = new AppSettings();
        source.CoverSequenceTemplates[0].Name = "原始名字";
        var clone = SettingsTransfer.Clone(source);
        clone.CoverSequenceTemplates[0].Name = "克隆后改名";
        clone.ExternalPdfEditorPath = @"C:\other.exe";

        Assert.Equal("原始名字", source.CoverSequenceTemplates[0].Name);
        Assert.Equal(string.Empty, source.ExternalPdfEditorPath);
    }

    [Fact]
    public void AdvancedSchedulingDefaults_AndRoundTrip()
    {
        var defaults = new AppSettings();
        Assert.Equal(2500, defaults.QueueGraceMs);
        Assert.Equal(250, defaults.QueuePollMs);
        Assert.Equal(10, defaults.StatusRefreshSec);
        Assert.Equal(30, defaults.UpdateCheckIntervalMin);

        var opt = new PrintOptions("printer", string.Empty, 1, string.Empty, 180, 120);
        Assert.Equal(2500, opt.QueueGraceMs);
        Assert.Equal(250, opt.QueuePollMs);

        var json = System.Text.Json.JsonSerializer.Serialize(new AppSettings
        {
            QueueGraceMs = 1200,
            QueuePollMs = 100,
            StatusRefreshSec = 25,
            UpdateCheckIntervalMin = 60,
        });
        var loaded = System.Text.Json.JsonSerializer.Deserialize<AppSettings>(json)!;
        Assert.Equal(1200, loaded.QueueGraceMs);
        Assert.Equal(100, loaded.QueuePollMs);
        Assert.Equal(25, loaded.StatusRefreshSec);
        Assert.Equal(60, loaded.UpdateCheckIntervalMin);
    }

    [Fact]
    public void PrinterProfiles_OverrideGlobalTuningPerPrinter_AndRoundTrip()
    {
        var cfg = new AppSettings { TimeoutSec = 180, CoverPairStepIntervalMs = 1000, QueueGraceMs = 2500 };
        cfg.PrinterProfiles["HP 测试"] = new PrinterProfile
        {
            TimeoutSec = 420,
            HangSeconds = 150,
            CoverPairStepIntervalMs = 1800,
            CoverPairWaitDrainEachStep = false,
            QueueGraceMs = 4000,
            QueuePollMs = 400,
        };

        Assert.Equal(420, cfg.ResolveTuning("hp 测试").TimeoutSec);
        Assert.Equal(1800, cfg.ResolveTuning("HP 测试").CoverPairStepIntervalMs);
        Assert.False(cfg.ResolveTuning("HP 测试").CoverPairWaitDrainEachStep);
        Assert.Equal(400, cfg.ResolveTuning("HP 测试").QueuePollMs);
        // 没有专属配置的打印机仍用全局值。
        Assert.Equal(180, cfg.ResolveTuning("其他打印机").TimeoutSec);
        Assert.Equal(2500, cfg.ResolveTuning("其他打印机").QueueGraceMs);

        var loaded = JsonSerializer.Deserialize<AppSettings>(JsonSerializer.Serialize(cfg))!;
        loaded.NormalizeForUse();
        Assert.Equal(420, loaded.ResolveTuning("hp 测试").TimeoutSec);
        Assert.Equal(4, loaded.ResolveTuning("HP 测试").QueueGraceMs / 1000);
    }

    [Fact]
    public void Clone_IsDeepForPrinterProfiles()
    {
        var source = new AppSettings();
        source.PrinterProfiles["打印机 A"] = new PrinterProfile { TimeoutSec = 300 };
        var clone = SettingsTransfer.Clone(source);
        clone.PrinterProfiles["打印机 A"].TimeoutSec = 999;
        clone.PrinterProfiles["打印机 B"] = new PrinterProfile();

        Assert.Equal(300, source.PrinterProfiles["打印机 A"].TimeoutSec);
        Assert.False(source.PrinterProfiles.ContainsKey("打印机 B"));
    }
}
