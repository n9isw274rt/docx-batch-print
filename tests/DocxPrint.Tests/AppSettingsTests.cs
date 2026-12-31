using System.Text.Json;
using Xunit;

namespace DocxPrint.Tests;

public class AppSettingsTests
{
    [Fact]
    public void DefaultPrintMode_IsDaily()
    {
        Assert.Equal(0, new AppSettings().PrintMode);
    }

    [Fact]
    public void PrintMode_RoundTripsThroughJson()
    {
        var json = JsonSerializer.Serialize(new AppSettings { PrintMode = 2 });
        var back = JsonSerializer.Deserialize<AppSettings>(json)!;
        Assert.Equal(2, back.PrintMode);
    }

    [Fact]
    public void OldSettingsWithoutPrintMode_DefaultToDaily()
    {
        var back = JsonSerializer.Deserialize<AppSettings>("""{"Printer":"HP","Copies":3}""")!;
        Assert.Equal(0, back.PrintMode);
        Assert.Equal("HP", back.Printer);
    }

    [Fact]
    public void WriteTextAtomic_ConcurrentWriters_LeaveCompleteJsonAndNoTempFiles()
    {
        var dir = Path.Combine(Path.GetTempPath(), "DocxPrint-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var path = Path.Combine(dir, "settings.json");
            var payloads = Enumerable.Range(0, 8)
                .Select(i => JsonSerializer.Serialize(new AppSettings { Copies = i + 1 }))
                .ToArray();

            Parallel.For(0, 32, i => AppSettings.WriteTextAtomic(path, payloads[i % payloads.Length]));

            var final = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(path));
            Assert.NotNull(final);
            Assert.InRange(final!.Copies, 1, 8);
            Assert.Equal(new[] { "settings.json" }, Directory.GetFiles(dir).Select(Path.GetFileName).ToArray());
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
