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
}
