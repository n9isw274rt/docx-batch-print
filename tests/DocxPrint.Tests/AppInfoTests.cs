using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class AppInfoTests
{
    [Theory]
    [InlineData("1.4.4.0", "1.4.4")]
    [InlineData("1.4.4.1", "1.4.4.1")]
    [InlineData("1.4.4.12", "1.4.4.12")]
    [InlineData("2.0.0.0", "2.0.0")]
    [InlineData("1.4.4", "1.4.4")]
    public void FormatVersion_ShowsFourthPartOnlyWhenNonZero(string version, string expected)
    {
        Assert.Equal(expected, AppInfo.FormatVersion(Version.Parse(version)));
    }
}
