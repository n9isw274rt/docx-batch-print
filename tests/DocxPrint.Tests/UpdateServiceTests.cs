using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class UpdateServiceTests
{
    [Theory]
    [InlineData("v1.2.3", "1.2.3")]
    [InlineData("1.2.3", "1.2.3")]
    [InlineData("V1.2.3", "1.2.3")]
    [InlineData("1.2", "1.2.0")]
    [InlineData("1", "1.0.0")]
    [InlineData("v1.2.3-beta", "1.2.3")]
    [InlineData("1.2.3+build.5", "1.2.3")]
    public void ParseVersion_Valid(string tag, string expected)
    {
        Assert.Equal(Version.Parse(expected), UpdateService.ParseVersion(tag));
    }

    [Theory]
    [InlineData("")]
    [InlineData("abc")]
    [InlineData("v")]
    [InlineData("v1.x.0")]
    public void ParseVersion_Invalid_ReturnsNull(string tag)
    {
        Assert.Null(UpdateService.ParseVersion(tag));
    }

    [Fact]
    public void ParseVersion_NewerThanCurrent_ComparesCorrectly()
    {
        var next = UpdateService.ParseVersion("v1.1.2");
        var current = UpdateService.ParseVersion("v1.1.1");

        Assert.NotNull(next);
        Assert.NotNull(current);
        Assert.True(next > current);
    }
}
