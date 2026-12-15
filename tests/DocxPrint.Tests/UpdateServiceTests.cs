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
    [InlineData("v1.4.4.1", "1.4.4.1")]
    [InlineData("1.4.4.12", "1.4.4.12")]
    [InlineData("v1.4.4.1-beta", "1.4.4.1")]
    public void ParseVersion_Valid(string tag, string expected)
    {
        Assert.Equal(Version.Parse(expected), UpdateService.ParseVersion(tag));
    }

    [Theory]
    [InlineData("")]
    [InlineData("abc")]
    [InlineData("v")]
    [InlineData("v1.x.0")]
    [InlineData("v1.4.4.1.2")]
    public void ParseVersion_Invalid_ReturnsNull(string tag)
    {
        Assert.Null(UpdateService.ParseVersion(tag));
    }

    [Theory]
    [InlineData("DocxPrint-v1.3.1-win-x64.exe", false, 0)]
    [InlineData("DocxPrint-v1.3.1-win-x64.zip", false, 2)]
    [InlineData("DocxPrint-v1.3.1-win-x64-selfcontained.exe", false, 4)]
    [InlineData("DocxPrint-v1.3.1-win-x64-selfcontained.zip", false, 6)]
    [InlineData("DocxPrint-v1.3.1-win-x64-selfcontained.exe", true, 0)]
    [InlineData("DocxPrint-v1.3.1-win-x64-selfcontained.zip", true, 2)]
    [InlineData("DocxPrint-v1.3.1-win-x64.exe", true, 4)]
    [InlineData("SHA256SUMS.txt", false, -1)]
    public void ScoreUpdateAsset_MatchesDeploymentFlavor(string name, bool preferSelfContained, int expected)
    {
        Assert.Equal(expected, UpdateService.ScoreUpdateAsset(name, preferSelfContained));
    }

    [Theory]
    [InlineData(300_000, false)]
    [InlineData(16L * 1024 * 1024 - 1, false)]
    [InlineData(16L * 1024 * 1024, true)]
    [InlineData(66_000_000, true)]
    public void IsSelfContainedExeSize_UsesSizeThreshold(long bytes, bool expected)
    {
        Assert.Equal(expected, UpdateService.IsSelfContainedExeSize(bytes));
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

    [Theory]
    [InlineData("v1.4.4.1", "1.4.4.0", true)]
    [InlineData("v1.4.4.2", "1.4.4.1", true)]
    [InlineData("v1.4.4.10", "1.4.4.9", true)]
    [InlineData("v1.4.5", "1.4.4.1", true)]
    [InlineData("v1.4.4", "1.4.4.0", false)]
    [InlineData("v1.4.4.0", "1.4.4.0", false)]
    [InlineData("v1.4.4.1", "1.4.4.1", false)]
    [InlineData("v1.4.4.1", "1.4.5.0", false)]
    public void ParseVersion_FourPartComparesAgainstAssemblyVersion(string tag, string current, bool newer)
    {
        var remote = UpdateService.ParseVersion(tag);
        Assert.NotNull(remote);
        Assert.Equal(newer, remote > Version.Parse(current));
    }

    [Theory]
    [InlineData("v1.4.4", "DocxPrint-v1.4.4-win-x64.exe",
        "https://gitee.com/kjhg345tr/docx-batch-print/releases/download/v1.4.4/DocxPrint-v1.4.4-win-x64.exe")]
    [InlineData(" v1.4.4 ", "SHA256SUMS.txt",
        "https://gitee.com/kjhg345tr/docx-batch-print/releases/download/v1.4.4/SHA256SUMS.txt")]
    [InlineData("v1.4.4.1", "DocxPrint-v1.4.4.1-win-x64.exe",
        "https://gitee.com/kjhg345tr/docx-batch-print/releases/download/v1.4.4.1/DocxPrint-v1.4.4.1-win-x64.exe")]
    public void GiteeMirrorUrl_MatchesMirrorReleaseDownloadPath(string tag, string name, string expected)
    {
        Assert.Equal(expected, UpdateService.GiteeMirrorUrl(tag, name));
    }

    [Theory]
    [InlineData(null, "DocxPrint-v1.4.4-win-x64.exe")]
    [InlineData("v1.4.4", null)]
    [InlineData("", "SHA256SUMS.txt")]
    [InlineData("v1.4.4", " ")]
    public void GiteeMirrorUrl_MissingTagOrName_ReturnsNull(string? tag, string? name)
    {
        Assert.Null(UpdateService.GiteeMirrorUrl(tag, name));
    }
}
