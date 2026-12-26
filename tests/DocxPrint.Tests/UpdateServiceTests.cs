using System.Security.Cryptography;
using System.Text;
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

    private const string AssetName = "DocxPrint-v9.9.9-win-x64.exe";
    private const string SumsUrl = "https://example.invalid/SHA256SUMS.txt";
    private const string UpdateContent = "docxprint update verification sample";

    private static string Sha256Of(string value) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value)));

    private static string CreateSampleFile()
    {
        var path = Path.Combine(Path.GetTempPath(), $"docxprint-update-test-{Guid.NewGuid():N}.bin");
        File.WriteAllText(path, UpdateContent);
        return path;
    }

    private static Task<UpdateVerification> VerifyWithManifest(string path, string manifest, string? assetName = AssetName,
        string? sumsUrl = SumsUrl) =>
        UpdateService.VerifyAsync(path, assetName!, sumsUrl, CancellationToken.None, (_, _) => Task.FromResult(manifest));

    [Fact]
    public async Task VerifyAsync_ValidManifest_IsVerified()
    {
        var path = CreateSampleFile();
        try
        {
            var manifest = $"{Sha256Of("another file")}  other.exe\n{Sha256Of(UpdateContent).ToLowerInvariant()} *{AssetName.ToLowerInvariant()}\n";
            var result = await VerifyWithManifest(path, manifest);

            Assert.True(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Verified, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public async Task VerifyAsync_HashMismatch_IsRejected()
    {
        var path = CreateSampleFile();
        try
        {
            var result = await VerifyWithManifest(path, $"{new string('0', 64)}  {AssetName}\n");

            Assert.False(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Mismatch, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Theory]
    [InlineData("")]
    [InlineData("not a hash line")]
    [InlineData("ABCDEF  OTHER.exe")]
    [InlineData("ABCDEF  DocxPrint-v9.9.9-win-x64.exe.part")]
    public async Task VerifyAsync_MissingOrUnusableEntry_IsRejected(string manifest)
    {
        var path = CreateSampleFile();
        try
        {
            var result = await VerifyWithManifest(path, manifest);

            Assert.False(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Unavailable, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public async Task VerifyAsync_ManifestFetchFailure_IsRejected()
    {
        var path = CreateSampleFile();
        try
        {
            var result = await UpdateService.VerifyAsync(path, AssetName, SumsUrl, CancellationToken.None,
                (_, _) => throw new HttpRequestException("offline"));

            Assert.False(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Unavailable, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public async Task VerifyAsync_CanceledManifestRequest_IsRejected()
    {
        var path = CreateSampleFile();
        try
        {
            var result = await UpdateService.VerifyAsync(path, AssetName, SumsUrl, CancellationToken.None,
                (_, _) => Task.FromCanceled<string>(new CancellationToken(canceled: true)));

            Assert.False(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Unavailable, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public async Task VerifyAsync_CanceledDuringHashing_IsRejected()
    {
        var path = CreateSampleFile();
        try
        {
            using var cts = new CancellationTokenSource();
            cts.Cancel();
            var manifest = $"{Sha256Of(UpdateContent)}  {AssetName}\n";
            var result = await UpdateService.VerifyAsync(path, AssetName, SumsUrl, cts.Token,
                (_, _) => Task.FromResult(manifest));

            Assert.False(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Unavailable, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public async Task VerifyAsync_MissingDownloadedFile_IsRejected()
    {
        var path = Path.Combine(Path.GetTempPath(), $"docxprint-update-missing-{Guid.NewGuid():N}.bin");
        var result = await VerifyWithManifest(path, $"{Sha256Of(UpdateContent)}  {AssetName}\n");

        Assert.False(result.Ok);
        Assert.Equal(UpdateVerificationStatus.Unavailable, result.Status);
    }

    [Theory]
    [InlineData(null, AssetName)]
    [InlineData("", AssetName)]
    [InlineData("http://example.invalid/SHA256SUMS.txt", AssetName)]
    [InlineData(SumsUrl, null)]
    [InlineData(SumsUrl, " ")]
    public async Task VerifyAsync_MissingOrUnsafeManifestLocation_IsRejected(string? sumsUrl, string? assetName)
    {
        var path = CreateSampleFile();
        try
        {
            var result = await VerifyWithManifest(path, $"{Sha256Of(UpdateContent)}  {AssetName}\n", assetName, sumsUrl);

            Assert.False(result.Ok);
            Assert.Equal(UpdateVerificationStatus.Unavailable, result.Status);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void ChecksumUrlForSource_MatchesDownloadSource()
    {
        var info = new UpdateInfo("v9.9.9", new Version(9, 9, 9), "https://example.invalid/release",
            string.Empty, $"https://example.invalid/{AssetName}", AssetName,
            "https://example.invalid/SHA256SUMS.txt", 123);

        Assert.Equal("https://example.invalid/SHA256SUMS.txt", UpdateService.ChecksumUrlForSource(info, usedGitee: false));
        Assert.Equal("https://gitee.com/kjhg345tr/docx-batch-print/releases/download/v9.9.9/SHA256SUMS.txt",
            UpdateService.ChecksumUrlForSource(info, usedGitee: true));
    }
}
