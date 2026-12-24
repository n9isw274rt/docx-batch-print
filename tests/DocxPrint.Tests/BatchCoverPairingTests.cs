using Xunit;

namespace DocxPrint.Tests;

public class BatchCoverPairingTests
{
    [Fact]
    public void PairMany_MatchesBySharedPrefixEvenWhenInterleaved()
    {
        var paths = new[]
        {
            @"C:\in\项目A-封皮.docx",
            @"C:\in\项目B-报审封面.docx",
            @"C:\in\项目A-内容.docx",
            @"C:\in\项目B-正文.docx",
        };
        var pairs = CoverFilePairer.PairMany(paths, swapped: false, out var error);

        Assert.Null(error);
        Assert.NotNull(pairs);
        Assert.Equal(2, pairs!.Count);
        Assert.Equal(@"C:\in\项目A-封皮.docx", pairs[0].CoverPath);
        Assert.Equal(@"C:\in\项目A-内容.docx", pairs[0].ContentPath);
        Assert.Equal(@"C:\in\项目B-报审封面.docx", pairs[1].CoverPath);
        Assert.Equal(@"C:\in\项目B-正文.docx", pairs[1].ContentPath);
        Assert.Contains("前缀", pairs[0].Basis);
    }

    [Fact]
    public void PairMany_NoKeywords_UsesAdjacentListOrder()
    {
        var paths = new[] { @"C:\a.docx", @"C:\b.docx", @"C:\c.docx", @"C:\d.docx" };
        var pairs = CoverFilePairer.PairMany(paths, swapped: false, out var error);

        Assert.Null(error);
        Assert.NotNull(pairs);
        Assert.Equal(new[] { (@"C:\a.docx", @"C:\b.docx"), (@"C:\c.docx", @"C:\d.docx") },
            pairs!.Select(p => (p.CoverPath, p.ContentPath)).ToArray());
    }

    [Fact]
    public void PairMany_EqualNamedCountsButMismatchedKeys_FallsBackToOrderedRoles()
    {
        var paths = new[]
        {
            @"C:\甲-封皮.docx", @"C:\乙-封皮.docx", @"C:\丙-内容.docx", @"C:\丁-内容.docx",
        };
        var pairs = CoverFilePairer.PairMany(paths, swapped: false, out var error);

        Assert.Null(error);
        Assert.NotNull(pairs);
        Assert.Equal((@"C:\甲-封皮.docx", @"C:\丙-内容.docx"), (pairs![0].CoverPath, pairs[0].ContentPath));
        Assert.Equal((@"C:\乙-封皮.docx", @"C:\丁-内容.docx"), (pairs[1].CoverPath, pairs[1].ContentPath));
        Assert.Equal(2, pairs.Count);
    }

    [Fact]
    public void PairMany_MismatchedOrOddOrDuplicate_AreRejected()
    {
        Assert.Null(CoverFilePairer.PairMany(new[] { @"C:\a-封皮.docx", @"C:\b-封皮.docx", @"C:\c-封皮.docx", @"C:\d-内容.docx" },
            false, out var err1));
        Assert.Contains("无法批量配对", err1);

        Assert.Null(CoverFilePairer.PairMany(new[] { @"C:\a-封皮.docx", @"C:\b-内容.docx", @"C:\c-封皮.docx" },
            false, out var err2));
        Assert.Contains("偶数", err2);

        Assert.Null(CoverFilePairer.PairMany(new[] { @"C:\a.docx", @"C:\A.docx" }, false, out var err3));
        Assert.Contains("重复", err3);
    }

    [Fact]
    public void PairMany_Swapped_ReversesEveryPair()
    {
        var paths = new[] { @"C:\项目A-封皮.docx", @"C:\项目A-内容.docx" };
        var pairs = CoverFilePairer.PairMany(paths, swapped: true, out var error);

        Assert.Null(error);
        var pair = Assert.Single(pairs!);
        Assert.Equal(@"C:\项目A-内容.docx", pair.CoverPath);
        Assert.Equal(@"C:\项目A-封皮.docx", pair.ContentPath);
        Assert.Contains("互换", pair.Basis);
    }
}
