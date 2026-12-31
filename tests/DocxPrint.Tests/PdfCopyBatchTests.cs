using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class PdfCopyBatchTests
{
    [Fact]
    public void SingleCopy_UsesOneBatch()
    {
        var ranges = new[] { PageRange.All };
        Assert.True(PdfXChangeCli.TryBuildArgumentBatches("priPrinter", "a.pdf", 5, ranges, 1,
            out var batches, out var error));
        Assert.Null(error);
        var batch = Assert.Single(batches);
        Assert.Equal(1, batch.Copies);
        Assert.Equal(PdfXChangeCli.BuildArguments("priPrinter", "a.pdf", 5, ranges, 1), batch.Arguments);
    }

    [Fact]
    public void ShortPath_99Copies_StayInOneBatch()
    {
        var ranges = new[] { PageRange.Exact(1, 3) };
        Assert.True(PdfXChangeCli.TryBuildArgumentBatches("priPrinter", "a.pdf", 5, ranges, 99,
            out var batches, out var error));
        Assert.Null(error);
        var batch = Assert.Single(batches);
        Assert.Equal(99, batch.Copies);
        Assert.True(batch.Arguments.Length <= PdfXChangeCli.MaxArgumentsLength);
        Assert.Equal(PdfXChangeCli.BuildArguments("priPrinter", "a.pdf", 5, ranges, 99), batch.Arguments);
    }

    [Fact]
    public void LongPath_999Copies_SplitWithinLimitAndPreserveTotal()
    {
        var ranges = new[] { PageRange.All };
        var path = @"D:\" + new string('a', 1200) + ".pdf";
        Assert.True(PdfXChangeCli.TryBuildArgumentBatches("priPrinter", path, 5, ranges, 999,
            out var batches, out var error));
        Assert.Null(error);
        Assert.True(batches.Count > 1);
        Assert.All(batches, batch =>
        {
            Assert.True(batch.Copies > 0);
            Assert.True(batch.Arguments.Length <= PdfXChangeCli.MaxArgumentsLength);
            Assert.Equal(PdfXChangeCli.BuildArguments("priPrinter", path, 5, ranges, batch.Copies), batch.Arguments);
        });
        Assert.Equal(999, batches.Sum(batch => batch.Copies));
    }

    [Fact]
    public void OversizedSingleCopy_FailsSafelyWithClearError()
    {
        var ranges = new[] { PageRange.All };
        var path = new string('x', PdfXChangeCli.MaxArgumentsLength + 100) + ".pdf";
        Assert.False(PdfXChangeCli.TryBuildArgumentBatches("priPrinter", path, 5, ranges, 1,
            out var batches, out var error));
        Assert.Empty(batches);
        Assert.False(string.IsNullOrWhiteSpace(error));
        Assert.Contains("过长", error);
    }
}
