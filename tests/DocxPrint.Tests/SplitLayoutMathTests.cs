using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class SplitLayoutMathTests
{
    [Theory]
    [InlineData(300, 102, 86, 60, true, 102)]
    [InlineData(300, 50, 86, 60, true, 86)]
    [InlineData(300, 500, 86, 60, true, 240)]
    [InlineData(300, 0, 86, 60, true, 150)]
    [InlineData(146, 102, 86, 60, true, 86)]
    [InlineData(145, 102, 86, 60, false, 0)]
    [InlineData(0, 102, 86, 60, false, 0)]
    [InlineData(500, 140, 129, 90, true, 140)]
    [InlineData(500, 500, 129, 90, true, 410)]
    public void TryClampLogHeight_ClampsAndRefusesTooSmall(int available, int wanted, int minLog, int minList,
        bool expectedOk, int expectedHeight)
    {
        var ok = SplitLayoutMath.TryClampLogHeight(available, wanted, minLog, minList, out var height);
        Assert.Equal(expectedOk, ok);
        Assert.Equal(expectedHeight, height);
    }

    [Fact]
    public void TryClampLogHeight_NeverReturnsNegative()
    {
        for (var available = -20; available <= 300; available += 7)
            for (var wanted = -500; wanted <= 800; wanted += 13)
            {
                var ok = SplitLayoutMath.TryClampLogHeight(available, wanted, 86, 60, out var height);
                if (ok) Assert.True(height >= 86, $"available={available} wanted={wanted} height={height}");
                else Assert.Equal(0, height);
            }
    }
}
