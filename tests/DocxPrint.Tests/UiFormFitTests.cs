using System.Drawing;
using Xunit;

namespace DocxPrint.Tests;

public class UiFormFitTests
{
    [Theory]
    [InlineData(96, 1040, 640, 1040, 640)]
    [InlineData(120, 1040, 640, 1300, 800)]
    [InlineData(144, 900, 560, 1350, 840)]
    [InlineData(192, 720, 480, 1440, 960)]
    public void Scale_Uses96DpiLogicalBaseline(int dpi, int w, int h, int expectedW, int expectedH)
    {
        Assert.Equal(new Size(expectedW, expectedH), UiFormFit.Scale(new Size(w, h), dpi));
    }

    [Fact]
    public void Scale_InvalidDpiFallsBackTo96()
    {
        Assert.Equal(new Size(900, 560), UiFormFit.Scale(new Size(900, 560), 0));
        Assert.Equal(new Size(900, 560), UiFormFit.Scale(new Size(900, 560), -1));
    }
}
