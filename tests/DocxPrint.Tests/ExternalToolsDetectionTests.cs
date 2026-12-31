using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

public class ExternalToolsDetectionTests
{
    [Theory]
    [InlineData("Applications\\wps.exe", null, false, "KWPS.Application")]
    [InlineData("KWPS.Document.12", null, false, "KWPS.Application")]
    [InlineData("Word.Document.12", "C:\\Office\\WINWORD.EXE", false, "Word.Application")]
    [InlineData("Applications\\et.exe", null, true, "KET.Application")]
    [InlineData("Some.Wps.Sheet", null, true, "KET.Application")]
    [InlineData("Excel.Sheet.12", "C:\\Office\\EXCEL.EXE", true, "Excel.Application")]
    public void MapDefaultHandler_MapsWindowsFileAssociationsToSupportedBackends(
        string progId, string? exe, bool spreadsheet, string expected)
    {
        Assert.Equal(expected, ExternalTools.MapDefaultHandler(progId, exe, spreadsheet));
    }

    [Theory]
    [InlineData("MSEdgePDF", "C:\\Program Files\\Edge\\msedge.exe", false)]
    [InlineData("txtfile", "notepad.exe", false)]
    [InlineData("AcroExch.Document.DC", "C:\\Program Files\\Adobe\\Acrobat\\Acrobat.exe", true)]
    public void MapDefaultHandler_IgnoresUnrelatedDefaults(string progId, string? exe, bool spreadsheet)
    {
        Assert.Null(ExternalTools.MapDefaultHandler(progId, exe, spreadsheet));
    }
}
