using Xunit;

namespace DocxPrint.Tests;

public class PrinterStatusTests
{
    [Fact]
    public void PjlParser_ReadsHpStatusAndPageCount()
    {
        const string raw = "@PJL INFO STATUS\r\n\r\nCODE=10001\r\n\r\nDISPLAY=\"就绪\"\r\n\r\nONLINE=TRUE\r\n\f" +
                           "@PJL INFO PAGECOUNT\r\n\r\n53514\r\n\f";
        var s = PjlStatusParser.Parse(raw);

        Assert.True(s.Online);
        Assert.Equal("就绪", s.Display);
        Assert.Equal("10001", s.Code);
        Assert.Equal(53514, s.PageCount);
        Assert.Equal("就绪", PjlStatusParser.ShortLabel(s));
    }

    [Fact]
    public void PjlParser_InfersOnlineFromCodeOnlyResponse()
    {
        // M128fn 只回 CODE=10001，没有 ONLINE=/DISPLAY=。
        const string raw = "@PJL INFO STATUS\r\nCODE=10001\r\n@PJL INFO PAGECOUNT\r\n53514\r\n";
        var s = PjlStatusParser.Parse(raw);

        Assert.True(s.Online);
        Assert.Equal("10001", s.Code);
        Assert.Equal(53514, s.PageCount);
        Assert.Equal("就绪", PjlStatusParser.ShortLabel(s));
    }

    [Theory]
    [InlineData("10001", true, "就绪")]
    [InlineData("10002", false, "离线")]
    [InlineData("10003", null, "预热")]
    public void PjlShortLabel_MapsCodeOnlyStatuses(string code, bool? online, string expected)
    {
        var s = new PjlStatus(online, "", code, null);
        Assert.Equal(expected, PjlStatusParser.ShortLabel(s));
    }

    [Theory]
    [InlineData("正在打印", "正在打印")]
    [InlineData("纸盒 1 缺纸", "缺纸")]
    [InlineData("卡纸", "卡纸")]
    [InlineData("前门打开", "门开")]
    [InlineData("墨粉不足", "缺粉")]
    [InlineData("Ready", "就绪")]
    [InlineData("Printing", "正在打印")]
    [InlineData("Paper Jam", "卡纸")]
    public void PjlShortLabel_MapsCommonPanelMessages(string display, string expected)
    {
        var s = new PjlStatus(true, display, "1", null);
        Assert.Equal(expected, PjlStatusParser.ShortLabel(s));
    }

    [Fact]
    public void PjlShortLabel_OfflineAndUnknown()
    {
        Assert.Equal("离线", PjlStatusParser.ShortLabel(new PjlStatus(false, "就绪", "1", null)));
        Assert.Equal("在线", PjlStatusParser.ShortLabel(new PjlStatus(true, "", "", null)));
        Assert.Equal("未知", PjlStatusParser.ShortLabel(new PjlStatus(null, "", "", null)));
        Assert.Equal("请更换硒鼓", PjlStatusParser.ShortLabel(new PjlStatus(true, "请更换硒鼓", "", null)));
    }

    [Theory]
    [InlineData("TONER LOW", "缺粉")]
    [InlineData("碳粉不足 卡纸", "卡纸")]
    public void PjlShortLabel_KeepsTonerClassificationAndFaultPrecedence(string display, string expected)
    {
        Assert.Equal(expected, PjlStatusParser.ShortLabel(new PjlStatus(true, display, "1", null)));
    }

    [Fact]
    public void SpoolerStatusText_PrioritizesProblemFlags()
    {
        var p = new PrinterEntry("test", false);
        p.Status = 0;
        Assert.Equal("就绪", p.SpoolerStatusText);

        p.Status = 0x80;                 // OFFLINE
        Assert.Equal("离线", p.SpoolerStatusText);

        p.Status = 0x8 | 0x2;            // PAPER_JAM + ERROR
        Assert.Equal("卡纸", p.SpoolerStatusText);

        p.Status = 0x10;                 // PAPER_OUT
        Assert.Equal("缺纸", p.SpoolerStatusText);

        p.Status = 0x400000;             // DOOR_OPEN
        Assert.Equal("门开", p.SpoolerStatusText);

        p.Status = 0x1;                  // PAUSED
        Assert.Equal("暂停", p.SpoolerStatusText);

        p.Status = 0x400;                // PRINTING
        Assert.Equal("打印中", p.SpoolerStatusText);

        p.Status = 0x200;                // BUSY
        Assert.Equal("处理中", p.SpoolerStatusText);
    }

    [Fact]
    public void TryResolvePjlHost_RejectsVirtualPorts()
    {
        Assert.False(PrinterStatusProbe.TryResolvePjlHost("priPrinter:", out _));
        Assert.False(PrinterStatusProbe.TryResolvePjlHost("PORTPROMPT:", out _));
        Assert.False(PrinterStatusProbe.TryResolvePjlHost("WSD-1234", out _));
        Assert.True(PrinterStatusProbe.TryResolvePjlHost("192.168.2.19", out var host));
        Assert.Equal("192.168.2.19", host);
    }

    [Fact]
    public void TryResolvePjlHost_ResolvesHpPortAlias()
    {
        Assert.True(PrinterStatusProbe.TryResolvePjlHost("IP_192.168.2.36", out var host));
        Assert.Equal("192.168.2.36", host);
    }
}
