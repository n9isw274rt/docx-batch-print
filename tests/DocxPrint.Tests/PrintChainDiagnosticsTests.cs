using Xunit;

namespace DocxPrint.Tests;

public class PrintChainDiagnosticsTests
{
    private static PrinterEntry NetworkPrinter(uint status = 0) =>
        new("测试打印机", false) { Port = "192.168.1.50", DriverName = "HP PCLmS", Status = status };

    [Fact]
    public void SpoolerNotRunning_OffersStartServiceAdvice()
    {
        var advice = PrintChainDiagnostics.Advice(NetworkPrinter(), false, 0, null);
        Assert.Contains(advice, line => line.Contains("Print Spooler"));
    }

    [Fact]
    public void OfflineFlagButPortReachable_SuggestsCancelOffline()
    {
        var advice = PrintChainDiagnostics.Advice(NetworkPrinter(0x80), true, 0,
            new ChainNetworkProbe(true, true, true, true));
        Assert.Contains(advice, line => line.Contains("脱机使用打印机"));
    }

    [Fact]
    public void PingReachableButRaw9100Closed_HighlightsPrintChannel()
    {
        var advice = PrintChainDiagnostics.Advice(NetworkPrinter(), true, 0,
            new ChainNetworkProbe(true, false, true, true));
        Assert.Contains(advice, line => line.Contains("RAW 9100") || line.Contains("9100"));
        Assert.Contains(advice, line => line.Contains("打印通道"));
    }

    [Fact]
    public void PortReachableButStaleJob_SuggestsCancelOrPowerCycle()
    {
        var advice = PrintChainDiagnostics.Advice(NetworkPrinter(), true, 2,
            new ChainNetworkProbe(true, true, true, true));
        Assert.Contains(advice, line => line.Contains("取消卡住作业"));
        Assert.Contains(advice, line => line.Contains("断电"));
    }

    [Fact]
    public void AllReachableAndEmptyQueue_ReportsNoObviousLinkProblem()
    {
        var advice = PrintChainDiagnostics.Advice(NetworkPrinter(), true, 0,
            new ChainNetworkProbe(true, true, true, true));
        Assert.Single(advice);
        Assert.Contains("系统链路看起来正常", advice[0]);
    }

    [Fact]
    public void HardwareAlerts_AreSurfaced()
    {
        var advice = PrintChainDiagnostics.Advice(NetworkPrinter(0x8 | 0x10 | 0x2), true, 0, null);
        Assert.Contains(advice, line => line.Contains("卡纸"));
        Assert.Contains(advice, line => line.Contains("缺纸"));
        Assert.Contains(advice, line => line.Contains("错误"));
    }

    [Fact]
    public void VirtualPrinter_DoesNotNetworkProbeAndWarnsAboutPrompt()
    {
        var printer = new PrinterEntry("Microsoft Print to PDF", false) { Port = "PORTPROMPT:", Status = 0 };
        var advice = PrintChainDiagnostics.Advice(printer, true, 1, null);
        Assert.Contains(advice, line => line.Contains("弹窗"));
        Assert.Contains(advice, line => line.Contains("1 个作业"));
        Assert.DoesNotContain(advice, line => line.Contains("IP"));
    }
}
