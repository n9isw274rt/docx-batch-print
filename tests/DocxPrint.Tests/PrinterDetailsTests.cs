using Xunit;

namespace DocxPrint.Tests;

public class PrinterDetailsTests
{
    [Fact]
    public void Parse_ReadsSerialUsageAndRemainingPages()
    {
        const string config =
            "<prdcfgdyn:ProductConfigDyn><dd:MakeAndModel>HP LaserJet Pro MFP M128fn</dd:MakeAndModel>" +
            "<dd:SerialNumber>CNBKLCN81J</dd:SerialNumber><dd:ProductNumber>CZ184A</dd:ProductNumber></prdcfgdyn:ProductConfigDyn>";
        const string usage =
            "<pudyn:ProductUsageDyn><pudyn:PrinterSubunit><dd:TotalImpressions>41849</dd:TotalImpressions>" +
            "<dd:JamEvents>44</dd:JamEvents></pudyn:PrinterSubunit><pudyn:ConsumableSubunit><pudyn:Consumable>" +
            "<dd:TotalImpressions>249</dd:TotalImpressions><dd:EstimatedPagesRemaining>1250</dd:EstimatedPagesRemaining>" +
            "</pudyn:Consumable></pudyn:ConsumableSubunit></pudyn:ProductUsageDyn>";

        var info = HpEwsStatusProbe.Parse(config, usage);

        Assert.NotNull(info);
        Assert.Equal("CNBKLCN81J", info!.Serial);
        Assert.Equal("CZ184A", info.ProductNumber);
        Assert.Equal(41849, info.TotalImpressions);
        Assert.Equal(44, info.JamEvents);
        Assert.Equal(1250, info.EstimatedPagesRemaining);
    }

    [Fact]
    public void Parse_ReturnsNullForEmptyOrNonHpResponses()
    {
        Assert.Null(HpEwsStatusProbe.Parse("", ""));
        Assert.Null(HpEwsStatusProbe.Parse("<html>404</html>", "<html>not found</html>"));
    }
}
