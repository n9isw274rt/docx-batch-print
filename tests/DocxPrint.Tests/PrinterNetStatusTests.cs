using System.Text;
using Xunit;

namespace DocxPrint.Tests;

public class PrinterNetStatusTests
{
    private static readonly SnmpSupply Toner = new("Toner Cartridge;SN805FD51D3B070000", 3, 7, 17100, 30000);
    private static readonly SnmpSupply Drum = new("Drum Cartridge;SN802456873B070000", 9, 7, 62898, 95300);
    private static readonly SnmpTray[] Trays =
    {
        new("Tray 1", "iso-a4-white", "Plain Reloaded", 375, 500, 0, 3),
        new("Tray 2", "iso-a3-white", "Plain", 375, 500, 0, 3),
        new("Tray 3", "iso-a4-white", "Plain", 430, 860, 0, 3),
        new("Tray 4", "iso-a4-white", "Plain", 0, 860, 17, 3),
        new("Bypass Tray", "iso-a3-white", "Plain", 0, 90, 0, 5),
    };
    private static readonly SnmpAlert Tray4Empty = new(5, 8, 4, 13,
        "074-451 Tray 4 is out of paper. Add paper to Tray 4. Printing is degraded; All other Apps are unaffected.");

    private static SnmpStatusInfo Snmp(IReadOnlyList<SnmpAlert>? alerts = null) =>
        new(new[] { Toner, Drum }, Trays, alerts ?? new[] { Tray4Empty }, "Xerox VersaLink B7035", "5DA491989", 521536);

    private static IppStatusInfo Ipp(int state = 3, params string[] reasons) =>
        new(state, reasons, Array.Empty<string>(), Array.Empty<string>(), true, 0, "Xerox VersaLink B7035");

    private static PjlStatus Pjl(bool? online = true, string display = "", string code = "10023") =>
        new(online, display, code, 521536);

    [Fact]
    public void Compose_XeroxCurrentState_ShowsPaperTraySupplyAndAlert()
    {
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, true,
            Pjl(), Ipp(3, "media-empty-report"), Snmp());

        Assert.Equal("就绪", s.ShortText);
        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Contains("纸盒4 缺纸", s.ReadinessTip);
        Assert.Equal("碳粉 57% · 感光鼓 66%", s.SuppliesText);
        Assert.Equal("1 75% · 2 75% · 3 50% · 4 空 · 旁路 空", s.TraysText);
        Assert.Equal("纸盒4 缺纸", s.AlertsText);
        Assert.Equal(1, s.SuppliesLevel);
        Assert.Equal(2, s.TraysLevel);
        Assert.Equal(2, s.AlertLevel);
        Assert.Contains("Tray 4 is out of paper", s.Tooltip);
        Assert.Contains("Xerox VersaLink B7035", s.Tooltip);
        Assert.Contains("5DA491989", s.Tooltip);
        Assert.Contains("累计页数：521536", s.Tooltip);
        Assert.Contains("SNMP", s.Tooltip);
        Assert.Contains("纸盒4 缺纸", s.AlertsTip);
        Assert.Contains("SN805FD51D3B070000", s.Tooltip);
    }

    [Fact]
    public void Compose_IppAndSnmpWithoutPjl_StillShowsRichStatusAndPages()
    {
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, true,
            null, Ipp(3, "media-empty-report"), Snmp());

        Assert.Equal("就绪", s.ShortText);
        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal("纸盒4 缺纸", s.AlertsText);
        Assert.Contains("IPP：空闲", s.Tooltip);
        Assert.Contains("累计页数：521536", s.Tooltip); // SNMP 的 prtMarkerLifeCount 兜底
        Assert.DoesNotContain("探测方式：IPP + SNMP + PJL", s.Tooltip);
    }

    [Fact]
    public void Compose_IdleWithoutAlerts_IsReady()
    {
        var snmp = new SnmpStatusInfo(new[] { Toner }, new[] { Trays[0] }, Array.Empty<SnmpAlert>(), "M", "", 10);
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, true,
            Pjl(display: ""), Ipp(3), snmp);

        Assert.Equal("就绪", s.ShortText);
        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal("无", s.AlertsText);
        Assert.Equal(0, s.AlertLevel);
        Assert.Equal("碳粉 57%", s.SuppliesText);
    }

    [Fact]
    public void Compose_CriticalJamAlert_TakesPriorityAndIsRed()
    {
        var jam = new SnmpAlert(3, 13, 1, 8, "Paper jam in the media path.");
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, true,
            null, Ipp(3), Snmp(new[] { jam }));

        Assert.Equal("卡纸", s.ShortText);
        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Contains("不可打印", s.ReadinessTip);
        Assert.Equal(3, s.AlertLevel);
        Assert.Contains("【严重】", s.AlertsTip);
        Assert.Contains("卡纸", s.AlertsText);
    }

    [Theory]
    [InlineData(4, "正在打印")]
    [InlineData(5, "已停止")]
    public void Compose_IppStateDrivesProcessingAndStopped(int state, string expected)
    {
        var snmp = new SnmpStatusInfo(new[] { Toner }, Trays, Array.Empty<SnmpAlert>(), "M", "", 10);
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, true, null, Ipp(state), snmp);

        Assert.Equal(expected, s.ShortText);
        Assert.Equal(state == 4 ? "● 可打印" : "● 不可打印", s.ReadinessText);
    }

    [Fact]
    public void Compose_IppPaused_ShowsPaused()
    {
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, false, null, Ipp(5, "paused"), null);
        Assert.Equal("暂停", s.ShortText);
        Assert.Equal("● 不可打印", s.ReadinessText);
    }

    [Fact]
    public void Compose_IppOnlyWithMediaEmpty_FallsBackToIppAlerts()
    {
        var ipp = new IppStatusInfo(3, new[] { "media-empty-report" }, new[] { "subunitEmpty" },
            new[] { "Tray 4 is out of paper." }, true, 0, "Xerox");
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, false, null, ipp, null);

        Assert.Equal("就绪", s.ShortText);
        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal("缺纸", s.AlertsText);
        Assert.Equal(2, s.AlertLevel);
        Assert.Equal("—", s.SuppliesText);
        Assert.Equal("—", s.TraysText);
        Assert.Contains("Tray 4 is out of paper.", s.Tooltip);
    }

    [Fact]
    public void Compose_PjlOnlyHp_KeepsExistingBehaviour()
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, "就绪", "10001", 53514), null, null);

        Assert.Equal("就绪", s.ShortText);
        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal("—", s.SuppliesText);
        Assert.Equal("—", s.TraysText);
        Assert.Equal("—", s.AlertsText);
        Assert.Contains("累计页数：53514", s.Tooltip);
        Assert.Contains("探测方式：PJL（端口 9100）", s.Tooltip);
    }

    [Fact]
    public void Compose_VirtualOfflineAndBackendErrors_Win()
    {
        var v = PrinterStatusComposer.Compose("PDF", "就绪", true, false, false, null, null, null);
        Assert.Equal("虚拟", v.ShortText);
        Assert.Equal("● 虚拟", v.ReadinessText);
        var o = PrinterStatusComposer.Compose("资料室", "离线", false, true, false, null, null, null);
        Assert.Equal("离线", o.ShortText);
        Assert.Equal("● 不可打印", o.ReadinessText);
        var b = PrinterStatusComposer.Compose("资料室", "卡纸", false, false, false, null, Ipp(3), Snmp());
        Assert.Equal("卡纸", b.ShortText);
        Assert.Equal("● 不可打印", b.ReadinessText);
        Assert.Equal("纸盒4 缺纸", b.AlertsText); // 仍显示明细，但主状态沿用后台错误
    }

    [Fact]
    public void Composer_LowSupplyAndEmptyTrayLevels()
    {
        var lowToner = new SnmpSupply("Toner", 3, 7, 300, 30000);
        var lowDrum = new SnmpSupply("Drum", 9, 7, 1200, 90000);
        var snmp = new SnmpStatusInfo(new[] { lowToner, lowDrum },
            new[] { new SnmpTray("Tray 1", "iso-a4-white", "Plain", 40, 500, 0, 3) },
            Array.Empty<SnmpAlert>(), "M", "", 1);
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, false, null, Ipp(3), snmp);

        Assert.Equal("耗材：碳粉 1% · 感光鼓 1%", "耗材：" + s.SuppliesText);
        Assert.Equal(3, s.SuppliesLevel); // 碳粉 ≤5% → 严重
        Assert.Equal(2, s.TraysLevel);    // 纸盒低 → 提醒
        Assert.StartsWith("1 ", s.TraysText);
        Assert.Equal("● 可打印", s.ReadinessText); // 耗材低仍是提醒，不阻断
    }

    [Fact]
    public void Compose_AllMainTraysEmpty_IsCannotPrint()
    {
        var empty = Trays.Select(t => t.IsBypass ? t : t with { Level = 0, Status = 17 }).ToArray();
        var alert = new SnmpAlert(5, 8, 4, 13, "Tray 4 is out of paper.");
        var snmp = new SnmpStatusInfo(new[] { Toner }, empty, new[] { alert }, "Xerox", "", 10);
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, false, null, Ipp(3, "media-empty-report"), snmp);

        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal("缺纸", s.ShortText);
        Assert.Contains("所有主纸盒", s.AlertsText);
        Assert.Equal(3, s.AlertLevel);
    }

    [Fact]
    public void Compose_NoIppAndPjlDisplayJam_IsCannotPrint()
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, "卡纸", "1", null), null, null);
        Assert.Equal("卡纸", s.ShortText);
        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Contains("卡纸", s.ReadinessTip);
    }

    [Fact]
    public void Compose_OnlySnmpWithoutIppOrPjl_RemainsUnknown()
    {
        var snmp = new SnmpStatusInfo(new[] { Toner }, new[] { Trays[0] }, Array.Empty<SnmpAlert>(), "M", "", 10);
        var s = PrinterStatusComposer.Compose("资料室", "就绪", false, false, true, null, null, snmp);
        Assert.Equal("● 未知", s.ReadinessText);
        Assert.Equal("未知", s.ShortText);
    }

    [Fact]
    public void IppParser_ReadsStateReasonsAlertsAndModel()
    {
        var data = BuildIppResponse((0x23, "printer-state", new byte[] { 0, 0, 0, 3 }),
            (0x44, "printer-state-reasons", Encoding.UTF8.GetBytes("media-empty-report")),
            (0x44, "printer-alert", Encoding.UTF8.GetBytes("subunitEmpty")),
            (0x41, "printer-alert-description", Encoding.UTF8.GetBytes("Tray 4 is out of paper.")),
            (0x22, "printer-is-accepting-jobs", new byte[] { 1 }),
            (0x21, "queued-job-count", new byte[] { 0, 0, 0, 2 }),
            (0x41, "printer-make-and-model", Encoding.UTF8.GetBytes("Xerox VersaLink B7035")));

        var info = IppResponseParser.Parse(data);
        Assert.NotNull(info);
        Assert.Equal(3, info!.State);
        Assert.Equal(new[] { "media-empty-report" }, info.Reasons);
        Assert.Equal(new[] { "subunitEmpty" }, info.Alerts);
        Assert.Equal(new[] { "Tray 4 is out of paper." }, info.AlertDescriptions);
        Assert.True(info.AcceptingJobs);
        Assert.Equal(2, info.QueuedJobs);
        Assert.Equal("Xerox VersaLink B7035", info.Model);
    }

    [Fact]
    public void IppParser_RejectsErrorStatusAndGarbage()
    {
        Assert.Null(IppResponseParser.Parse(null));
        Assert.Null(IppResponseParser.Parse(new byte[] { 2, 0, 0, 0x05, 0, 0, 0, 1, 3 }));
        Assert.Null(IppResponseParser.Parse(BuildIppResponse(statusHi: 0x04, (0x23, "printer-state", new byte[] { 0, 0, 0, 3 }))));
    }

    private static byte[] BuildIppResponse(params (byte Tag, string Name, byte[] Value)[] attrs) => BuildIppResponse(statusHi: 0, attrs);

    private static byte[] BuildIppResponse(byte statusHi, params (byte Tag, string Name, byte[] Value)[] attrs)
    {
        var ms = new MemoryStream();
        ms.Write(new byte[] { 2, 0, statusHi, 0, 0, 0, 0, 1 });
        ms.WriteByte(0x01);
        foreach (var (tag, name, value) in attrs)
        {
            var nb = Encoding.UTF8.GetBytes(name);
            ms.WriteByte(tag);
            ms.WriteByte((byte)(nb.Length >> 8)); ms.WriteByte((byte)nb.Length); ms.Write(nb);
            ms.WriteByte((byte)(value.Length >> 8)); ms.WriteByte((byte)value.Length); ms.Write(value);
        }
        ms.WriteByte(0x03);
        return ms.ToArray();
    }
}
