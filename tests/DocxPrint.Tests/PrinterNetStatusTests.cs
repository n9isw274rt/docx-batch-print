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
    public void Compose_IppAcceptingFalseButValidateJobAccepted_IsPrintableWithNote()
    {
        var ipp = Ipp(3) with { AcceptingJobs = false, ValidateJob = IppValidateJobOutcome.Accepted };
        var s = PrinterStatusComposer.Compose("HP LaserJet Pro MFP M128fn", "就绪", false, false, true,
            new PjlStatus(true, "就绪", "10001", 10001), ipp, Snmp());

        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Contains("Validate-Job 复核成功", s.ReadinessTip);
        Assert.Contains("固件误报", s.ReadinessTip);
        Assert.Contains("Validate-Job 成功", s.Tooltip);
        Assert.Contains("按固件误报处理", s.Tooltip);
    }

    [Fact]
    public void Compose_IppAcceptingFalseAndValidateJobRejected_IsCannotPrint()
    {
        var ipp = Ipp(3) with { AcceptingJobs = false, ValidateJob = IppValidateJobOutcome.Rejected };
        var s = PrinterStatusComposer.Compose("HP LaserJet Pro MFP M128fn", "就绪", false, false, true,
            new PjlStatus(true, "就绪", "10001", 10001), ipp, Snmp());

        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Contains("Validate-Job 被拒", s.ReadinessTip);
        Assert.Contains("Validate-Job 被拒", s.Tooltip);
    }

    [Theory]
    [InlineData(IppValidateJobOutcome.Inconclusive)]
    [InlineData(IppValidateJobOutcome.NotChecked)]
    public void Compose_IppAcceptingFalseWithoutAcceptedValidation_IsUnknown(IppValidateJobOutcome outcome)
    {
        var ipp = Ipp(3) with { AcceptingJobs = false, ValidateJob = outcome };
        var s = PrinterStatusComposer.Compose("HP LaserJet Pro MFP M128fn", "就绪", false, false, true,
            new PjlStatus(true, "就绪", "10001", 10001), ipp, Snmp());

        Assert.Equal("● 未知", s.ReadinessText);
        Assert.Equal(0, s.ReadinessLevel);
        Assert.Contains("未能复核", s.ReadinessTip);
    }

    [Fact]
    public void Compose_IncludesDriverPortQueueAndHpEwsDetails()
    {
        var entry = new PrinterEntry("HP LaserJet Pro MFP M127-M128 PCLmS", false)
        {
            DriverName = "HP LaserJet Pro MFP M127-M128 PCLmS",
            Port = "192.168.2.36",
            LocalJobCount = 0,
        };
        var ipp = Ipp(3) with
        {
            AcceptingJobs = true,
            QueuedJobs = 0,
            Model = "HP LaserJet Pro MFP M128fn",
            DeviceId = "MFG:Hewlett-Packard;FWVER:20160926;",
            PagesPerMinute = 21,
            ColorSupported = false,
            IppVersions = new[] { "1.0", "1.1", "2.0" },
            DocumentFormats = new[] { "image/urf", "application/PCLm", "application/octet-stream", "image/jpeg" },
            SidesSupported = new[] { "one-sided" },
            UriSecurity = new[] { "none" },
        };
        var snmp = new SnmpStatusInfo(new[] { Toner }, Array.Empty<SnmpTray>(), Array.Empty<SnmpAlert>(),
            "HP ETHERNET MULTI-ENVIRONMENT", "", 0);
        var ews = new HpEwsInfo("CNBKLCN81J", "CZ184A", 41849, 44, 1250);

        var s = PrinterStatusComposer.Compose("HP LaserJet Pro MFP M127-M128 PCLmS", "就绪", false, false, true,
            null, ipp, snmp, entry, ews, "http://192.168.2.36/");

        Assert.Equal("HP LaserJet Pro MFP M128fn", s.Model);
        Assert.Equal("http://192.168.2.36/", s.WebUrl);
        Assert.Contains("设备型号：HP LaserJet Pro MFP M128fn（序列号 CNBKLCN81J）", s.Tooltip);
        Assert.Contains("产品号：CZ184A", s.Tooltip);
        Assert.Contains("固件：2016-09-26", s.Tooltip);
        Assert.Contains("驱动：HP LaserJet Pro MFP M127-M128 PCLmS", s.Tooltip);
        Assert.Contains("端口：192.168.2.36", s.Tooltip);
        Assert.Contains("本地队列：0 个作业", s.Tooltip);
        Assert.Contains("能力：黑白；仅单面；21 页/分钟；IPP 1.0/1.1/2.0；格式 URF/PCLm/自动检测/JPEG；无 IPPS/TLS", s.Tooltip);
        Assert.Contains("累计印量：41849 页", s.Tooltip);
        Assert.Contains("卡纸事件：44 次", s.Tooltip);
        Assert.Contains("碳粉预计剩余：约 1250 页", s.Tooltip);
        Assert.Contains("HP 网页数据（只读）", s.Tooltip);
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
    public void Compose_TonerZeroWithIppLowWarning_StaysPrintableWithWarning()
    {
        var tonerZero = new SnmpSupply("CC388A", 3, 19, 0, 100);
        var snmp = new SnmpStatusInfo(new[] { tonerZero }, Array.Empty<SnmpTray>(), Array.Empty<SnmpAlert>(),
            "HP LaserJet Pro MFP M128fn", "", 0);
        var s = PrinterStatusComposer.Compose("HP LaserJet Pro MFP M127-M128 PCLmS", "就绪", false, false, true,
            new PjlStatus(true, "就绪", "10001", null), Ipp(3, "toner-low-warning"), snmp);

        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Equal("就绪", s.ShortText);
        Assert.Equal("碳粉 0%", s.SuppliesText);
        Assert.Equal(3, s.SuppliesLevel); // 耗材位仍用红色提醒，但不再判整机不可打印
        Assert.Equal("耗材不足；碳粉已用尽（仍可试打）", s.AlertsText);
        Assert.Equal(2, s.AlertLevel);
        Assert.Contains("当前可打印", s.ReadinessTip);
        Assert.Contains("碳粉已用尽（仍可试打）", s.ReadinessTip);
        Assert.DoesNotContain("不可打印", s.ReadinessTip);
        Assert.Contains("碳粉：0%", s.Tooltip);
    }

    [Theory]
    [InlineData("CC388A", 3, 19, 0, 100, "碳粉")]
    [InlineData("Drum Cartridge", 9, 7, 0, 100, "感光鼓")]
    public void Compose_ZeroSupplyLevel_IsOnlyWarning(string name, int type, int unit, int level, int max, string display)
    {
        var zero = new SnmpSupply(name, type, unit, level, max);
        var snmp = new SnmpStatusInfo(new[] { zero }, Array.Empty<SnmpTray>(), Array.Empty<SnmpAlert>(), "M", "", 0);
        var s = PrinterStatusComposer.Compose("M", "就绪", false, false, false, null, Ipp(3), snmp);

        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Equal("就绪", s.ShortText);
        Assert.Contains(display, s.AlertsText);
        Assert.Contains("仍可试打", s.AlertsText);
        Assert.Equal(2, s.AlertLevel);
        Assert.Contains("当前可打印", s.ReadinessTip);
    }

    [Fact]
    public void Compose_SnmpTonerEmptyCriticalAlert_IsWarningNotBlocker()
    {
        var alert = new SnmpAlert(3, 11, 1, 13, "Black Toner Cartridge is empty.");
        var snmp = new SnmpStatusInfo(new[] { new SnmpSupply("CC388A", 3, 19, 0, 100) },
            Array.Empty<SnmpTray>(), new[] { alert }, "HP LaserJet Pro MFP M128fn", "", 0);
        var s = PrinterStatusComposer.Compose("HP LaserJet Pro MFP M127-M128 PCLmS", "就绪", false, false, false,
            null, Ipp(3), snmp);

        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Equal("就绪", s.ShortText);
        Assert.Equal(2, s.AlertLevel);
        Assert.Contains("碳粉", s.AlertsText);
        Assert.Contains("用尽", s.AlertsText);
        Assert.Contains("【提醒】", s.AlertsTip);
        Assert.DoesNotContain("【严重】", s.AlertsTip);
    }

    [Theory]
    [InlineData("toner-empty")]
    [InlineData("marker-supply-empty")]
    public void Compose_IppSupplyEmptyReason_IsWarningNotBlocker(string reason)
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, false, null, Ipp(3, reason), null);

        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Equal("就绪", s.ShortText);
        Assert.Contains("耗材用尽（仍可试打）", s.AlertsText);
        Assert.Equal(2, s.AlertLevel);
        Assert.Contains("当前可打印", s.ReadinessTip);
    }

    [Fact]
    public void Compose_TonerZeroPlusPaperJam_StillCannotPrint()
    {
        var snmp = new SnmpStatusInfo(new[] { new SnmpSupply("CC388A", 3, 19, 0, 100) },
            Array.Empty<SnmpTray>(), Array.Empty<SnmpAlert>(), "M", "", 0);
        var s = PrinterStatusComposer.Compose("M", "就绪", false, false, false, null,
            Ipp(3, "media-jam", "toner-low-warning"), snmp);

        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Equal("卡纸", s.ShortText);
        Assert.Contains("卡纸", s.ReadinessTip);
        Assert.Equal(3, s.AlertLevel);
        Assert.Contains("碳粉已用尽（仍可试打）", s.AlertsText);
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

    [Theory]
    [InlineData("TONER LOW")]
    [InlineData("墨粉不足")]
    [InlineData("碳粉不足")]
    public void Compose_PjlOnlyTonerPrompt_IsPrintableWithWarning(string display)
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, display, "10001", null), null, null);

        Assert.Equal("缺粉", s.ShortText);
        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Equal("耗材不足（仍可试打）", s.AlertsText);
        Assert.Equal(2, s.AlertLevel);
        Assert.Contains("【提醒】耗材不足（仍可试打）", s.AlertsTip);
        Assert.Contains(display, s.AlertsTip);
        Assert.DoesNotContain("【严重】", s.AlertsTip);
        Assert.Contains("当前可打印", s.ReadinessTip);
        Assert.Contains("耗材不足（仍可试打）", s.ReadinessTip);
        Assert.DoesNotContain("不可打印", s.ReadinessTip);
        Assert.Contains("PJL：缺粉", s.Tooltip);
    }

    [Fact]
    public void Compose_PjlTonerPromptWithoutConfirmedOnline_RemainsUnknown()
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(null, "TONER LOW", "", null), null, null);

        Assert.Equal("● 未知", s.ReadinessText);
        Assert.Equal(0, s.ReadinessLevel);
        Assert.Contains("无法确认", s.ReadinessTip);
        Assert.Equal("耗材不足（仍可试打）", s.AlertsText);
        Assert.Equal(2, s.AlertLevel);
    }

    [Theory]
    [InlineData("卡纸", "卡纸")]
    [InlineData("Paper Jam", "卡纸")]
    [InlineData("门盖打开", "门开")]
    [InlineData("Door Open", "门开")]
    [InlineData("错误", "错误")]
    [InlineData("Paper Problem", "纸路异常")]
    public void Compose_PjlOnlyPanelFault_RemainsCannotPrint(string display, string expectedShort)
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, display, "10001", null), null, null);

        Assert.Equal(expectedShort, s.ShortText);
        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Contains($"设备面板：{expectedShort}", s.ReadinessTip);
    }

    [Fact]
    public void Compose_PjlOffline_IsCannotPrint()
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(false, "就绪", "10002", null), null, null);

        Assert.Equal("离线", s.ShortText);
        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Contains("离线", s.ReadinessTip);
    }

    [Fact]
    public void Compose_PjlOnlyOutOfPaper_RemainsBlocker()
    {
        // 面板“缺纸”分不清单盒空还是主纸盒全空，保持既有阻断行为，不贸然放行。
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, "纸盒 1 缺纸", "10001", null), null, null);

        Assert.Equal("缺纸", s.ShortText);
        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Contains("设备面板：缺纸", s.ReadinessTip);
    }

    [Fact]
    public void Compose_IppPresentWithPjlTonerPrompt_DoesNotChangeIppRules()
    {
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, "TONER LOW", "10001", null), Ipp(3), null);

        Assert.Equal("● 可打印", s.ReadinessText);
        Assert.Equal(1, s.ReadinessLevel);
        Assert.Equal("无", s.AlertsText);
        Assert.Equal(0, s.AlertLevel);
        Assert.Equal("当前可打印。", s.ReadinessTip);
    }

    [Fact]
    public void Compose_PjlTonerPromptWithSnmpJam_StillCannotPrint()
    {
        var jam = new SnmpAlert(3, 13, 1, 8, "Paper jam in the media path.");
        var snmp = new SnmpStatusInfo(new[] { Toner }, new[] { Trays[0] }, new[] { jam }, "M", "", 10);
        var s = PrinterStatusComposer.Compose("HP LaserJet", "就绪", false, false, true,
            new PjlStatus(true, "TONER LOW", "10001", null), null, snmp);

        Assert.Equal("● 不可打印", s.ReadinessText);
        Assert.Equal(2, s.ReadinessLevel);
        Assert.Contains("卡纸", s.ReadinessTip);
        Assert.Equal("纸路卡纸；耗材不足（仍可试打）", s.AlertsText);
        Assert.Equal(3, s.AlertLevel);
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

    [Fact]
    public void IppParser_ReadsCapabilitiesAndMultiValuedAttributes()
    {
        var data = BuildIppResponse(
            (0x23, "printer-state", new byte[] { 0, 0, 0, 3 }),
            (0x22, "printer-is-accepting-jobs", new byte[] { 1 }),
            (0x41, "printer-make-and-model", Encoding.UTF8.GetBytes("HP LaserJet Pro MFP M128fn")),
            (0x41, "printer-device-id", Encoding.UTF8.GetBytes("MFG:Hewlett-Packard;MDL:HP LaserJet Pro MFP M128fn;FWVER:20160926;")),
            (0x44, "ipp-versions-supported", Encoding.UTF8.GetBytes("1.0")),
            (0x44, "", Encoding.UTF8.GetBytes("1.1")),
            (0x44, "", Encoding.UTF8.GetBytes("2.0")),
            (0x49, "document-format-supported", Encoding.UTF8.GetBytes("image/urf")),
            (0x49, "", Encoding.UTF8.GetBytes("application/PCLm")),
            (0x49, "", Encoding.UTF8.GetBytes("image/jpeg")),
            (0x21, "pages-per-minute", new byte[] { 0, 0, 0, 21 }),
            (0x22, "color-supported", new byte[] { 0 }),
            (0x44, "sides-supported", Encoding.UTF8.GetBytes("one-sided")),
            (0x44, "uri-security-supported", Encoding.UTF8.GetBytes("none")));

        var info = IppResponseParser.Parse(data);
        Assert.NotNull(info);
        Assert.Equal(new[] { "1.0", "1.1", "2.0" }, info!.IppVersions);
        Assert.Equal(new[] { "image/urf", "application/PCLm", "image/jpeg" }, info.DocumentFormats);
        Assert.Equal(21, info.PagesPerMinute);
        Assert.False(info.ColorSupported);
        Assert.Equal(new[] { "one-sided" }, info.SidesSupported);
        Assert.Equal(new[] { "none" }, info.UriSecurity);
        Assert.Contains("FWVER:20160926", info.DeviceId);
    }

    [Fact]
    public void IppValidateJobStatus_ParsesAcceptedRejectedAndUnknown()
    {
        Assert.Equal(IppValidateJobOutcome.Accepted,
            IppStatusProbe.ParseValidateJobStatus(new byte[] { 2, 0, 0, 0, 0, 0, 0, 1, 3 }));
        Assert.Equal(IppValidateJobOutcome.Rejected,
            IppStatusProbe.ParseValidateJobStatus(new byte[] { 2, 0, 0x05, 0x06, 0, 0, 0, 1, 3 }));
        Assert.Equal(IppValidateJobOutcome.Inconclusive,
            IppStatusProbe.ParseValidateJobStatus(new byte[] { 2, 0, 0x05, 0x07, 0, 0, 0, 1, 3 }));
        Assert.Equal(IppValidateJobOutcome.Inconclusive, IppStatusProbe.ParseValidateJobStatus(null));
        Assert.Equal(IppValidateJobOutcome.Inconclusive, IppStatusProbe.ParseValidateJobStatus(new byte[] { 2, 0 }));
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
