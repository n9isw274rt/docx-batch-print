using System.Runtime.InteropServices;

namespace DocxPrint;

public sealed class PrinterEntry
{
    public PrinterEntry(string name, bool isDefault)
    {
        Name = name;
        IsDefault = isDefault;
    }

    public string Name { get; }
    public string Port { get; set; } = string.Empty;
    public string DriverName { get; set; } = string.Empty;
    public int LocalJobCount { get; set; }
    public uint Status { get; set; }
    public bool IsDefault { get; }

    public bool IsOffline => (Status & 0x80) != 0 || (Status & 0x1000) != 0;   // OFFLINE / NOT_AVAILABLE
    public bool HasError => (Status & 0x2) != 0;                              // ERROR
    public bool PaperProblem => (Status & 0x40) != 0;                          // PAPER_PROBLEM
    public bool NeedsInteraction => Port.StartsWith("PORTPROMPT", StringComparison.OrdinalIgnoreCase);
    public bool IsPaused => (Status & 0x1) != 0;                               // PAUSED
    public bool IsPaperJam => (Status & 0x8) != 0;                             // PAPER_JAM
    public bool IsPaperOut => (Status & 0x10) != 0;                            // PAPER_OUT
    public bool IsOutputBinFull => (Status & 0x800) != 0;                      // OUTPUT_BIN_FULL
    public bool IsDoorOpen => (Status & 0x400000) != 0;                        // DOOR_OPEN
    public bool IsTonerLow => (Status & 0x20000) != 0 || (Status & 0x40000) != 0; // TONER_LOW / NO_TONER
    public bool NeedsUserIntervention => (Status & 0x100000) != 0;             // USER_INTERVENTION
    public bool IsPrinting => (Status & 0x400) != 0;                           // PRINTING
    public bool IsBusy => (Status & 0x200) != 0 || (Status & 0x4000) != 0 ||
                          (Status & 0x8000) != 0 || (Status & 0x10000) != 0;   // BUSY/PROCESSING/INITIALIZING/WARMUP

    /// <summary>虚拟/文件打印机（priPrinter、Microsoft Print to PDF 等），没有可探测的设备状态。</summary>
    public bool IsVirtual => NeedsInteraction ||
                             Port.StartsWith("priPrinter", StringComparison.OrdinalIgnoreCase);

    /// <summary>把 Windows 打印后台的 PRINTER_INFO_2.Status 位整理成一句用户能看懂的话。</summary>
    public string SpoolerStatusText
    {
        get
        {
            if (IsOffline) return "离线";
            if (IsPaperJam) return "卡纸";
            if (IsPaperOut) return "缺纸";
            if (IsDoorOpen) return "门开";
            if (PaperProblem) return "纸路异常";
            if (HasError) return "错误";
            if (IsPaused) return "暂停";
            if (IsOutputBinFull) return "输出箱满";
            if (NeedsUserIntervention) return "需人工";
            if (IsTonerLow) return "缺粉";
            if (IsPrinting) return "打印中";
            if (IsBusy) return "处理中";
            return "就绪";
        }
    }

    /// <summary>查端口和状态。网络打印机要几百毫秒，所以只在后台线程调。</summary>
    public void RefreshDetails()
    {
        var (status, port, driverName, localJobs) = Spooler.GetInfo(Name);
        Status = status;
        Port = port;
        DriverName = driverName;
        LocalJobCount = localJobs;
    }

    public override string ToString()
    {
        var tail = IsOffline ? "  （离线）" : IsDefault ? "  （默认）" : string.Empty;
        return Name + tail;
    }
}

public sealed record QueuedJob(uint Id, string Document, uint Status, int TotalPages, int PagesPrinted);

/// <summary>
/// 打印后台（spooler）直连。.NET 5+ 已移除 System.Printing，这里直接 P/Invoke winspool,
/// 读队列只要几百微秒，且不依赖 WMI。
/// </summary>
internal static class Spooler
{
    private const uint PRINTER_ENUM_LOCAL = 0x2;
    private const uint PRINTER_ENUM_CONNECTIONS = 0x4;
    private const uint PRINTER_ATTRIBUTE_DEFAULT = 0x4;

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool EnumPrinters(uint flags, string? name, uint level,
        IntPtr buffer, uint cbBuf, out uint pcbNeeded, out uint pcReturned);

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool OpenPrinter(string printerName, out IntPtr hPrinter, IntPtr defaults);

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode, EntryPoint = "OpenPrinterW")]
    private static extern bool OpenPrinterWithAccess(string printerName, out IntPtr hPrinter, ref PRINTER_DEFAULTS defaults);

    [StructLayout(LayoutKind.Sequential)]
    private struct PRINTER_DEFAULTS
    {
        public IntPtr pDatatype;
        public IntPtr pDevMode;
        public uint DesiredAccess;
    }

    private const uint PRINTER_ALL_ACCESS = 0x000F000C;

    [DllImport("winspool.drv", SetLastError = true)]
    private static extern bool ClosePrinter(IntPtr hPrinter);

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool GetPrinter(IntPtr hPrinter, uint level, IntPtr buffer, uint cbBuf, out uint pcbNeeded);

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool EnumJobs(IntPtr hPrinter, uint firstJob, uint numJobs, uint level,
        IntPtr buffer, uint cbBuf, out uint pcbNeeded, out uint pcReturned);

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool SetPrinter(IntPtr hPrinter, uint level, IntPtr pPrinter, uint command);

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool SetJob(IntPtr hPrinter, uint jobId, uint level, IntPtr pJob, uint command);

    private const uint PRINTER_CONTROL_PURGE = 3;
    private const uint JOB_CONTROL_DELETE = 5;

    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool GetDefaultPrinter(System.Text.StringBuilder buffer, ref uint size);

    /// <summary>
    /// 默认打印机只能通过 GetDefaultPrinter 拿：实测 Win10 上 EnumPrinters 返回的
    /// PRINTER_ATTRIBUTE_DEFAULT 位并不置位，靠 Attributes 判断会选错。
    /// </summary>
    public static string GetDefaultPrinterName()
    {
        var buf = new System.Text.StringBuilder(512);
        var size = (uint)buf.Capacity;
        return GetDefaultPrinter(buf, ref size) ? buf.ToString() : string.Empty;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct PRINTER_INFO_4
    {
        public IntPtr pPrinterName;
        public IntPtr pServerName;
        public uint Attributes;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct PRINTER_INFO_2
    {
        public IntPtr pServerName;
        public IntPtr pPrinterName;
        public IntPtr pShareName;
        public IntPtr pPortName;
        public IntPtr pDriverName;
        public IntPtr pComment;
        public IntPtr pLocation;
        public IntPtr pDevMode;
        public IntPtr pSepFile;
        public IntPtr pPrintProcessor;
        public IntPtr pDatatype;
        public IntPtr pParameters;
        public IntPtr pSecurityDescriptor;
        public uint Attributes;
        public uint Priority;
        public uint DefaultPriority;
        public uint StartTime;
        public uint UntilTime;
        public uint Status;
        public uint cJobs;
        public uint AveragePPM;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct JOB_INFO_1
    {
        public int JobId;
        public IntPtr pPrinterName;
        public IntPtr pMachineName;
        public IntPtr pUserName;
        public IntPtr pDocument;
        public IntPtr pDatatype;
        public IntPtr pStatus;
        public uint Status;
        public uint Priority;
        public uint Position;
        public uint TotalPages;
        public uint PagesPrinted;
        [MarshalAs(UnmanagedType.ByValArray, SizeConst = 8)]
        public ushort[] Submitted;
    }

    /// <summary>只枚举名字（快），端口和状态由 PrinterEntry.RefreshDetails 后台补。</summary>
    public static List<PrinterEntry> ListPrinters()
    {
        var result = new List<PrinterEntry>();
        try
        {
            var defaultName = GetDefaultPrinterName();
            const uint flags = PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS;
            EnumPrinters(flags, null, 4, IntPtr.Zero, 0, out var needed, out _);
            if (needed == 0) return result;

            var buf = Marshal.AllocHGlobal((int)needed);
            try
            {
                if (!EnumPrinters(flags, null, 4, buf, needed, out _, out var count)) return result;
                var size = Marshal.SizeOf<PRINTER_INFO_4>();
                for (var i = 0u; i < count; i++)
                {
                    var info = Marshal.PtrToStructure<PRINTER_INFO_4>(IntPtr.Add(buf, (int)(i * size)));
                    var name = Marshal.PtrToStringUni(info.pPrinterName) ?? string.Empty;
                    if (name.Length == 0) continue;

                    var isDefault = name.Equals(defaultName, StringComparison.OrdinalIgnoreCase)
                                    || (info.Attributes & PRINTER_ATTRIBUTE_DEFAULT) != 0;
                    result.Add(new PrinterEntry(name, isDefault));
                }
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        catch { /* 列不出打印机不是致命错误，UI 会提示 */ }
        return result.OrderBy(p => p.Name, StringComparer.CurrentCulture).ToList();
    }

    /// <summary>
    /// 拿打印机状态、端口号、驱动名和本机队列作业数
    /// （端口用于 "打印机名 on Ne00:" 这种老式 ActivePrinter 写法）。
    /// </summary>
    public static (uint Status, string Port, string DriverName, int LocalJobCount) GetInfo(string printerName)
    {
        if (!OpenPrinter(printerName, out var h, IntPtr.Zero)) return (0, string.Empty, string.Empty, 0);
        try
        {
            GetPrinter(h, 2, IntPtr.Zero, 0, out var needed);
            if (needed == 0) return (0, string.Empty, string.Empty, 0);

            var buf = Marshal.AllocHGlobal((int)needed);
            try
            {
                if (!GetPrinter(h, 2, buf, needed, out _)) return (0, string.Empty, string.Empty, 0);
                var info = Marshal.PtrToStructure<PRINTER_INFO_2>(buf);
                return (info.Status,
                    Marshal.PtrToStringUni(info.pPortName) ?? string.Empty,
                    Marshal.PtrToStringUni(info.pDriverName) ?? string.Empty,
                    (int)Math.Min(info.cJobs, (uint)int.MaxValue));
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        finally { ClosePrinter(h); }
    }

    /// <summary>当前打印机队列里的作业。</summary>
    public static List<QueuedJob>? GetJobs(string printerName)
    {
        var list = new List<QueuedJob>();
        if (!OpenPrinter(printerName, out var h, IntPtr.Zero)) return null;
        try
        {
            EnumJobs(h, 0, 255, 1, IntPtr.Zero, 0, out var needed, out _);
            if (needed == 0) return list;

            var buf = Marshal.AllocHGlobal((int)needed);
            try
            {
                if (!EnumJobs(h, 0, 255, 1, buf, needed, out _, out var count)) return null;
                var size = Marshal.SizeOf<JOB_INFO_1>();
                for (var i = 0u; i < count; i++)
                {
                    var j = Marshal.PtrToStructure<JOB_INFO_1>(IntPtr.Add(buf, (int)(i * size)));
                    list.Add(new QueuedJob((uint)j.JobId,
                        Marshal.PtrToStringUni(j.pDocument) ?? string.Empty,
                        j.Status, (int)j.TotalPages, (int)j.PagesPrinted));
                }
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        finally { ClosePrinter(h); }
        return list;
    }

    public static int QueueLength(string printerName) => GetJobs(printerName)?.Count ?? 0;

    /// <summary>
    /// 清空整台打印机的队列。
    /// PURGE 是打印机级操作，需要管理员权限；普通权限下退化为逐个 SetJob(CANCEL)，
    /// 这样自己的作业能清掉，别人的会被拒绝并如实报出来。
    /// </summary>
    public static int PurgeJobs(string printerName, out string? error)
    {
        error = null;
        var jobs = GetJobs(printerName);
        if (jobs is null)
        {
            error = "读取打印队列失败。";
            return 0;
        }
        if (jobs.Count == 0) return 0;          // 空队列不算错误，别弹红字

        // 打印机级 PURGE 需要 PRINTER_ALL_ACCESS；普通句柄只有 USE 权限，必然失败
        var defaults = new PRINTER_DEFAULTS { DesiredAccess = PRINTER_ALL_ACCESS };
        if (OpenPrinterWithAccess(printerName, out var adminHandle, ref defaults))
        {
            try
            {
                if (SetPrinter(adminHandle, 0, IntPtr.Zero, PRINTER_CONTROL_PURGE)) return jobs.Count;
            }
            finally { ClosePrinter(adminHandle); }
        }

        if (!OpenPrinter(printerName, out var h, IntPtr.Zero))
        {
            error = "打不开打印机（可能已离线）。";
            return 0;
        }

        try
        {
            var cancelled = 0;
            var denied = 0;
            foreach (var job in jobs)
            {
                if (SetJob(h, job.Id, 0, IntPtr.Zero, JOB_CONTROL_DELETE)) cancelled++;
                else if (Marshal.GetLastWin32Error() == 5) denied++;
            }

            if (cancelled == 0)
                error = denied > 0
                    ? "拒绝访问：队列里有别的用户的作业，需要以管理员身份运行才能清空。"
                    : "取消作业失败（打印机可能已离线）。";
            else if (cancelled < jobs.Count)
                error = $"只取消了 {cancelled}/{jobs.Count} 个作业，其余需要管理员权限。";

            return cancelled;
        }
        finally { ClosePrinter(h); }
    }
}
