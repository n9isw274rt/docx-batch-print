using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace DocxPrint;

/// <summary>
/// WPS 表格（KET.Application）直接 PrintOut 的打印机别名。
/// ET 的 ActivePrinter 不接受裸打印机名，必须是 "打印机名 在 NeXX:"；
/// NeXX 来自 HKCU\Software\Microsoft\Windows NT\CurrentVersion\Devices 的值（如 winspool,Ne01:）。
/// </summary>
public static class WpsSpreadsheetPrint
{
    private static readonly Regex PortAlias = new(@"^Ne\d+:$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    /// <summary>
    /// 把日常「页范围」按工作表序号展开为打印作业：每份内按所选工作表升序，整张工作表打印。
    /// 例：3 个工作表、copies=2、pages="1,3" → [1,3,1,3]；留空=全部工作表；越界/非法返回 null + error。
    /// </summary>
    public static IReadOnlyList<int>? BuildWorksheetJobs(int worksheetCount, int copies, string? pages, out string? error)
    {
        error = null;
        if (worksheetCount < 1)
        {
            error = "工作簿没有可打印的工作表。";
            return null;
        }
        if (copies < 1)
        {
            error = "份数必须大于 0。";
            return null;
        }
        var ranges = PrintPlanBuilder.ParsePageRanges(pages, worksheetCount, out error, "工作表");
        if (ranges is null) return null;

        var jobs = new List<int>(copies * worksheetCount);
        for (var copy = 0; copy < copies; copy++)
        {
            foreach (var range in ranges)
            {
                var from = range.Kind == PageRangeKind.All ? 1 : range.From;
                var to = range.Kind == PageRangeKind.All ? worksheetCount : range.To;
                for (var sheet = from; sheet <= to; sheet++) jobs.Add(sheet);
            }
        }
        return jobs;
    }

    public static bool TryGetActivePrinter(string printerName, out string activePrinter, out string? error) =>
        TryGetActivePrinter(printerName, "KET.Application", out activePrinter, out error);

    /// <summary>WPS 表格（ET）要求「打印机名 在 NeXX:」；Microsoft Excel 使用「打印机名 on NeXX:」。</summary>
    public static bool TryGetActivePrinter(string printerName, string? progId, out string activePrinter, out string? error)
    {
        activePrinter = string.Empty;
        error = null;
        if (string.IsNullOrWhiteSpace(printerName))
        {
            error = "打印机名称为空，无法用表格程序直接打印。";
            return false;
        }
        var name = printerName.Trim();
        var alias = FindDeviceAlias(name);
        if (alias is null)
        {
            error = $"无法把表格程序的打印机切换为「{name}」：Windows 没有该打印机的 Ne 端口别名。";
            return false;
        }
        activePrinter = FormatActivePrinter(name, alias, progId);
        return true;
    }

    public static string FormatActivePrinter(string printerName, string alias, string? progId) =>
        (progId ?? string.Empty).Contains("excel", StringComparison.OrdinalIgnoreCase)
            ? $"{printerName} on {alias}"
            : $"{printerName} 在 {alias}";

    /// <summary>从注册表 Devices 值（如 "winspool,Ne01:"）或独立别名解析出 NeXX:。</summary>
    public static string? ParsePortAlias(string? deviceValue)
    {
        if (string.IsNullOrWhiteSpace(deviceValue)) return null;
        var value = deviceValue.Trim();
        var comma = value.LastIndexOf(',');
        var alias = (comma >= 0 ? value[(comma + 1)..] : value).Trim();
        return PortAlias.IsMatch(alias) ? alias : null;
    }

    public static string? FindDeviceAlias(string printerName)
    {
        var views = Environment.Is64BitOperatingSystem
            ? new[] { RegistryView.Registry64, RegistryView.Registry32 }
            : new[] { RegistryView.Default };
        foreach (var view in views)
        {
            foreach (var hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            {
                try
                {
                    using var root = RegistryKey.OpenBaseKey(hive, view);
                    using var devices = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Devices");
                    if (devices is null) continue;
                    foreach (var name in devices.GetValueNames())
                    {
                        if (!name.Equals(printerName, StringComparison.OrdinalIgnoreCase)) continue;
                        var alias = ParsePortAlias(devices.GetValue(name) as string);
                        if (alias is not null) return alias;
                    }
                }
                catch { /* 读注册表失败则尝试下一个根键/视图；找不到时由调用方提示 */ }
            }
        }
        return null;
    }
}
