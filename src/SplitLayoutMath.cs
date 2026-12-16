namespace DocxPrint;

/// <summary>
/// 列表 / 日志两行布局的高度计算。替代 WinForms SplitContainer 的 SplitterDistance：
/// 只做普通整数夹取，不依赖任何会抛“SplitterDistance 必须在 ...”的内部属性。
/// </summary>
internal static class SplitLayoutMath
{
    /// <summary>
    /// 把日志区高度夹到 [minLog, available - minList]；wanted &lt;= 0 表示默认一半高度。
    /// 可用空间不足以同时放下列表和日志时返回 false（调用方保持原布局，等尺寸恢复再算）。
    /// </summary>
    public static bool TryClampLogHeight(int available, int wanted, int minLog, int minList, out int height)
    {
        height = 0;
        if (minLog < 0 || minList < 0 || available < minLog + minList) return false;
        var max = available - minList;
        var target = wanted <= 0 ? available / 2 : wanted;
        height = Math.Clamp(target, minLog, max);
        return true;
    }
}
