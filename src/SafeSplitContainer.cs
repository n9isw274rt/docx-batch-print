using System.Runtime.InteropServices;

namespace DocxPrint;

/// <summary>
/// WinForms 的 SplitContainer 在可用高度（或宽度）小于 Panel2MinSize + SplitterWidth 时，
/// 内部 ResizeSplitContainer/ApplySplitterDistance 仍会设置 SplitterDistance，抛
/// InvalidOperationException("SplitterDistance 必须在 ... 之间")；GDI+ 重绘失败则抛
/// ExternalException。异常从 OnLayout 冒出会直接到全局错误框。
/// 这里在尺寸不够时跳过内部重排，并兜住布局/键盘移动中的这几类已知异常，避免整个程序弹错。
/// 正常尺寸下的布局、拖动分隔条、保存/恢复高度不受影响。
/// </summary>
internal sealed class SafeSplitContainer : SplitContainer
{
    protected override void OnLayout(LayoutEventArgs e)
    {
        // SplitterDistance 允许范围要求容器在分割方向上至少 Panel2MinSize + SplitterWidth；
        // 更小时 WinForms 内部会抛异常（最小化/切显示器/极端缩小时可能出现）。
        var extent = Orientation == Orientation.Vertical ? Width : Height;
        if (extent < Panel2MinSize + SplitterWidth) return;

        try
        {
            base.OnLayout(e);
        }
        catch (InvalidOperationException) { ResumePanels(); }
        catch (ArgumentException) { ResumePanels(); }
        catch (ExternalException) { ResumePanels(); }
    }

    protected override void OnKeyUp(KeyEventArgs e)
    {
        try
        {
            base.OnKeyUp(e);
        }
        catch (InvalidOperationException) { }
        catch (ArgumentException) { }
        catch (ExternalException) { }
    }

    private void ResumePanels()
    {
        // ResizeSplitContainer 抛异常时会跳过末尾的 ResumeLayout；这里补上，避免面板一直挂起。
        try { Panel1.ResumeLayout(false); } catch { }
        try { Panel2.ResumeLayout(false); } catch { }
    }
}
