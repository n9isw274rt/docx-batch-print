namespace DocxPrint;

/// <summary>打开双缓冲的表格：工作台每次勾选/改范围会重建行，默认绘制下容易闪烁、看起来发卡。</summary>
public sealed class BufferedDataGridView : DataGridView
{
    public BufferedDataGridView()
    {
        DoubleBuffered = true;
    }
}
