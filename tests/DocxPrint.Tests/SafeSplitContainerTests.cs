using System.Reflection;
using System.Windows.Forms;
using DocxPrint;
using Xunit;

namespace DocxPrint.Tests;

/// <summary>
/// WinForms SplitContainer 在高度小于 Panel2MinSize + SplitterWidth 时，内部 OnLayout 会抛
/// InvalidOperationException（SplitterDistance 越界）。SafeSplitContainer 必须拦住它。
/// </summary>
public class SafeSplitContainerTests
{
    [Fact]
    public void OnLayout_TooSmallForPanels_DoesNotThrow()
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                var split = new SafeSplitContainer
                {
                    Orientation = Orientation.Horizontal,
                    Size = new Size(400, 100),
                    Panel1MinSize = 60,
                    Panel2MinSize = 86,
                    SplitterWidth = 6,
                };

                // 绕过 Panel2MinSize setter，直接构造“高度 100 < 86 + 6”的非法布局前提：
                // 原生 SplitContainer 的 OnLayout 在这个状态下会抛 SplitterDistance 越界。
                var field = typeof(SplitContainer).GetField("_panel2MinSize",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                Assert.NotNull(field);
                field!.SetValue(split, 200);

                var onLayout = typeof(SafeSplitContainer).GetMethod("OnLayout",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                Assert.NotNull(onLayout);
                onLayout!.Invoke(split, new object?[] { new LayoutEventArgs(split, null) });

                split.Dispose();
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(10)), "STA test thread did not finish");
        Assert.Null(failure);
    }
}
