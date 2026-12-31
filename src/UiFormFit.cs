namespace DocxPrint;

/// <summary>
/// 子窗口的 DPI 缩放与屏幕适配。WinForms 在运行时创建的 Form 若只设置 AutoScaleMode=Font
/// 而没有设计器生成的 AutoScaleDimensions，会把创建时的字体当作基准，启动即高缩放时整窗不放大；
/// 这里统一以 96 DPI 为基准做 Dpi 自动缩放，并在加载/跨屏时把最小尺寸和窗口夹回可用工作区。
/// </summary>
internal static class UiFormFit
{
    public static void Configure(Form form, Size clientSize, Size? minimumSize = null)
    {
        form.AutoScaleDimensions = new SizeF(96F, 96F);
        form.AutoScaleMode = AutoScaleMode.Dpi;
        form.ClientSize = clientSize;
        if (minimumSize is { } min) form.MinimumSize = min;
        form.Load += (_, _) => Fit(form, minimumSize);
        form.DpiChanged += (_, _) =>
        {
            // WM_DPICHANGED 尚未处理完（建议矩形/控件缩放还没落地），延后到本次消息之后再归一最小尺寸。
            if (form.IsDisposed || !form.IsHandleCreated) return;
            try { form.BeginInvoke(new Action(() => Fit(form, minimumSize))); }
            catch (InvalidOperationException) { }
        };
        form.Shown += (_, _) => ClampToWorkingArea(form);
    }

    internal static Size Scale(Size logical, int dpi)
    {
        if (dpi <= 0) dpi = 96;
        return new Size(
            Math.Max(1, (int)Math.Round(logical.Width * dpi / 96.0)),
            Math.Max(1, (int)Math.Round(logical.Height * dpi / 96.0)));
    }

    private static void Fit(Form form, Size? logicalMinimum)
    {
        if (form.IsDisposed) return;
        var reference = form.Owner is { IsDisposed: false } owner ? owner : form;
        var screen = Screen.FromControl(reference);
        var work = screen.WorkingArea;

        var min = Size.Empty;
        if (logicalMinimum is { } logical)
        {
            var scaled = Scale(logical, form.DeviceDpi);
            min = new Size(Math.Min(scaled.Width, work.Width), Math.Min(scaled.Height, work.Height));
            if (form.MinimumSize != min) form.MinimumSize = min;
        }

        if (form.WindowState != FormWindowState.Normal) return;
        var width = Math.Min(Math.Max(form.Width, min.Width), work.Width);
        var height = Math.Min(Math.Max(form.Height, min.Height), work.Height);
        if (width != form.Width || height != form.Height)
            form.Size = new Size(width, height);
    }

    private static void ClampToWorkingArea(Form form)
    {
        if (form.IsDisposed || form.WindowState != FormWindowState.Normal) return;
        var work = Screen.FromControl(form).WorkingArea;
        var bounds = form.Bounds;
        var width = Math.Min(bounds.Width, work.Width);
        var height = Math.Min(bounds.Height, work.Height);
        var x = Math.Clamp(bounds.X, work.Left, work.Right - width);
        var y = Math.Clamp(bounds.Y, work.Top, work.Bottom - height);
        var fitted = new Rectangle(x, y, width, height);
        if (fitted != bounds) form.Bounds = fitted;
    }
}
