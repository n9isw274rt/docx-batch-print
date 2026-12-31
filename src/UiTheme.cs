using System.Drawing.Drawing2D;

namespace DocxPrint;

public enum UiButtonKind
{
    Primary,
    Secondary,
    Danger,
}

/// <summary>
/// 轻量原生视觉规则：只统一颜色、层级和按钮状态，不引入 WebView 或新的绘制框架。
/// 主色只给最关键动作；所有颜色保持足够对比度，禁用态明显弱化。
/// </summary>
public static class UiTheme
{
    public static readonly Color Canvas = Color.FromArgb(244, 246, 249);
    public static readonly Color Surface = Color.White;
    public static readonly Color SurfaceAlt = Color.FromArgb(248, 250, 252);
    public static readonly Color Border = Color.FromArgb(221, 227, 234);
    public static readonly Color Divider = Color.FromArgb(226, 232, 240);

    public static readonly Color TextPrimary = Color.FromArgb(31, 41, 55);
    public static readonly Color TextSecondary = Color.FromArgb(100, 116, 139);
    public static readonly Color TextMuted = Color.FromArgb(148, 163, 184);

    public static readonly Color Accent = Color.FromArgb(37, 99, 235);
    public static readonly Color AccentHover = Color.FromArgb(29, 78, 216);
    public static readonly Color AccentPressed = Color.FromArgb(30, 64, 175);
    public static readonly Color AccentSoft = Color.FromArgb(234, 241, 255);

    public static readonly Color Success = Color.FromArgb(21, 128, 61);
    public static readonly Color SuccessSoft = Color.FromArgb(234, 247, 238);
    public static readonly Color Warning = Color.FromArgb(180, 83, 9);
    public static readonly Color WarningSoft = Color.FromArgb(255, 244, 229);
    public static readonly Color Danger = Color.FromArgb(185, 28, 28);
    public static readonly Color DangerSoft = Color.FromArgb(253, 236, 236);

    public static readonly Color DisabledBack = Color.FromArgb(230, 235, 241);
    public static readonly Color DisabledBorder = Color.FromArgb(226, 232, 240);
    public static readonly Color DisabledText = Color.FromArgb(148, 163, 184);

    public static void StyleButton(Button button, UiButtonKind kind = UiButtonKind.Secondary)
    {
        button.FlatStyle = FlatStyle.Flat;
        button.UseVisualStyleBackColor = false;
        button.Cursor = Cursors.Hand;
        button.FlatAppearance.BorderSize = 1;
        ApplyButtonColors(button, kind);
        button.EnabledChanged += (_, _) => ApplyButtonColors(button, kind);
    }

    /// <summary>给已构建完成的对话框统一按钮层级：AcceptButton 为主按钮，其余为次按钮；不重复套用已样式化按钮。</summary>
    public static void PolishDialogButtons(Form form)
    {
        foreach (var button in Enumerate(form).OfType<Button>())
        {
            if (button.FlatStyle == FlatStyle.Flat && !button.UseVisualStyleBackColor) continue;
            var kind = ReferenceEquals(form.AcceptButton, button) ? UiButtonKind.Primary : UiButtonKind.Secondary;
            StyleButton(button, kind);
        }
    }

    private static IEnumerable<Control> Enumerate(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (var nested in Enumerate(child)) yield return nested;
        }
    }

    private static void ApplyButtonColors(Button button, UiButtonKind kind)
    {
        if (!button.Enabled)
        {
            button.BackColor = DisabledBack;
            button.ForeColor = DisabledText;
            button.FlatAppearance.BorderColor = DisabledBorder;
            button.FlatAppearance.MouseOverBackColor = DisabledBack;
            button.FlatAppearance.MouseDownBackColor = DisabledBack;
            return;
        }

        switch (kind)
        {
            case UiButtonKind.Primary:
                button.BackColor = Accent;
                button.ForeColor = Color.White;
                button.FlatAppearance.BorderColor = Accent;
                button.FlatAppearance.MouseOverBackColor = AccentHover;
                button.FlatAppearance.MouseDownBackColor = AccentPressed;
                break;
            case UiButtonKind.Danger:
                button.BackColor = Surface;
                button.ForeColor = Danger;
                button.FlatAppearance.BorderColor = Color.FromArgb(240, 190, 190);
                button.FlatAppearance.MouseOverBackColor = DangerSoft;
                button.FlatAppearance.MouseDownBackColor = Color.FromArgb(250, 219, 219);
                break;
            default:
                button.BackColor = Surface;
                button.ForeColor = TextPrimary;
                button.FlatAppearance.BorderColor = Border;
                button.FlatAppearance.MouseOverBackColor = Color.FromArgb(241, 245, 249);
                button.FlatAppearance.MouseDownBackColor = Color.FromArgb(226, 232, 240);
                break;
        }
    }

    public static void StyleLink(LinkLabel link)
    {
        link.LinkBehavior = LinkBehavior.HoverUnderline;
        link.LinkColor = Accent;
        link.ActiveLinkColor = AccentPressed;
        link.VisitedLinkColor = Accent;
    }

    public static int Scale(Control control, int logicalPixels) =>
        (int)Math.Round(logicalPixels * control.DeviceDpi / 96.0);

    public static GraphicsPath RoundRect(Rectangle bounds, int radius)
    {
        var path = new GraphicsPath();
        var d = Math.Max(1, Math.Min(radius * 2, Math.Min(bounds.Width, bounds.Height)));
        path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
        path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
        path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
        path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }
}
