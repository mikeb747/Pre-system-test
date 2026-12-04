using System.Drawing.Drawing2D;

namespace inViaSystemTest;

internal enum ThemeStyle
{
    Current = 0,
    MaterialYou = 1,
    Google2026Gradient = 3
}

internal static class UiTheme
{
    private sealed record Palette(
        Color Canvas,
        Color Surface,
        Color Ink,
        Color MutedInk,
        Color Primary,
        Color PrimarySurface,
        Color PrimaryText,
        Color Border,
        Color GridBorder,
        Color GridHeader,
        Color GridAlternate,
        Color SelectionSurface,
        Color IndicatorSurface,
        Color Success,
        Color SuccessSurface,
        Color ActiveIndicatorSurface,
        Color Error,
        Color ErrorSurface,
        Color HeaderBackground,
        Color HeaderText,
        Color[] HeaderGradient,
        Color ActionGradientEnd,
        bool GradientHeader,
        bool GradientAction);

    private static readonly Palette CurrentPalette = new(
        Color.FromArgb(245, 247, 251),
        Color.White,
        Color.FromArgb(32, 38, 50),
        Color.FromArgb(97, 106, 122),
        Color.FromArgb(66, 133, 244),
        Color.FromArgb(232, 241, 255),
        Color.FromArgb(35, 91, 180),
        Color.FromArgb(220, 226, 236),
        Color.FromArgb(231, 235, 242),
        Color.FromArgb(238, 242, 249),
        Color.FromArgb(249, 250, 253),
        Color.FromArgb(224, 236, 255),
        Color.FromArgb(241, 244, 249),
        Color.FromArgb(29, 112, 57),
        Color.FromArgb(232, 247, 238),
        Color.FromArgb(220, 244, 228),
        Color.FromArgb(190, 48, 40),
        Color.FromArgb(254, 237, 235),
        Color.FromArgb(66, 133, 244),
        Color.White,
        new[]
        {
            Color.FromArgb(66, 133, 244),
            Color.FromArgb(126, 87, 194),
            Color.FromArgb(234, 67, 53),
            Color.FromArgb(251, 188, 5),
            Color.FromArgb(52, 168, 83)
        },
        Color.FromArgb(66, 133, 244),
        true,
        true);

    private static readonly Palette MaterialYouPalette = new(
        Color.FromArgb(243, 240, 247),
        Color.FromArgb(255, 251, 254),
        Color.FromArgb(29, 27, 32),
        Color.FromArgb(73, 69, 79),
        Color.FromArgb(103, 80, 164),
        Color.FromArgb(234, 221, 255),
        Color.FromArgb(56, 30, 114),
        Color.FromArgb(202, 196, 208),
        Color.FromArgb(202, 196, 208),
        Color.FromArgb(235, 230, 240),
        Color.FromArgb(247, 242, 250),
        Color.FromArgb(234, 221, 255),
        Color.FromArgb(241, 236, 246),
        Color.FromArgb(56, 100, 67),
        Color.FromArgb(224, 242, 227),
        Color.FromArgb(208, 231, 211),
        Color.FromArgb(179, 38, 30),
        Color.FromArgb(249, 222, 220),
        Color.FromArgb(234, 221, 255),
        Color.FromArgb(29, 27, 32),
        new[]
        {
            Color.FromArgb(234, 221, 255),
            Color.FromArgb(234, 221, 255),
            Color.FromArgb(234, 221, 255),
            Color.FromArgb(234, 221, 255),
            Color.FromArgb(234, 221, 255)
        },
        Color.FromArgb(103, 80, 164),
        false,
        false);

    private static readonly Palette Google2026Palette = new(
        Color.FromArgb(239, 244, 253),
        Color.FromArgb(250, 252, 255),
        Color.FromArgb(20, 34, 58),
        Color.FromArgb(82, 99, 123),
        Color.FromArgb(73, 98, 246),
        Color.FromArgb(225, 235, 255),
        Color.FromArgb(38, 68, 160),
        Color.FromArgb(202, 216, 240),
        Color.FromArgb(202, 216, 240),
        Color.FromArgb(232, 239, 250),
        Color.FromArgb(245, 248, 254),
        Color.FromArgb(220, 232, 255),
        Color.FromArgb(237, 242, 250),
        Color.FromArgb(23, 107, 69),
        Color.FromArgb(223, 244, 233),
        Color.FromArgb(210, 239, 225),
        Color.FromArgb(179, 38, 30),
        Color.FromArgb(251, 228, 225),
        Color.FromArgb(73, 98, 246),
        Color.White,
        new[]
        {
            Color.FromArgb(73, 98, 246),
            Color.FromArgb(134, 83, 230),
            Color.FromArgb(226, 73, 139),
            Color.FromArgb(245, 139, 66),
            Color.FromArgb(43, 175, 137)
        },
        Color.FromArgb(41, 167, 162),
        true,
        true);

    private static ThemeStyle _style = ThemeStyle.Current;
    private static Palette Current => _style switch
    {
        ThemeStyle.Current => CurrentPalette,
        ThemeStyle.MaterialYou => MaterialYouPalette,
        ThemeStyle.Google2026Gradient => Google2026Palette,
        _ => throw new ArgumentOutOfRangeException(nameof(_style), _style, "Unsupported theme style.")
    };

    public static ThemeStyle Style => _style;
    public static Color Canvas => Current.Canvas;
    public static Color Surface => Current.Surface;
    public static Color Ink => Current.Ink;
    public static Color MutedInk => Current.MutedInk;
    public static Color Blue => Current.Primary;
    public static Color Green => Current.Success;
    public static Color Red => Current.Error;
    public static Color Yellow => Color.FromArgb(251, 188, 5);
    public static Color PrimarySurface => Current.PrimarySurface;
    public static Color PrimaryText => Current.PrimaryText;
    public static Color Border => Current.Border;
    public static Color GridBorder => Current.GridBorder;
    public static Color GridHeader => Current.GridHeader;
    public static Color GridAlternate => Current.GridAlternate;
    public static Color SelectionSurface => Current.SelectionSurface;
    public static Color IndicatorSurface => Current.IndicatorSurface;
    public static Color Success => Current.Success;
    public static Color SuccessSurface => Current.SuccessSurface;
    public static Color ActiveIndicatorSurface => Current.ActiveIndicatorSurface;
    public static Color Error => Current.Error;
    public static Color ErrorSurface => Current.ErrorSurface;
    public static Color HeaderBackground => Current.HeaderBackground;
    public static Color HeaderText => Current.HeaderText;
    public static Color[] HeaderGradient => Current.HeaderGradient;
    public static Color ActionGradientEnd => Current.ActionGradientEnd;
    public static bool GradientHeader => Current.GradientHeader;
    public static bool GradientAction => Current.GradientAction;

    public static void SetStyle(ThemeStyle style)
    {
        if (style is not (ThemeStyle.Current or ThemeStyle.MaterialYou or ThemeStyle.Google2026Gradient))
            throw new ArgumentOutOfRangeException(nameof(style), style, "Unsupported theme style.");
        _style = style;
    }
}

internal sealed class GradientHeaderLabel : Label
{
    public GradientHeaderLabel()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        ForeColor = UiTheme.HeaderText;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        if (ClientSize.Width > 0 && ClientSize.Height > 0)
        {
            if (UiTheme.GradientHeader)
            {
                using var brush = new LinearGradientBrush(ClientRectangle, Color.Black, Color.Black, 0F);
                brush.InterpolationColors = new ColorBlend
                {
                    Colors = UiTheme.HeaderGradient,
                    Positions = new[] { 0F, 0.26F, 0.54F, 0.78F, 1F }
                };
                e.Graphics.FillRectangle(brush, ClientRectangle);
            }
            else
            {
                using var brush = new SolidBrush(UiTheme.HeaderBackground);
                e.Graphics.FillRectangle(brush, ClientRectangle);
            }
        }

        var textBounds = Rectangle.FromLTRB(
            ClientRectangle.Left + Padding.Left,
            ClientRectangle.Top + Padding.Top,
            ClientRectangle.Right - Padding.Right,
            ClientRectangle.Bottom - Padding.Bottom);
        TextRenderer.DrawText(e.Graphics, Text, Font, textBounds, ForeColor,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis |
            TextFormatFlags.NoPadding);
    }
}

internal sealed class GradientActionButton : Button
{
    private bool _hovered;

    public GradientActionButton()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        ForeColor = Color.White;
        Font = new Font("Calibri", 11F, FontStyle.Bold);
        Cursor = Cursors.Hand;
    }

    protected override void OnMouseEnter(EventArgs e)
    {
        _hovered = true;
        Invalidate();
        base.OnMouseEnter(e);
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        _hovered = false;
        Invalidate();
        base.OnMouseLeave(e);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        var bounds = ClientRectangle;
        bounds.Width--;
        bounds.Height--;
        var color = Enabled ? UiTheme.Blue : Color.FromArgb(184, 192, 204);
        using var path = RoundedRectangle(bounds, UiTheme.Style == ThemeStyle.MaterialYou ? 16 : 9);
        if (Enabled && UiTheme.GradientAction)
        {
            using var brush = new LinearGradientBrush(bounds,
                ControlPaint.Light(color, _hovered ? 0.12F : 0.04F),
                ControlPaint.Dark(UiTheme.ActionGradientEnd, 0.04F), LinearGradientMode.Horizontal);
            e.Graphics.FillPath(brush, path);
        }
        else
        {
            using var brush = new SolidBrush(color);
            e.Graphics.FillPath(brush, path);
        }
        TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle,
            Enabled ? ForeColor : Color.FromArgb(242, 244, 247),
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        if (Focused && ShowFocusCues)
            ControlPaint.DrawFocusRectangle(e.Graphics, Rectangle.Inflate(ClientRectangle, -5, -5));
    }

    private static GraphicsPath RoundedRectangle(Rectangle bounds, int radius)
    {
        var diameter = radius * 2;
        var path = new GraphicsPath();
        path.AddArc(bounds.X, bounds.Y, diameter, diameter, 180, 90);
        path.AddArc(bounds.Right - diameter, bounds.Y, diameter, diameter, 270, 90);
        path.AddArc(bounds.Right - diameter, bounds.Bottom - diameter, diameter, diameter, 0, 90);
        path.AddArc(bounds.X, bounds.Bottom - diameter, diameter, diameter, 90, 90);
        path.CloseFigure();
        return path;
    }
}
