using System.Drawing.Drawing2D;

namespace inViaSystemTest;

internal static class UiTheme
{
    public static readonly Color Canvas = Color.FromArgb(245, 247, 251);
    public static readonly Color Surface = Color.White;
    public static readonly Color Ink = Color.FromArgb(32, 38, 50);
    public static readonly Color MutedInk = Color.FromArgb(97, 106, 122);
    public static readonly Color Blue = Color.FromArgb(66, 133, 244);
    public static readonly Color Green = Color.FromArgb(52, 168, 83);
    public static readonly Color Red = Color.FromArgb(234, 67, 53);
    public static readonly Color Yellow = Color.FromArgb(251, 188, 5);
}

internal sealed class GradientHeaderLabel : Label
{
    private readonly Color[] _colors =
    {
        Color.FromArgb(66, 133, 244),
        Color.FromArgb(126, 87, 194),
        Color.FromArgb(234, 67, 53),
        Color.FromArgb(251, 188, 5),
        Color.FromArgb(52, 168, 83)
    };

    public GradientHeaderLabel()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                 ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        ForeColor = Color.White;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        if (ClientSize.Width > 0 && ClientSize.Height > 0)
        {
            using var brush = new LinearGradientBrush(ClientRectangle, Color.Black, Color.Black, 0F);
            brush.InterpolationColors = new ColorBlend
            {
                Colors = _colors,
                Positions = new[] { 0F, 0.26F, 0.54F, 0.78F, 1F }
            };
            e.Graphics.FillRectangle(brush, ClientRectangle);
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
        using var path = RoundedRectangle(bounds, 9);
        using var brush = new LinearGradientBrush(bounds,
            ControlPaint.Light(color, _hovered ? 0.12F : 0.04F),
            ControlPaint.Dark(color, 0.04F), LinearGradientMode.Horizontal);
        e.Graphics.FillPath(brush, path);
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
