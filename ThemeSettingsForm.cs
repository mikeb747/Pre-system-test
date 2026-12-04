namespace inViaSystemTest;

internal sealed class ThemeSettingsForm : Form
{
    private readonly Dictionary<ThemeStyle, Panel> _cards = new();
    private readonly Dictionary<ThemeStyle, Label> _selectionMarks = new();

    public ThemeStyle SelectedStyle { get; private set; }

    public ThemeSettingsForm(ThemeStyle selectedStyle)
    {
        SelectedStyle = selectedStyle;
        Text = "Theme & Style Settings";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        ShowInTaskbar = false;
        MaximizeBox = false;
        MinimizeBox = false;
        AutoScaleDimensions = new SizeF(7F, 15F);
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(520, 452);
        BackColor = UiTheme.Canvas;
        ForeColor = UiTheme.Ink;
        Font = new Font("Calibri", 10F);

        var title = new Label
        {
            AutoSize = true,
            Font = new Font("Calibri", 16F, FontStyle.Bold),
            Location = new Point(24, 18),
            Text = "Theme & Style Settings"
        };
        var description = new Label
        {
            ForeColor = UiTheme.MutedInk,
            Location = new Point(24, 52),
            Size = new Size(472, 38),
            Text = "Choose how the application looks. Your choice is saved to config.ini."
        };
        var section = new Label
        {
            AutoSize = true,
            Font = new Font("Calibri", 11F, FontStyle.Bold),
            Location = new Point(24, 100),
            Text = "Theme style"
        };
        var cardsPanel = new FlowLayoutPanel
        {
            Location = new Point(18, 126),
            Size = new Size(484, 258),
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            BackColor = UiTheme.Canvas
        };
        cardsPanel.Controls.Add(CreateStyleCard(
            ThemeStyle.Current,
            "0 - Current",
            "Keep the existing application appearance.",
            Color.FromArgb(66, 133, 244),
            Color.FromArgb(234, 67, 53)));
        cardsPanel.Controls.Add(CreateStyleCard(
            ThemeStyle.MaterialYou,
            "1 - Google Material You",
            "Tonal surfaces with a calm, rounded style.",
            Color.FromArgb(103, 80, 164),
            Color.FromArgb(208, 188, 255)));
        cardsPanel.Controls.Add(CreateStyleCard(
            ThemeStyle.Google2026Gradient,
            "3 - Google 2026 Gradient",
            "Layered surfaces with vivid gradient accents.",
            Color.FromArgb(73, 98, 246),
            Color.FromArgb(43, 175, 137)));

        var reset = new Button
        {
            FlatStyle = FlatStyle.Flat,
            BackColor = UiTheme.Surface,
            ForeColor = UiTheme.Ink,
            Location = new Point(24, 396),
            Size = new Size(142, 36),
            Text = "Reset Defaults"
        };
        reset.FlatAppearance.BorderColor = UiTheme.Border;
        reset.Click += (_, _) => SelectStyle(ThemeStyle.Current);

        var done = new Button
        {
            FlatStyle = FlatStyle.Flat,
            BackColor = UiTheme.Blue,
            ForeColor = Color.White,
            Location = new Point(408, 396),
            Size = new Size(88, 36),
            Text = "Done",
            DialogResult = DialogResult.OK
        };
        done.FlatAppearance.BorderSize = 0;

        Controls.Add(title);
        Controls.Add(description);
        Controls.Add(section);
        Controls.Add(cardsPanel);
        Controls.Add(reset);
        Controls.Add(done);
        AcceptButton = done;

        UpdateSelection();
    }

    private Panel CreateStyleCard(
        ThemeStyle style,
        string title,
        string description,
        Color accent,
        Color secondary)
    {
        var card = new Panel
        {
            BackColor = UiTheme.Surface,
            BorderStyle = BorderStyle.FixedSingle,
            Cursor = Cursors.Hand,
            Margin = new Padding(6),
            Size = new Size(224, 112),
            Tag = style
        };
        var preview = new Panel
        {
            BackColor = UiTheme.GridHeader,
            Location = new Point(10, 9),
            Size = new Size(200, 26)
        };
        preview.Controls.Add(new Panel
        {
            BackColor = accent,
            Location = new Point(8, 7),
            Size = new Size(62, 12)
        });
        preview.Controls.Add(new Panel
        {
            BackColor = secondary,
            Location = new Point(80, 7),
            Size = new Size(42, 12)
        });
        var titleLabel = new Label
        {
            AutoSize = false,
            Font = new Font("Calibri", 10F, FontStyle.Bold),
            Location = new Point(10, 43),
            Size = new Size(196, 20),
            Text = title
        };
        var descriptionLabel = new Label
        {
            ForeColor = UiTheme.MutedInk,
            Location = new Point(10, 65),
            Size = new Size(196, 36),
            Text = description
        };
        var mark = new Label
        {
            AutoSize = true,
            Font = new Font("Segoe UI Symbol", 11F, FontStyle.Bold),
            ForeColor = UiTheme.Blue,
            Location = new Point(195, 43),
            Text = "✓",
            Visible = false
        };

        card.Controls.Add(preview);
        card.Controls.Add(titleLabel);
        card.Controls.Add(descriptionLabel);
        card.Controls.Add(mark);
        _cards.Add(style, card);
        _selectionMarks.Add(style, mark);

        EventHandler select = (_, _) => SelectStyle(style);
        WireCardClick(card, select);
        return card;
    }

    private static void WireCardClick(Control control, EventHandler handler)
    {
        control.Click += handler;
        foreach (Control child in control.Controls)
            WireCardClick(child, handler);
    }

    private void SelectStyle(ThemeStyle style)
    {
        SelectedStyle = style;
        UpdateSelection();
    }

    private void UpdateSelection()
    {
        foreach (var (style, card) in _cards)
        {
            var selected = style == SelectedStyle;
            card.BackColor = selected ? UiTheme.PrimarySurface : UiTheme.Surface;
            _selectionMarks[style].Visible = selected;
        }
    }
}
