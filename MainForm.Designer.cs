#nullable enable

namespace inViaSystemTest;

public partial class MainForm
{
    private System.ComponentModel.IContainer? components = null;
    private TableLayoutPanel rootLayout = null!;
    private Panel titlePanel = null!;
    private GradientHeaderLabel lblTitle = null!;
    private Button btnSettings = null!;
    private Label lblConnection = null!;
    private ComboBox cboOperator = null!;
    private TextBox txtSerial = null!;
    private Button btnStart = null!;
    private Button btnReadPodule = null!;
    private SplitContainer mainSplit = null!;
    private TableLayoutPanel scanLayout = null!;
    private TextBox txtInstructions = null!;
    private Label lblColumns = null!;
    private DataGridView gridDevices = null!;
    private FlowLayoutPanel actionPanel = null!;
    private GradientActionButton btnTest = null!;
    private Button btnAbsent = null!;
    private Button btnPause = null!;
    private Button btnBack = null!;
    private Button btnYes = null!;
    private Button btnNo = null!;
    private Button btnNext = null!;
    private GroupBox grpInterlock = null!;
    private TableLayoutPanel interlockLayout = null!;
    private Label lblFop1 = null!;
    private Label lblFop2 = null!;
    private Label lblFop3 = null!;
    private Label lblDoor = null!;
    private Label lblClass1 = null!;
    private Label lblExternal = null!;
    private Label lblLaser = null!;
    private Label lblShutter = null!;
    private Label lblChainStatus = null!;
    private TableLayoutPanel footerLayout = null!;
    private GroupBox grpNotes = null!;
    private TextBox txtNotes = null!;
    private FlowLayoutPanel reportPanel = null!;
    private Label lblReportDestination = null!;
    private ComboBox cboDestination = null!;
    private Button btnSaveReport = null!;
    private ProgressBar progressScan = null!;
    private Label lblStatus = null!;
    private System.Windows.Forms.Timer interlockTimer = null!;

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            components?.Dispose();
        base.Dispose(disposing);
    }

    private void InitializeComponent()
    {
        components = new System.ComponentModel.Container();
        rootLayout = new TableLayoutPanel();
        titlePanel = new Panel();
        lblTitle = new GradientHeaderLabel();
        btnSettings = new Button();
        lblConnection = new Label();
        cboOperator = new ComboBox();
        txtSerial = new TextBox();
        btnStart = new Button();
        btnReadPodule = new Button();
        mainSplit = new SplitContainer();
        scanLayout = new TableLayoutPanel();
        txtInstructions = new TextBox();
        lblColumns = new Label();
        gridDevices = new DataGridView();
        actionPanel = new FlowLayoutPanel();
        btnTest = new GradientActionButton();
        btnAbsent = new Button();
        btnPause = new Button();
        btnBack = new Button();
        btnYes = new Button();
        btnNo = new Button();
        btnNext = new Button();
        grpInterlock = new GroupBox();
        interlockLayout = new TableLayoutPanel();
        lblFop1 = CreateChainLabel("FOP1");
        lblFop2 = CreateChainLabel("FOP2");
        lblFop3 = CreateChainLabel("FOP3");
        lblDoor = CreateChainLabel("DOOR");
        lblClass1 = CreateChainLabel("CLASS1");
        lblExternal = CreateChainLabel("EXTINT");
        lblLaser = CreateChainLabel("LASER");
        lblShutter = CreateChainLabel("SHUTTER");
        lblChainStatus = new Label();
        footerLayout = new TableLayoutPanel();
        grpNotes = new GroupBox();
        txtNotes = new TextBox();
        reportPanel = new FlowLayoutPanel();
        lblReportDestination = new Label();
        cboDestination = new ComboBox();
        btnSaveReport = new Button();
        progressScan = new ProgressBar();
        lblStatus = new Label();
        interlockTimer = new System.Windows.Forms.Timer(components);
        rootLayout.SuspendLayout();
        titlePanel.SuspendLayout();
        ((System.ComponentModel.ISupportInitialize)mainSplit).BeginInit();
        mainSplit.Panel1.SuspendLayout();
        mainSplit.Panel2.SuspendLayout();
        mainSplit.SuspendLayout();
        scanLayout.SuspendLayout();
        ((System.ComponentModel.ISupportInitialize)gridDevices).BeginInit();
        actionPanel.SuspendLayout();
        grpInterlock.SuspendLayout();
        interlockLayout.SuspendLayout();
        footerLayout.SuspendLayout();
        grpNotes.SuspendLayout();
        reportPanel.SuspendLayout();
        SuspendLayout();
        //
        // rootLayout
        //
        rootLayout.ColumnCount = 1;
        rootLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        rootLayout.Controls.Add(titlePanel, 0, 0);
        rootLayout.Controls.Add(CreateInputPanel(), 0, 1);
        rootLayout.Controls.Add(mainSplit, 0, 2);
        rootLayout.Controls.Add(footerLayout, 0, 3);
        rootLayout.Dock = DockStyle.Fill;
        rootLayout.RowCount = 4;
        rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));
        rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
        rootLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 156F));
        rootLayout.Padding = new Padding(8);
        //
        // lblTitle
        //
        titlePanel.Controls.Add(lblTitle);
        titlePanel.Controls.Add(btnSettings);
        titlePanel.Dock = DockStyle.Fill;
        lblTitle.Dock = DockStyle.Fill;
        lblTitle.Font = new Font("Calibri", 20F, FontStyle.Bold);
        lblTitle.Padding = new Padding(18, 3, 54, 0);
        lblTitle.Text = "inVia system test";
        lblTitle.TextAlign = ContentAlignment.MiddleLeft;
        btnSettings.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        btnSettings.AccessibleDescription = "Open theme and style settings";
        btnSettings.AccessibleName = "Theme settings";
        btnSettings.FlatStyle = FlatStyle.Flat;
        btnSettings.Font = new Font("Segoe UI Symbol", 16F);
        btnSettings.Location = new Point(936, 4);
        btnSettings.Name = "btnSettings";
        btnSettings.Size = new Size(40, 40);
        btnSettings.TabIndex = 0;
        btnSettings.Text = "⚙";
        btnSettings.UseVisualStyleBackColor = false;
        btnSettings.Enabled = false;
        //
        // mainSplit
        //
        mainSplit.Dock = DockStyle.Fill;
        mainSplit.FixedPanel = FixedPanel.Panel2;
        mainSplit.Location = new Point(11, 117);
        mainSplit.Name = "mainSplit";
        mainSplit.Orientation = Orientation.Vertical;
        mainSplit.Panel1.Controls.Add(scanLayout);
        mainSplit.Panel1MinSize = 550;
        mainSplit.Panel2.Controls.Add(actionPanel);
        mainSplit.Panel2MinSize = 245;
        mainSplit.SplitterDistance = 720;
        //
        // scanLayout
        //
        scanLayout.ColumnCount = 1;
        scanLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        scanLayout.Controls.Add(txtInstructions, 0, 0);
        scanLayout.Controls.Add(lblColumns, 0, 1);
        scanLayout.Controls.Add(gridDevices, 0, 2);
        scanLayout.Dock = DockStyle.Fill;
        scanLayout.RowCount = 3;
        scanLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 32F));
        scanLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
        scanLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 68F));
        scanLayout.Padding = new Padding(0, 0, 8, 0);
        //
        // txtInstructions
        //
        txtInstructions.BackColor = UiTheme.Surface;
        txtInstructions.Dock = DockStyle.Fill;
        txtInstructions.Font = new Font("Calibri", 12F);
        txtInstructions.ForeColor = UiTheme.Ink;
        txtInstructions.Multiline = true;
        txtInstructions.ReadOnly = true;
        txtInstructions.ScrollBars = ScrollBars.Vertical;
        txtInstructions.Text = "Connect the system, enter the operator and six-character serial number, then select Scan / Start Test.";
        //
        // lblColumns
        //
        lblColumns.BackColor = Color.FromArgb(238, 242, 249);
        lblColumns.Dock = DockStyle.Fill;
        lblColumns.Font = new Font("Calibri", 10F, FontStyle.Bold);
        lblColumns.Text = "Status                 Address     Firmware version       Description";
        lblColumns.TextAlign = ContentAlignment.MiddleLeft;
        //
        // gridDevices
        //
        gridDevices.AllowUserToAddRows = false;
        gridDevices.AllowUserToDeleteRows = false;
        gridDevices.AllowUserToResizeRows = false;
        gridDevices.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        gridDevices.BackgroundColor = SystemColors.Window;
        gridDevices.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
        gridDevices.Dock = DockStyle.Fill;
        gridDevices.MultiSelect = false;
        gridDevices.ReadOnly = true;
        gridDevices.RowHeadersVisible = false;
        gridDevices.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        gridDevices.Columns.AddRange(
            new DataGridViewTextBoxColumn { Name = "Status", HeaderText = "Status", FillWeight = 22 },
            new DataGridViewTextBoxColumn { Name = "Address", HeaderText = "Address", FillWeight = 12 },
            new DataGridViewTextBoxColumn { Name = "Firmware", HeaderText = "Firmware ver.", FillWeight = 18 },
            new DataGridViewTextBoxColumn { Name = "Description", HeaderText = "Description", FillWeight = 48 });
        //
        // actionPanel
        //
        actionPanel.Controls.AddRange(new Control[] { btnTest, btnAbsent, btnPause, btnBack, btnYes, btnNo, btnNext, grpInterlock, lblStatus });
        actionPanel.Dock = DockStyle.Fill;
        actionPanel.FlowDirection = FlowDirection.TopDown;
        actionPanel.Padding = new Padding(4);
        actionPanel.WrapContents = false;
        //
        // buttons
        //
        ConfigureActionButton(btnTest, "TEST", 1);
        ConfigureActionButton(btnAbsent, "Toggle absent / untested", 2);
        ConfigureActionButton(btnPause, "Pause", 3);
        ConfigureActionButton(btnBack, "Back / retry", 4);
        ConfigureActionButton(btnYes, "YES", 5);
        ConfigureActionButton(btnNo, "NO", 6);
        ConfigureActionButton(btnNext, "Next", 7);
        btnAbsent.Height = 42;
        btnTest.Enabled = false;
        btnAbsent.Enabled = false;
        btnPause.Enabled = false;
        btnTest.Visible = false;
        btnAbsent.Visible = false;
        btnPause.Visible = false;
        btnBack.Visible = false;
        btnYes.Visible = false;
        btnNo.Visible = false;
        btnNext.Visible = false;
        //
        // grpInterlock
        //
        grpInterlock.Controls.Add(interlockLayout);
        grpInterlock.Font = new Font("Calibri", 10F, FontStyle.Bold);
        grpInterlock.Margin = new Padding(3, 10, 3, 3);
        grpInterlock.Name = "grpInterlock";
        grpInterlock.Size = new Size(230, 155);
        grpInterlock.Text = "Live interlock chain";
        //
        // interlockLayout
        //
        interlockLayout.ColumnCount = 2;
        interlockLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
        interlockLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
        interlockLayout.Controls.Add(lblFop1, 0, 0);
        interlockLayout.Controls.Add(lblFop2, 0, 1);
        interlockLayout.Controls.Add(lblFop3, 0, 2);
        interlockLayout.Controls.Add(lblDoor, 1, 0);
        interlockLayout.Controls.Add(lblClass1, 1, 1);
        interlockLayout.Controls.Add(lblExternal, 1, 2);
        interlockLayout.Controls.Add(lblLaser, 0, 3);
        interlockLayout.Controls.Add(lblShutter, 1, 3);
        interlockLayout.Controls.Add(lblChainStatus, 0, 4);
        interlockLayout.SetColumnSpan(lblChainStatus, 2);
        interlockLayout.Dock = DockStyle.Fill;
        interlockLayout.RowCount = 5;
        interlockLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
        interlockLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
        interlockLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
        interlockLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
        interlockLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24F));
        interlockLayout.Padding = new Padding(8);
        lblChainStatus.Dock = DockStyle.Fill;
        lblChainStatus.Font = new Font("Calibri", 9F);
        lblChainStatus.Text = "Chain status: waiting";
        lblChainStatus.TextAlign = ContentAlignment.MiddleLeft;
        //
        // footerLayout
        //
        footerLayout.ColumnCount = 2;
        footerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 72F));
        footerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 28F));
        footerLayout.Controls.Add(grpNotes, 0, 0);
        footerLayout.Controls.Add(reportPanel, 1, 0);
        footerLayout.Dock = DockStyle.Fill;
        footerLayout.RowCount = 1;
        footerLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
        footerLayout.Padding = new Padding(0, 6, 0, 0);
        //
        // grpNotes
        //
        grpNotes.Controls.Add(txtNotes);
        grpNotes.Dock = DockStyle.Fill;
        grpNotes.Text = "NOTES";
        txtNotes.Dock = DockStyle.Fill;
        txtNotes.Font = new Font("Calibri", 10F);
        txtNotes.Multiline = true;
        txtNotes.ScrollBars = ScrollBars.Vertical;
        //
        // reportPanel
        //
        reportPanel.Controls.Add(lblReportDestination);
        reportPanel.Controls.Add(cboDestination);
        reportPanel.Controls.Add(btnSaveReport);
        reportPanel.Controls.Add(btnReadPodule);
        reportPanel.Controls.Add(progressScan);
        reportPanel.Dock = DockStyle.Fill;
        reportPanel.FlowDirection = FlowDirection.TopDown;
        reportPanel.Padding = new Padding(8, 4, 0, 0);
        reportPanel.WrapContents = false;
        lblReportDestination.AutoSize = true;
        lblReportDestination.Margin = new Padding(4, 8, 4, 2);
        lblReportDestination.Text = "Report destination";
        lblReportDestination.Visible = false;
        cboDestination.DropDownStyle = ComboBoxStyle.DropDown;
        cboDestination.Size = new Size(230, 26);
        cboDestination.Visible = false;
        btnSaveReport.Text = "Save Report";
        btnSaveReport.Size = new Size(150, 30);
        btnSaveReport.Enabled = false;
        btnSaveReport.Visible = false;
        btnReadPodule.Text = "Read Podule Mk";
        btnReadPodule.Size = new Size(150, 30);
        btnReadPodule.Enabled = false;
        progressScan.Size = new Size(230, 16);
        progressScan.Visible = false;
        lblConnection.AutoSize = true;
        lblConnection.MaximumSize = new Size(275, 0);
        lblConnection.Text = "Controller: connecting...";
        //
        // input panel config
        //
        lblConnection.Margin = new Padding(6);
        cboOperator.DropDownStyle = ComboBoxStyle.DropDown;
        cboOperator.Font = new Font("Calibri", 11F);
        cboOperator.Width = 180;
        txtSerial.Font = new Font("Calibri", 11F);
        txtSerial.MaxLength = 6;
        txtSerial.Width = 100;
        btnStart.Text = "Scan / Start Test";
        btnStart.Size = new Size(155, 34);
        btnReadPodule.Visible = true;
        //
        // form
        //
        AutoScaleDimensions = new SizeF(7F, 15F);
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(1000, 680);
        // EndInit validates the splitter distance before the dock layout assigns its width.
        mainSplit.Width = ClientSize.Width - rootLayout.Padding.Horizontal;
        Controls.Add(rootLayout);
        MinimumSize = new Size(900, 620);
        Name = "MainForm";
        StartPosition = FormStartPosition.CenterScreen;
        Text = "inVia System Test";
        KeyPreview = true;
        titlePanel.ResumeLayout(false);
        rootLayout.ResumeLayout(false);
        mainSplit.Panel1.ResumeLayout(false);
        mainSplit.Panel2.ResumeLayout(false);
        ((System.ComponentModel.ISupportInitialize)mainSplit).EndInit();
        mainSplit.ResumeLayout(false);
        scanLayout.ResumeLayout(false);
        scanLayout.PerformLayout();
        ((System.ComponentModel.ISupportInitialize)gridDevices).EndInit();
        actionPanel.ResumeLayout(false);
        grpInterlock.ResumeLayout(false);
        interlockLayout.ResumeLayout(false);
        footerLayout.ResumeLayout(false);
        grpNotes.ResumeLayout(false);
        grpNotes.PerformLayout();
        reportPanel.ResumeLayout(false);
        reportPanel.PerformLayout();
        ResumeLayout(false);

        interlockTimer.Interval = 300;
        interlockTimer.Enabled = true;
    }

    private Control CreateInputPanel()
    {
        var panel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Padding = new Padding(4, 10, 0, 0)
        };
        panel.Controls.Add(new Label { Text = "Operator:", AutoSize = true, Margin = new Padding(4, 8, 2, 0) });
        panel.Controls.Add(cboOperator);
        panel.Controls.Add(new Label { Text = "System serial (6 characters):", AutoSize = true, Margin = new Padding(14, 8, 2, 0) });
        panel.Controls.Add(txtSerial);
        panel.Controls.Add(btnStart);
        panel.Controls.Add(lblConnection);
        return panel;
    }

    private static Label CreateChainLabel(string text) => new()
    {
        AutoSize = false,
        BackColor = Color.Gainsboro,
        BorderStyle = BorderStyle.FixedSingle,
        Dock = DockStyle.Fill,
        Font = new Font("Calibri", 9F, FontStyle.Bold),
        Margin = new Padding(3),
        Text = text,
        TextAlign = ContentAlignment.MiddleCenter
    };

    private static void ConfigureActionButton(Button button, string text, int tabIndex)
    {
        button.Text = text;
        button.Size = new Size(220, 36);
        button.TabIndex = tabIndex;
        button.FlatStyle = FlatStyle.Flat;
        button.FlatAppearance.BorderColor = Color.FromArgb(220, 226, 236);
        button.FlatAppearance.BorderSize = 1;
        button.BackColor = Color.White;
        button.ForeColor = UiTheme.Ink;
        button.Font = new Font("Calibri", 10F, FontStyle.Bold);
    }
}
