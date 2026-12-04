using System.Globalization;
using System.Text.RegularExpressions;

namespace inViaSystemTest;

public partial class MainForm : Form
{
    private const string SoftwareVersion = "1.0 .NET 8";
    private readonly List<DeviceAddress> _devices = new();
    private readonly ReportWriter _report = new();
    private AppConfig _config = null!;
    private ControllerClient? _controller;
    private string _workingDirectory = Application.StartupPath;
    private CancellationTokenSource? _operationCancellation;
    private TaskCompletionSource<string>? _operatorResponse;
    private TaskCompletionSource<Keys>? _keyboardResponse;
    private Task? _activeWorkflow;
    private bool _initializationFailed;
    private bool _configLoaded;
    private bool _scanRunning;
    private bool _testRunning;
    private bool _paused;
    private bool _reportFinished;
    private bool _liveInterlock;
    private bool _jogging;
    private bool _jogHeld;
    private bool _escapeDuringJog;
    private bool _closing;
    private int _selectedScanIndex;
    private int _timerBusy;

    public MainForm()
    {
        InitializeComponent();
        ApplyTheme(ThemeStyle.Current);
        Shown += MainForm_Shown;
        FormClosing += MainForm_FormClosing;
        btnSettings.Click += BtnSettings_Click;
        btnStart.Click += BtnStart_Click;
        btnTest.Click += BtnTest_Click;
        btnAbsent.Click += BtnAbsent_Click;
        btnPause.Click += BtnPause_Click;
        btnBack.Click += BtnBack_Click;
        btnYes.Click += (_, _) => Respond("YES");
        btnNo.Click += (_, _) => Respond("NO");
        btnNext.Click += (_, _) => Respond("NEXT");
        btnReadPodule.Click += BtnReadPodule_Click;
        btnSaveReport.Click += BtnSaveReport_Click;
        gridDevices.SelectionChanged += GridDevices_SelectionChanged;
        gridDevices.CellFormatting += GridDevices_CellFormatting;
        KeyDown += MainForm_KeyDown;
        KeyUp += MainForm_KeyUp;
        interlockTimer.Tick += InterlockTimer_Tick;
        cboDestination.Items.AddRange(DriveInfo.GetDrives()
            .Where(drive => drive.IsReady)
            .Select(drive => drive.RootDirectory.FullName)
            .Cast<object>()
            .ToArray());
    }

    private void ApplyTheme(ThemeStyle style)
    {
        UiTheme.SetStyle(style);
        BackColor = UiTheme.Canvas;
        ForeColor = UiTheme.Ink;
        if (Font.Name != "Calibri" || Font.Size != 10F)
            Font = new Font("Calibri", 10F);

        titlePanel.BackColor = UiTheme.HeaderBackground;
        lblTitle.ForeColor = UiTheme.HeaderText;
        lblTitle.Invalidate();
        rootLayout.BackColor = UiTheme.Canvas;
        mainSplit.BackColor = UiTheme.Canvas;
        scanLayout.BackColor = UiTheme.Canvas;
        footerLayout.BackColor = UiTheme.Canvas;
        actionPanel.BackColor = UiTheme.Canvas;
        reportPanel.BackColor = UiTheme.Canvas;

        txtInstructions.BorderStyle = BorderStyle.FixedSingle;
        txtNotes.BorderStyle = BorderStyle.FixedSingle;
        txtNotes.BackColor = UiTheme.Surface;
        txtNotes.ForeColor = UiTheme.Ink;
        txtSerial.BackColor = UiTheme.Surface;
        cboOperator.BackColor = UiTheme.Surface;
        cboDestination.BackColor = UiTheme.Surface;
        lblColumns.BackColor = UiTheme.GridHeader;
        lblColumns.ForeColor = UiTheme.MutedInk;
        lblStatus.ForeColor = UiTheme.MutedInk;
        lblConnection.ForeColor = UiTheme.MutedInk;
        lblReportDestination.ForeColor = UiTheme.Ink;
        lblChainStatus.ForeColor = UiTheme.Ink;
        txtInstructions.ForeColor = UiTheme.Ink;
        txtNotes.ForeColor = UiTheme.Ink;
        txtSerial.ForeColor = UiTheme.Ink;
        cboOperator.ForeColor = UiTheme.Ink;
        cboDestination.ForeColor = UiTheme.Ink;

        gridDevices.BorderStyle = BorderStyle.None;
        gridDevices.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
        gridDevices.GridColor = UiTheme.GridBorder;
        gridDevices.BackgroundColor = UiTheme.Surface;
        gridDevices.EnableHeadersVisualStyles = false;
        gridDevices.ColumnHeadersDefaultCellStyle.BackColor = UiTheme.GridHeader;
        gridDevices.ColumnHeadersDefaultCellStyle.ForeColor = UiTheme.MutedInk;
        if (gridDevices.ColumnHeadersDefaultCellStyle.Font.Name != "Calibri" ||
            gridDevices.ColumnHeadersDefaultCellStyle.Font.Size != 10F ||
            gridDevices.ColumnHeadersDefaultCellStyle.Font.Style != FontStyle.Bold)
            gridDevices.ColumnHeadersDefaultCellStyle.Font = new Font("Calibri", 10F, FontStyle.Bold);
        gridDevices.DefaultCellStyle.BackColor = UiTheme.Surface;
        gridDevices.DefaultCellStyle.ForeColor = UiTheme.Ink;
        gridDevices.DefaultCellStyle.SelectionBackColor = UiTheme.SelectionSurface;
        gridDevices.DefaultCellStyle.SelectionForeColor = UiTheme.Ink;
        gridDevices.DefaultCellStyle.Padding = new Padding(5, 2, 5, 2);
        gridDevices.AlternatingRowsDefaultCellStyle.BackColor = UiTheme.GridAlternate;
        gridDevices.RowTemplate.Height = 30;

        grpInterlock.ForeColor = UiTheme.Ink;
        grpNotes.ForeColor = UiTheme.Ink;
        foreach (var button in new[] { btnAbsent, btnPause, btnBack, btnYes, btnNo, btnNext, btnSaveReport, btnReadPodule, btnStart })
        {
            button.FlatStyle = FlatStyle.Flat;
            button.FlatAppearance.BorderColor = UiTheme.Border;
            button.FlatAppearance.BorderSize = 1;
            button.BackColor = UiTheme.Surface;
            button.ForeColor = UiTheme.Ink;
            if (button.Font.Name != "Calibri" || button.Font.Size != 10F || button.Font.Style != FontStyle.Bold)
                button.Font = new Font("Calibri", 10F, FontStyle.Bold);
            button.Cursor = Cursors.Hand;
        }

        btnSettings.BackColor = UiTheme.Surface;
        btnSettings.ForeColor = UiTheme.Ink;
        btnSettings.FlatAppearance.BorderSize = 0;
        btnTest.Invalidate();
        btnStart.BackColor = UiTheme.Blue;
        btnStart.ForeColor = Color.White;
        btnStart.FlatAppearance.BorderSize = 0;
        btnSaveReport.BackColor = UiTheme.PrimarySurface;
        btnSaveReport.ForeColor = UiTheme.PrimaryText;
        btnReadPodule.BackColor = UiTheme.SuccessSurface;
        btnReadPodule.ForeColor = UiTheme.Success;
        btnYes.BackColor = UiTheme.SuccessSurface;
        btnYes.ForeColor = UiTheme.Success;
        btnNo.BackColor = UiTheme.ErrorSurface;
        btnNo.ForeColor = UiTheme.Error;

        foreach (var indicator in new[] { lblFop1, lblFop2, lblFop3, lblDoor, lblClass1, lblExternal, lblLaser, lblShutter })
        {
            indicator.BackColor = UiTheme.IndicatorSurface;
            indicator.ForeColor = UiTheme.MutedInk;
            indicator.FlatStyle = FlatStyle.Flat;
        }
    }

    private void BtnSettings_Click(object? sender, EventArgs e)
    {
        if (!_configLoaded)
            return;

        using var settings = new ThemeSettingsForm(UiTheme.Style);
        if (settings.ShowDialog(this) != DialogResult.OK || settings.SelectedStyle == UiTheme.Style)
            return;

        try
        {
            _config.SaveStyle(settings.SelectedStyle);
            ApplyTheme(settings.SelectedStyle);
        }
        catch (Exception exception)
        {
            MessageBox.Show(this, exception.Message, "Unable to save theme settings",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private async void MainForm_Shown(object? sender, EventArgs e)
    {
        try
        {
            _config = AppConfig.Load(_workingDirectory);
            ApplyTheme(_config.Style);
            _configLoaded = true;
            btnSettings.Enabled = true;
            btnReadPodule.Enabled = true;
            cboOperator.Items.AddRange(LoadOperators().Cast<object>().ToArray());
            cboOperator.Text = _config.LastOperator;
            if (string.IsNullOrWhiteSpace(cboOperator.Text))
                cboOperator.Text = AppConfig.ReadLastOperator(_workingDirectory);

            var reportPath = _config.ReportPath;
            if (!string.IsNullOrWhiteSpace(reportPath) && Directory.Exists(reportPath) &&
                !cboDestination.Items.Cast<string>().Contains(reportPath, StringComparer.OrdinalIgnoreCase))
                cboDestination.Items.Add(reportPath);
            if (cboDestination.Items.Count > 0)
                cboDestination.SelectedIndex = 0;

            var addressPath = _config.GetAddressFile(_workingDirectory);
            _ = AddressCatalog.Load(addressPath);

            _controller = new ControllerClient(_config.Simulation);
            await _controller.ConnectAsync();
            lblConnection.Text = _controller.IsSimulation
                ? "Controller: simulation mode (not hardware validated)"
                : "Controller: connected via FTDI USB";
            AppendInstruction(_controller.IsSimulation
                ? "Simulation mode is enabled. Simulation is for UI/protocol development only; it does not validate physical motion, interlocks, or safety."
                : "USB controller connected. Confirm the system is powered and clear before testing.");
        }
        catch (Exception exception)
        {
            _initializationFailed = true;
            lblConnection.Text = "Controller: unavailable";
            AppendInstruction("Startup failed: " + exception.Message);
            MessageBox.Show(this, exception.Message, "Unable to initialize system test",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
            btnStart.Enabled = false;
            if (!_configLoaded)
                btnReadPodule.Enabled = false;
        }
    }

    private async void MainForm_FormClosing(object? sender, FormClosingEventArgs e)
    {
        if (_closing)
            return;
        e.Cancel = true;
        _closing = true;
        interlockTimer.Stop();
        _liveInterlock = false;
        _operationCancellation?.Cancel();
        try
        {
            if (_activeWorkflow is not null)
                await _activeWorkflow;
            while (Volatile.Read(ref _timerBusy) != 0)
                await Task.Delay(25);
            if (_controller is not null)
                await _controller.DisposeAsync();
        }
        catch (OperationCanceledException)
        {
        }
        catch (Exception exception)
        {
            MessageBox.Show(this, exception.Message, "Shutdown error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            BeginInvoke(new Action(Close));
        }
    }

    private async void BtnStart_Click(object? sender, EventArgs e)
    {
        if (_initializationFailed || _controller?.IsConnected != true || _scanRunning || (_report.IsOpen && !_reportFinished))
            return;

        var operatorName = cboOperator.Text.Trim();
        var serialNumber = txtSerial.Text.Trim();
        if (operatorName.Length == 0)
        {
            MessageBox.Show(this, "Enter or select an operator ID before scanning.", "Operator required",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            cboOperator.Focus();
            return;
        }
        if (!Regex.IsMatch(serialNumber, "^[A-Za-z0-9]{6}$", RegexOptions.CultureInvariant))
        {
            MessageBox.Show(this, "The system serial number must contain exactly six letters or digits.",
                "Invalid serial number", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            txtSerial.Focus();
            return;
        }

        serialNumber = serialNumber.ToUpperInvariant();
        txtSerial.Text = serialNumber;
        _devices.Clear();
        gridDevices.Rows.Clear();
        _reportFinished = false;
        try
        {
            _config.SaveLastOperator(operatorName);
            var addressFile = _config.GetAddressFile(_workingDirectory);
            var addressCatalog = AddressCatalog.Load(addressFile);
            _report.Begin(_workingDirectory, serialNumber, operatorName, SoftwareVersion);
            _report.Append($"<P><b>Address list:</b> {Html(Path.GetFileName(addressFile))}</P>");
            SetInputsEnabled(false);
            _activeWorkflow = ScanAddressesAsync(addressCatalog);
            await _activeWorkflow;
            _liveInterlock = true;
            if (_devices.Count == 0)
            {
                AppendInstruction("No configured hardware responded. No component tests are available.");
                FinishReport(aborted: true);
                return;
            }

            AppendInstruction("Scan complete. Select a device and click TEST. ABSENT toggles the selected device; Pause stops the current operation or pauses the workflow.");
            btnTest.Enabled = true;
            btnAbsent.Enabled = true;
            btnPause.Enabled = true;
            btnTest.Visible = true;
            btnAbsent.Visible = true;
            btnPause.Visible = true;
            UpdatePauseButtonText();
            if (gridDevices.Rows.Count > 0)
                gridDevices.Rows[0].Selected = true;
        }
        catch (OperationCanceledException)
        {
            AppendInstruction("Address scan stopped by the operator.");
            FinishReport(aborted: true);
        }
        catch (Exception exception)
        {
            AppendInstruction("Scan failed: " + exception.Message);
            _report.Append($"<P>Scan failed: {Html(exception.Message)}</P>");
            MessageBox.Show(this, exception.Message, "Address scan failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
            FinishReport(aborted: true);
        }
        finally
        {
            _scanRunning = false;
            progressScan.Visible = false;
            _activeWorkflow = null;
            _operationCancellation?.Dispose();
            _operationCancellation = null;
        }
    }

    private async Task ScanAddressesAsync(IReadOnlyList<DeviceAddress> catalog)
    {
        _scanRunning = true;
        _operationCancellation = new CancellationTokenSource();
        var cancellationToken = _operationCancellation.Token;
        var byAddress = catalog.GroupBy(device => device.Address).ToDictionary(group => group.Key, group => group.First());
        var addressSpan = _config.AddressSpan;
        progressScan.Minimum = 0;
        progressScan.Maximum = Math.Max(addressSpan + 1, 1);
        progressScan.Value = 0;
        progressScan.Visible = true;
        btnStart.Enabled = false;
        AppendInstruction($"Scanning inVia controller addresses 0 through {addressSpan}...");
        _report.Append("<HR SIZE=4 WIDTH=\"100%\"><H3>Detected stage list and firmware version summary</H3>");
        _report.Append("<TABLE border=1><TR><TH>Address</TH><TH>Firmware version</TH><TH>Stage description</TH><TH>Status</TH></TR>");

        for (var address = 0; address <= addressSpan; address++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var response = await ExchangeAsync((byte)address, 137, 0, 0, cancellationToken);
            if (response[2] == address && response[3] == 137 && byAddress.TryGetValue(address, out var device) &&
                device.TestName != "ignore")
            {
                device.Firmware = FormatFirmware(response[4], response[5]);
                device.Status = TestStatus.Untested;
                _devices.Add(device);
                gridDevices.Rows.Add(StatusText(device.Status), device.Address, device.Firmware, device.Description);
                _report.Append($"<TR><TD>{device.Address}</TD><TD>{Html(device.Firmware)}</TD><TD>{Html(device.Description)}</TD><TD>Untested</TD></TR>");
            }

            progressScan.Value = Math.Min(address + 1, progressScan.Maximum);
            lblStatus.Text = $"Scanning address {address} of {addressSpan}";
            await Task.Yield();
        }

        _report.Append("</TABLE><HR SIZE=4 WIDTH=\"100%\">");
        lblStatus.Text = $"Scan complete: {_devices.Count} configured device(s) responded.";
        btnStart.Enabled = false;
    }

    private async void BtnTest_Click(object? sender, EventArgs e) => await RunSelectedTestAsync();

    private async Task RunSelectedTestAsync()
    {
        if (_testRunning || _paused || _devices.Count == 0 || SelectedDevice is null)
            return;

        _activeWorkflow = RunSelectedTestCoreAsync();
        try
        {
            await _activeWorkflow;
        }
        finally
        {
            _activeWorkflow = null;
        }
    }

    private async Task RunSelectedTestCoreAsync()
    {
        if (_testRunning || _paused || _devices.Count == 0 || SelectedDevice is not { } device)
            return;

        _selectedScanIndex = gridDevices.CurrentRow?.Index ?? _selectedScanIndex;
        if (device.Status == TestStatus.Absent)
        {
            AppendInstruction($"{device.Description} is marked absent. Toggle it to untested before testing.");
            return;
        }

        _operationCancellation = new CancellationTokenSource();
        var cancellationToken = _operationCancellation.Token;
        _testRunning = true;
        btnTest.Enabled = false;
        btnAbsent.Enabled = false;
        btnPause.Enabled = true;
        SetDeviceStatus(device, TestStatus.Untested);
        AppendInstruction($"Testing {device.Description} (address {device.Address}).");
        _report.Append($"<HR SIZE=4 WIDTH=\"100%\"><H3>{Html(device.Description)}</H3>");

        try
        {
            var passed = device.TestName switch
            {
                "slit" => await TestSlitAsync(device, cancellationToken),
                "motor" => await TestMotorAsync(device, cancellationToken),
                "futaba" => await TestFutabaAsync(device, cancellationToken),
                "pod lamps" => await TestPodLampsAsync(cancellationToken),
                "filter wheel" => await TestFilterWheelAsync(device, cancellationToken),
                "interlock" => await TestInterlockAsync(device, cancellationToken),
                "shutter" => await TestShutterAsync(cancellationToken),
                _ => false
            };
            SetDeviceStatus(device, passed ? TestStatus.Passed : TestStatus.Failed);
            _report.Append($"<P>{Html(device.Description)} test {(passed ? "passed" : "failed")}</P>");
            AppendInstruction($"{device.Description}: {(passed ? "PASSED" : "FAILED")}.");
            MoveSelectionForward();
        }
        catch (OperationCanceledException)
        {
            SetDeviceStatus(device, TestStatus.Untested);
            AppendInstruction("Test paused. Click Back / retry to repeat the selected test, or Finish to close the report.");
            _report.Append("<P>Test paused; this device remains untested.</P>");
            SetPaused();
        }
        catch (Exception exception)
        {
            SetDeviceStatus(device, TestStatus.Failed);
            AppendInstruction("Test failed with a communication or software error: " + exception.Message);
            _report.Append($"<P>Test error: {Html(exception.Message)}</P>");
            MessageBox.Show(this, exception.Message, "Test failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
            MoveSelectionForward();
        }
        finally
        {
            _testRunning = false;
            _operationCancellation?.Dispose();
            _operationCancellation = null;
            if (!_paused && !_reportFinished)
            {
                btnTest.Enabled = true;
                btnAbsent.Enabled = true;
                btnPause.Enabled = true;
            }
        }
    }

    private async Task<bool> TestSlitAsync(DeviceAddress device, CancellationToken cancellationToken)
    {
        var passed = true;
        AddInstruction($"Referencing slit master at address {device.Address}...");
        passed = await ReferenceMotorAsync((byte)device.Address, cancellationToken);
        RecordStep("Master referencing", passed);
        if (!passed)
            return false;

        AddInstruction("Referencing slit slave...");
        passed = await ReferenceMotorAsync((byte)(device.Address + 1), cancellationToken);
        RecordStep("Slave referencing", passed);
        if (!passed)
            return false;

        var slaveTarget = ParsePosition(device.LowerLimit);
        var masterFirst = slaveTarget - 100;
        var masterSecond = ParsePosition(device.UpperLimit) - 1000;
        var slaveSecond = ParsePosition(device.UpperLimit);
        foreach (var (address, target, label) in new[]
                 {
                     ((byte)(device.Address + 1), slaveTarget, "Slave lower position"),
                     ((byte)device.Address, masterFirst, "Master lower position"),
                     ((byte)device.Address, masterSecond, "Master upper position"),
                     ((byte)(device.Address + 1), slaveSecond, "Slave upper position")
                 })
        {
            cancellationToken.ThrowIfCancellationRequested();
            var moved = await MoveMotorAsync(address, target, cancellationToken);
            RecordStep($"{label}: {target}", moved);
            if (!moved)
                return false;
        }

        return true;
    }

    private async Task<bool> TestMotorAsync(DeviceAddress device, CancellationToken cancellationToken)
    {
        if (!IsIgnored(device.Switch1))
        {
            var found = await TestLimitSwitchAsync((byte)device.Address, ParsePosition(device.Switch1), 8, cancellationToken);
            RecordStep("Limit switch 1", found);
            if (!found)
                return false;
        }
        if (!IsIgnored(device.Switch2))
        {
            var found = await TestLimitSwitchAsync((byte)device.Address, ParsePosition(device.Switch2), 16, cancellationToken);
            RecordStep("Limit switch 2", found);
            if (!found)
                return false;
        }

        if (device.Reference == "ref")
        {
            AddInstruction("Referencing motor...");
            var referenced = await ReferenceMotorAsync((byte)device.Address, cancellationToken);
            RecordStep("Motor referencing", referenced);
            if (!referenced)
                return false;
        }

        foreach (var targetText in new[] { device.LowerLimit, device.UpperLimit, device.EndPosition })
        {
            if (IsIgnored(targetText))
                continue;
            var target = ParsePosition(targetText);
            var moved = await MoveMotorAsync((byte)device.Address, target, cancellationToken);
            RecordStep($"Move to {target}", moved);
            if (!moved)
                return false;
            await Task.Delay(500, cancellationToken);
        }

        return true;
    }

    private async Task<bool> TestFutabaAsync(DeviceAddress device, CancellationToken cancellationToken)
    {
        AddInstruction("The assembly will cycle between two positions. Confirm YES only if it moves as expected without collision; otherwise select NO.");
        btnYes.Visible = true;
        btnNo.Visible = true;
        _operatorResponse = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        var allMovesSucceeded = true;
        try
        {
            while (!_operatorResponse.Task.IsCompleted)
            {
                var first = ParsePosition(device.LowerLimit);
                var second = ParsePosition(device.UpperLimit);
                var firstMoved = await MoveMotorAsync((byte)device.Address, first, cancellationToken);
                RecordStep($"Futaba move to {first}", firstMoved);
                allMovesSucceeded &= firstMoved;
                await Task.Delay(1000, cancellationToken);
                if (_operatorResponse.Task.IsCompleted)
                    break;
                var secondMoved = await MoveMotorAsync((byte)device.Address, second, cancellationToken);
                RecordStep($"Futaba move to {second}", secondMoved);
                allMovesSucceeded &= secondMoved;
                await Task.Delay(1000, cancellationToken);
            }

            return await _operatorResponse.Task.WaitAsync(cancellationToken) == "YES" && allMovesSucceeded;
        }
        finally
        {
            _operatorResponse = null;
            btnYes.Visible = false;
            btnNo.Visible = false;
        }
    }

    private async Task<bool> TestPodLampsAsync(CancellationToken cancellationToken)
    {
        var passed = true;
        try
        {
            await ExchangeAsync(45, 151, 2, 255, cancellationToken);
            var answer = await AskYesNoAsync("Is the white light illumination switched on?", cancellationToken);
            RecordStep("White light illumination", answer == "YES");
            passed &= answer == "YES";

            await ExchangeAsync(45, 151, 2, 0, cancellationToken);
            await ExchangeAsync(45, 151, 1, 1, cancellationToken);
            answer = await AskYesNoAsync("Is the white light calibration switched on?", cancellationToken);
            RecordStep("White light calibration", answer == "YES");
            passed &= answer == "YES";

            await ExchangeAsync(45, 151, 1, 0, cancellationToken);
            await ExchangeAsync(45, 151, 3, 1, cancellationToken);
            answer = await AskYesNoAsync("Is the neon calibration switched on?", cancellationToken);
            RecordStep("Neon calibration", answer == "YES");
            passed &= answer == "YES";
            return passed;
        }
        finally
        {
            await ExchangeAsync(45, 151, 2, 0, CancellationToken.None);
            await ExchangeAsync(45, 151, 1, 0, CancellationToken.None);
            await ExchangeAsync(45, 151, 3, 0, CancellationToken.None);
        }
    }

    private async Task<bool> TestFilterWheelAsync(DeviceAddress device, CancellationToken cancellationToken)
    {
        AddInstruction("The filter wheel will rotate. Press Space after observing counter-clockwise rotation; press Esc if rotation is not detected.");
        await ExchangeAsync((byte)device.Address, 132, 0, 0, cancellationToken);
        var rotationKey = await WaitForKeyAsync(cancellationToken);
        if (rotationKey != Keys.Space)
        {
            RecordStep("Filter-wheel rotation", false);
            return false;
        }

        AddInstruction("Rotation observed. Press the filter-wheel switch; press Esc if it is not detected.");
        _keyboardResponse = new TaskCompletionSource<Keys>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            while (true)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (_keyboardResponse.Task.IsCompleted &&
                    await _keyboardResponse.Task == Keys.Escape)
                {
                    RecordStep("Filter-wheel switch", false);
                    return false;
                }

                var response = await ExchangeAsync((byte)device.Address, 128, 0, 0, cancellationToken);
                if ((response[5] & 8) == 8)
                {
                    RecordStep("Filter-wheel switch", true);
                    return true;
                }
                await Task.Delay(100, cancellationToken);
            }
        }
        finally
        {
            _keyboardResponse = null;
        }
    }

    private async Task<bool> TestInterlockAsync(DeviceAddress device, CancellationToken cancellationToken)
    {
        if (_controller?.IsSimulation == true)
        {
            AddInstruction("Interlock testing is not executed in simulation. Connect the physical system to test relays, shutter, and safety chain.");
            _report.Append("<P>Interlock test not performed in simulation.</P>");
            return false;
        }

        var passed = true;
        var shutterSkipped = _config.SkipShutter;
        if (shutterSkipped)
        {
            AddInstruction("WARNING: laser shutter calibration is skipped by config.ini. This interlock result cannot pass.");
            _report.Append("<P>WARNING: laser shutter test skipped by configuration. Interlock test cannot pass.</P>");
            passed = false;
        }
        else if (!await TestShutterAsync(cancellationToken))
        {
            return false;
        }

        AddInstruction("Set the four laser switches to the up position. The interlock relay sequence is starting.");
        _report.Append($"<H3>{Html(device.Description)}</H3>");
        foreach (var (first, second, expected, label) in new[]
                 {
                     ((byte)0, (byte)0, (byte)0, "Relay check 1"),
                     ((byte)0, (byte)170, (byte)0, "Relay check 2"),
                     ((byte)170, (byte)0, (byte)0, "Relay check 3"),
                     ((byte)170, (byte)170, (byte)15, "Relay check 4")
                 })
        {
            var relay = await TestRelayAsync(first, second, cancellationToken);
            var relayPassed = relay == expected;
            RecordStep($"{label} (returned {relay}, expected {expected})", relayPassed);
            if (!relayPassed)
                return false;
        }

        var chainSteps = new (byte Expected, string Instruction)[]
        {
            (0, "Disconnect the three FOP connectors, open the system door or remove its override, open the Class 1 door or remove its override, and unplug the EXT interlock."),
            (4, "Reconnect FOP1."),
            (12, "Reconnect FOP2."),
            (28, "Reconnect FOP3."),
            (92, "Close the system door or replace its override."),
            (220, "Close the Class 1 door or reconnect its override."),
            (221, "Reconnect the EXT interlock override plug.")
        };
        foreach (var step in chainSteps)
        {
            AddInstruction(step.Instruction);
            var reached = await WaitForChainAsync(step.Expected, cancellationToken);
            if (!reached)
            {
                RecordStep($"Interlock chain status {step.Expected}", false);
                return false;
            }
            RecordStep($"Interlock chain status {step.Expected}", true);
        }

        _ = await TestRelayAsync(170, 170, cancellationToken);
        AddInstruction("Interlock chain test complete.");
        var peripheral = await ExchangeAsync(6, 128, 0, 1, cancellationToken);
        while ((peripheral[5] & 8) == 0)
        {
            var choice = MessageBox.Show(this,
                "Class 1 chamber not detected. If one is present, check its connection and choose Retry; otherwise choose Cancel.",
                "Class 1 chamber", MessageBoxButtons.RetryCancel, MessageBoxIcon.Question);
            if (choice == DialogResult.Cancel)
                break;
            peripheral = await ExchangeAsync(6, 128, 0, 1, cancellationToken);
        }

        if ((peripheral[5] & 8) != 0)
        {
            await ExchangeAsync(7, 0, 12, 0, cancellationToken);
            await ExchangeAsync(6, 133, 0, 32, cancellationToken);
            if (await AskNextAsync("Observe the Class 1 chamber: both green LEDs should be on and the red LED flashing. Click Next if correct; Pause fails this guided step.", cancellationToken) != "NEXT")
                return false;
            await ExchangeAsync(6, 133, 0, 0, cancellationToken);
            if (await AskNextAsync("Press the Class 1 chamber button and quickly open its door. Confirm the shutter closes, the door opens freely, and the chamber light comes on.", cancellationToken) != "NEXT")
                return false;
        }
        else
        {
            RecordStep("No Class 1 chamber present", true);
        }

        if (shutterSkipped)
        {
            AddInstruction("INTERLOCK TEST INCOMPLETE - NOT PASSED: laser shutter test was skipped.");
            _report.Append("<P>INTERLOCK TEST INCOMPLETE - NOT PASSED: laser shutter test was skipped.</P>");
            return false;
        }

        AddInstruction("Interlock tests passed.");
        return passed;
    }

    private async Task<bool> TestShutterAsync(CancellationToken cancellationToken)
    {
        AddInstruction("Calibrating the laser shutter. Keep the system clear and observe the shutter movement.");
        _report.Append("<H3>Testing laser shutter</H3>");
        await ExchangeAsync(7, 142, 0, 0, cancellationToken);
        await Task.Delay(2000, cancellationToken);
        var deadline = Environment.TickCount64 + 60_000;
        byte[] response;
        do
        {
            cancellationToken.ThrowIfCancellationRequested();
            response = await ExchangeAsync(6, 128, 0, 0, cancellationToken);
            if ((response[4] & 224) == 0)
                break;
            if (Environment.TickCount64 >= deadline)
            {
                RecordStep("Shutter calibration timed out", false);
                return false;
            }
            await Task.Delay(150, cancellationToken);
        } while (true);

        response = await ExchangeAsync(7, 140, 6, 7, cancellationToken);
        var position = response[4] * 256 + response[5];
        var passed = position is >= 4100 and <= 5050;
        RecordStep($"Shutter closed position {position}", passed);
        if (!passed)
            return false;

        await Task.Delay(2000, cancellationToken);
        response = await ExchangeAsync(6, 128, 0, 0, cancellationToken);
        if ((response[4] & 2) == 0)
        {
            RecordStep("Shutter switch contacts", false);
            return false;
        }

        RecordStep("Shutter switch contacts", true);
        return await AskNextAsync("Shutter calibration is complete. Click Next to continue.", cancellationToken) == "NEXT";
    }

    private async Task<bool> TestLimitSwitchAsync(byte address, long increment, int switchMask,
        CancellationToken cancellationToken)
    {
        AddInstruction("Checking the limit switch. Hold Down Arrow to jog toward the switch. Release Down Arrow to stop the jog; press Esc to fail this limit-switch check.");
        var signedIncrement = checked((short)increment);
        var bits = unchecked((ushort)signedIncrement);
        var high = (byte)(bits >> 8);
        var low = (byte)bits;
        var moveActive = false;
        _jogging = true;
        _escapeDuringJog = false;
        _jogHeld = false;
        var passed = false;
        var deadline = Environment.TickCount64 + 10 * 60_000;
        try
        {
            while (Environment.TickCount64 < deadline)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (_escapeDuringJog)
                    break;
                if (_jogHeld && !moveActive)
                {
                    await ExchangeAsync(address, 130, high, low, cancellationToken);
                    moveActive = true;
                }
                else if (!_jogHeld && moveActive)
                {
                    await ExchangeAsync(address, 131, 0, 0, cancellationToken);
                    moveActive = false;
                }

                var status = await ExchangeAsync(address, 128, 0, 0, cancellationToken);
                if ((status[5] & switchMask) != 0)
                {
                    passed = true;
                    break;
                }
                if ((status[5] & 2) != 0)
                    moveActive = false;
                await Task.Delay(100, cancellationToken);
            }
        }
        finally
        {
            if (moveActive)
                await ExchangeAsync(address, 131, 0, 0, CancellationToken.None);
            _jogging = false;
            _jogHeld = false;
        }

        if (!passed && Environment.TickCount64 >= deadline)
            AddInstruction("Limit-switch jog timed out.");
        return passed;
    }

    private async Task<bool> ReferenceMotorAsync(byte address, CancellationToken cancellationToken)
    {
        await ExchangeAsync(address, 132, 0, 0, cancellationToken);
        try
        {
            var deadline = Environment.TickCount64 + 10 * 60_000;
            while (Environment.TickCount64 < deadline)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var status = await ExchangeAsync(address, 128, 0, 0, cancellationToken);
                if ((status[5] & 3) == 3)
                    return true;
                await Task.Delay(100, cancellationToken);
            }
            await ExchangeAsync(address, 131, 0, 0, CancellationToken.None);
            return false;
        }
        catch (OperationCanceledException)
        {
            await ExchangeAsync(address, 131, 0, 0, CancellationToken.None);
            throw;
        }
    }

    private async Task<bool> MoveMotorAsync(byte address, long position, CancellationToken cancellationToken)
    {
        var bits = unchecked((uint)position);
        await ExchangeAsync(address, (byte)(bits >> 16), (byte)(bits >> 8), (byte)bits, cancellationToken);
        try
        {
            var deadline = Environment.TickCount64 + 10 * 60_000;
            while (Environment.TickCount64 < deadline)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var status = await ExchangeAsync(address, 128, 0, 0, cancellationToken);
                if ((status[5] & 2) == 2)
                    return true;
                await Task.Delay(100, cancellationToken);
            }
            await ExchangeAsync(address, 131, 0, 0, CancellationToken.None);
            return false;
        }
        catch (OperationCanceledException)
        {
            await ExchangeAsync(address, 131, 0, 0, CancellationToken.None);
            throw;
        }
    }

    private async Task<byte> TestRelayAsync(byte first, byte second, CancellationToken cancellationToken)
    {
        await ExchangeAsync(6, 130, first, second, cancellationToken);
        await Task.Delay(100, cancellationToken);
        var response = await ExchangeAsync(6, 132, 0, 0, cancellationToken);
        return (byte)(response[4] & 15);
    }

    private async Task<bool> WaitForChainAsync(byte expected, CancellationToken cancellationToken)
    {
        var deadline = Environment.TickCount64 + 5 * 60_000;
        while (Environment.TickCount64 < deadline)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var response = await ExchangeAsync(6, 128, 0, 1, cancellationToken);
            if ((response[4] & 253) == expected)
                return true;
            await Task.Delay(150, cancellationToken);
        }

        AddInstruction($"Timed out waiting for interlock chain status {expected}.");
        return false;
    }

    private async Task<string> AskYesNoAsync(string prompt, CancellationToken cancellationToken)
    {
        AddInstruction(prompt);
        btnYes.Visible = true;
        btnNo.Visible = true;
        _operatorResponse = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            return await _operatorResponse.Task.WaitAsync(cancellationToken);
        }
        finally
        {
            _operatorResponse = null;
            btnYes.Visible = false;
            btnNo.Visible = false;
        }
    }

    private async Task<string> AskNextAsync(string prompt, CancellationToken cancellationToken)
    {
        AddInstruction(prompt);
        btnNext.Visible = true;
        _operatorResponse = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            return await _operatorResponse.Task.WaitAsync(cancellationToken);
        }
        finally
        {
            _operatorResponse = null;
            btnNext.Visible = false;
        }
    }

    private async Task<Keys> WaitForKeyAsync(CancellationToken cancellationToken)
    {
        _keyboardResponse = new TaskCompletionSource<Keys>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            return await _keyboardResponse.Task.WaitAsync(cancellationToken);
        }
        finally
        {
            _keyboardResponse = null;
        }
    }

    private async Task<byte[]> ExchangeAsync(byte address, byte command, byte data1, byte data2,
        CancellationToken cancellationToken) =>
        await (_controller ?? throw new InvalidOperationException("Controller not initialized."))
            .ExchangeAsync(address, command, data1, data2, cancellationToken);

    private void BtnAbsent_Click(object? sender, EventArgs e)
    {
        if (_testRunning || _devices.Count == 0 || SelectedDevice is not { } device)
            return;
        var newStatus = device.Status == TestStatus.Absent ? TestStatus.Untested : TestStatus.Absent;
        SetDeviceStatus(device, newStatus);
        AppendInstruction($"{device.Description} set to {StatusText(newStatus).Trim()}.");
        _report.Append($"<P>{Html(device.Description)} set to {StatusText(newStatus).Trim()}.</P>");
        MoveSelectionForward();
    }

    private void BtnPause_Click(object? sender, EventArgs e)
    {
        if (_paused)
        {
            FinishReport(aborted: HasUntestedDevices());
            return;
        }
        if (_testRunning || _scanRunning)
        {
            btnPause.Enabled = false;
            _operationCancellation?.Cancel();
            return;
        }
        if (!HasUntestedDevices())
        {
            FinishReport(aborted: false);
            return;
        }
        SetPaused();
    }

    private async void BtnBack_Click(object? sender, EventArgs e)
    {
        _paused = false;
        btnBack.Visible = false;
        UpdatePauseButtonText();
        btnPause.Enabled = true;
        btnTest.Enabled = true;
        btnAbsent.Enabled = true;
        await RunSelectedTestAsync();
    }

    private async void BtnReadPodule_Click(object? sender, EventArgs e)
    {
        btnReadPodule.Enabled = false;
        try
        {
            var serialClient = new SerialPoduleClient(_config.SerialPortNumber, _config.SerialBaud);
            var response = await serialClient.ReadPoduleVersionAsync();
            if (response[0] != 35)
                throw new InvalidDataException("The serial response address did not match address 35.");
            if (response[1] != 140)
                throw new InvalidDataException("The serial response command did not match command 140.");

            var twoByteVersion = response[2] * 256 + response[3];
            var threeByteVersion = response[1] * 65536 + twoByteVersion;
            var poduleName = response[2] switch
            {
                1 => "Reflex",
                2 => "Mk3 Podule",
                3 => "Qontor Mk4 Podule",
                _ => "Unknown podule"
            };
            var result = $"{poduleName}; response {response[1]},{response[2]},{response[3]}; version {threeByteVersion} (3-byte), {twoByteVersion} (2-byte)";
            AppendInstruction("[SERIAL TEST] " + result);
            if (!_reportFinished)
                _report.Append($"<P>[SERIAL TEST] {Html(result)}</P>");
        }
        catch (Exception exception)
        {
            AppendInstruction("[SERIAL TEST] Failed: " + exception.Message);
            if (!_reportFinished)
                _report.Append($"<P>[SERIAL TEST] Failed: {Html(exception.Message)}</P>");
            MessageBox.Show(this, exception.Message, "Read Podule Mk failed",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            btnReadPodule.Enabled = true;
        }
    }

    private void BtnSaveReport_Click(object? sender, EventArgs e)
    {
        try
        {
            var destination = cboDestination.Text.Trim();
            if (destination.Length == 0)
            {
                using var dialog = new FolderBrowserDialog
                {
                    Description = "Select a destination for the test report folder",
                    UseDescriptionForTitle = true
                };
                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;
                destination = dialog.SelectedPath;
            }

            _report.CopyTo(destination, txtNotes.Text);
            AppendInstruction($"Updated report copied successfully to {destination}.");
        }
        catch (Exception exception)
        {
            AppendInstruction("Failed to update or copy report: " + exception.Message);
            MessageBox.Show(this, exception.Message, "Save report failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private async void InterlockTimer_Tick(object? sender, EventArgs e)
    {
        if (_closing || !_liveInterlock || _controller?.IsConnected != true || Interlocked.Exchange(ref _timerBusy, 1) != 0)
            return;
        try
        {
            var response = await _controller.ExchangeAsync(6, 128, 0, 1);
            if (response[2] != 6 || response[3] != 128)
            {
                lblChainStatus.Text = "Controller disconnected";
                return;
            }
            UpdateChainIndicators((byte)(response[4] & 253));
            lblChainStatus.Text = $"Chain status: {response[4]}";
        }
        catch (Exception exception)
        {
            lblChainStatus.Text = "Chain status unavailable";
            lblConnection.Text = "Controller communication error";
            _report.Append($"<P>Interlock status read failed: {Html(exception.Message)}</P>");
        }
        finally
        {
            Interlocked.Exchange(ref _timerBusy, 0);
        }
    }

    private void UpdateChainIndicators(byte chain)
    {
        SetIndicator(lblFop1, (chain & 4) != 0);
        SetIndicator(lblFop2, (chain & 8) != 0);
        SetIndicator(lblFop3, (chain & 16) != 0);
        SetIndicator(lblDoor, (chain & 64) != 0);
        SetIndicator(lblClass1, (chain & 128) != 0);
        SetIndicator(lblExternal, (chain & 1) != 0);
        SetIndicator(lblLaser, (chain & 2) != 0);
        SetIndicator(lblShutter, (chain & 2) != 0);
    }

    private static void SetIndicator(Label label, bool active)
    {
        label.BackColor = active ? UiTheme.ActiveIndicatorSurface : UiTheme.IndicatorSurface;
        label.ForeColor = active ? UiTheme.Success : UiTheme.MutedInk;
        label.BorderStyle = BorderStyle.None;
    }

    private void MainForm_KeyDown(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Down && _jogging)
        {
            _jogHeld = true;
            e.SuppressKeyPress = true;
        }
        else if (e.KeyCode == Keys.Escape)
        {
            if (_keyboardResponse is not null)
                _keyboardResponse.TrySetResult(Keys.Escape);
            else if (_jogging)
                _escapeDuringJog = true;
            else if (_testRunning || _scanRunning)
                _operationCancellation?.Cancel();
            e.SuppressKeyPress = true;
        }
        else if (e.KeyCode == Keys.Space && _keyboardResponse is not null)
        {
            _keyboardResponse.TrySetResult(Keys.Space);
            e.SuppressKeyPress = true;
        }
    }

    private void MainForm_KeyUp(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Down)
            _jogHeld = false;
    }

    private void GridDevices_SelectionChanged(object? sender, EventArgs e)
    {
        if (gridDevices.CurrentRow is not null)
            _selectedScanIndex = gridDevices.CurrentRow.Index;
    }

    private void GridDevices_CellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        var cellStyle = e.CellStyle;
        if (e.RowIndex < 0 || cellStyle is null ||
            gridDevices.Columns[e.ColumnIndex].Name != "Status" || e.Value is not string status)
            return;

        (cellStyle.ForeColor, cellStyle.BackColor) = status switch
        {
            "Passed" => (UiTheme.Success, UiTheme.SuccessSurface),
            "Failed" => (UiTheme.Error, UiTheme.ErrorSurface),
            "Absent" => (UiTheme.MutedInk, UiTheme.IndicatorSurface),
            _ => (UiTheme.PrimaryText, UiTheme.PrimarySurface)
        };
        cellStyle.SelectionForeColor = cellStyle.ForeColor;
        cellStyle.SelectionBackColor = cellStyle.BackColor;
    }

    private void RecordStep(string text, bool passed)
    {
        var result = passed ? "passed" : "failed";
        AppendInstruction($"{text}: {result}.");
        _report.Append($"<P>{Html(text)}: <b>{result}</b></P>");
    }

    private void AddInstruction(string text)
    {
        AppendInstruction(text);
        _report.Append($"<P>{Html(text)}</P>");
    }

    private void AppendInstruction(string text)
    {
        if (txtInstructions.TextLength > 0)
            txtInstructions.AppendText(Environment.NewLine);
        txtInstructions.AppendText(text);
        txtInstructions.SelectionStart = txtInstructions.TextLength;
        txtInstructions.ScrollToCaret();
        lblStatus.Text = text;
    }

    private void SetDeviceStatus(DeviceAddress device, TestStatus status)
    {
        device.Status = status;
        var index = _devices.IndexOf(device);
        if (index >= 0 && index < gridDevices.Rows.Count)
            gridDevices.Rows[index].Cells["Status"].Value = StatusText(status);
        UpdatePauseButtonText();
    }

    private bool HasUntestedDevices() =>
        _devices.Any(device => device.Status == TestStatus.Untested);

    private void UpdatePauseButtonText()
    {
        if (!_paused && !_reportFinished)
            btnPause.Text = HasUntestedDevices() ? "Pause" : "Stop";
    }

    private void MoveSelectionForward()
    {
        if (gridDevices.Rows.Count == 0)
            return;
        var next = (_selectedScanIndex + 1) % gridDevices.Rows.Count;
        gridDevices.ClearSelection();
        gridDevices.Rows[next].Selected = true;
        gridDevices.CurrentCell = gridDevices.Rows[next].Cells["Address"];
        _selectedScanIndex = next;
        var visibleRows = gridDevices.DisplayedRowCount(false);
        if (visibleRows == 0)
            return;

        var lastFirstRow = Math.Max(0, gridDevices.Rows.Count - visibleRows);
        var firstRow = Math.Clamp(next - visibleRows / 2, 0, lastFirstRow);
        if (gridDevices.FirstDisplayedScrollingRowIndex != firstRow)
            gridDevices.FirstDisplayedScrollingRowIndex = firstRow;
    }

    private void SetPaused()
    {
        _paused = true;
        btnTest.Enabled = false;
        btnAbsent.Enabled = false;
        btnPause.Enabled = true;
        btnPause.Text = "Finish";
        btnBack.Visible = true;
        AppendInstruction("Testing paused. Click Back / retry to continue, or Finish to create the report.");
    }

    private void FinishReport(bool aborted)
    {
        if (_reportFinished || !_report.IsOpen)
            return;
        _liveInterlock = false;
        _report.Finish(_devices, txtNotes.Text, aborted);
        _reportFinished = true;
        _paused = false;
        btnPause.Visible = false;
        btnBack.Visible = false;
        btnTest.Enabled = false;
        btnAbsent.Enabled = false;
        btnTest.Visible = false;
        btnAbsent.Visible = false;
        lblReportDestination.Visible = true;
        cboDestination.Visible = true;
        btnSaveReport.Enabled = true;
        btnSaveReport.Visible = true;
        lblStatus.Text = _report.ReportPath is null
            ? "Report complete."
            : $"Report saved locally: {_report.ReportPath}";
        AppendInstruction(aborted ? "Test aborted; report created." : "Test report completed.");
    }

    private void SetInputsEnabled(bool enabled)
    {
        cboOperator.Enabled = enabled;
        txtSerial.Enabled = enabled;
        btnStart.Enabled = enabled;
    }

    private DeviceAddress? SelectedDevice =>
        gridDevices.CurrentRow?.Index is int index && index >= 0 && index < _devices.Count
            ? _devices[index]
            : null;

    private IReadOnlyList<string> LoadOperators()
    {
        var path = Path.Combine(_workingDirectory, "operator.csv");
        if (!File.Exists(path))
            return Array.Empty<string>();
        return File.ReadLines(path).Select(line => line.Trim()).Where(line => line.Length > 0).ToArray();
    }

    private void Respond(string response)
    {
        _operatorResponse?.TrySetResult(response);
    }

    private static string StatusText(TestStatus status) => status switch
    {
        TestStatus.Absent => "Absent",
        TestStatus.Failed => "Failed",
        TestStatus.Passed => "Passed",
        _ => "Untested"
    };

    private static string FormatFirmware(byte major, byte minor) =>
        $"{major}.{minor:00}";

    private static bool IsIgnored(string value) =>
        value.Equals("ignore", StringComparison.OrdinalIgnoreCase) ||
        value.Equals("ingore", StringComparison.OrdinalIgnoreCase) ||
        string.IsNullOrWhiteSpace(value);

    private static long ParsePosition(string value)
    {
        if (!long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed))
            throw new InvalidDataException($"Invalid configured position '{value}'.");
        return parsed;
    }

    private static string Html(string value) =>
        value.Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal);
}
