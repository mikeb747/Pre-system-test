# Pre-system test

This is a Visual Basic 6 application for checking motorised and other
electromechanical assemblies before system test. It loads the configured
device list, scans the controller's address space, and guides the operator
through tests for responding, configured devices.

## How it works

1. **Selects a connection mode.** With simulation disabled, startup opens an
   FTDI USB device by description, trying `SEMSCA` and then `MSC20`. If neither
   is available, the application displays a connection message and stops. The
   main system-test workflow does not fall back to COM-port serial.
2. **Loads `Addresses.csv`.** This file maps controller addresses to device
   descriptions, test routines, and test parameters. It is loaded for both
   simulation and hardware operation.
3. **Collects operator and system details.** On activation, the application
   prompts for the operator ID and system serial number before scanning.
4. **Scans addresses.** The application sends a firmware-version request to
   each address from 0 through the `address span` / `Addspan` setting in
   `config.ini` (default 127 if the setting is missing). The bundled
   configuration sets `Addspan=86`, so it scans addresses 0 through 86
   inclusive. Responding addresses are shown only when their CSV test name is
   not `ignore`. The list displays status, address, firmware version, and
   description in visually aligned columns.
5. **Runs operator-guided tests.** Select a device and click **TEST** to run
   its configured test. **ABSENT** toggles the selected device between absent
   and untested and advances the selection. **PAUSE** requests a stop; during
   an active motor reference or move, the application sends the abort command
   and pauses with the current device marked untested. While paused, **BACK**
   retries the selected test and **FINISH** ends the run. This also lets the
   operator manually time out a test that is stuck or failing to complete.
   The interlock relay check starts automatically after prompting the operator
   to set the four laser switches up. After every scanned device has been
   tested or marked absent, the list wraps to the top and **PAUSE** changes
   to **STOP**.
6. **Reports and saves results.** The application creates an HTML report in
   `TestData\<serial number>` when the run ends. At the end, select a
   destination and click **Save Report** to refresh the report's Notes section
   from the current notes field, then copy the report folder. Notes added or
   changed after testing finishes are therefore included in the saved copy.

For a motor configured for referencing, the application sends the reference
command (`132`) and polls status command (`128`) until bits 0 and 1 are both
set. For moves, it sends the configured target position and polls status until
bit 1 is set. **PAUSE** or **Esc** sends an abort (`131`) during these
operations. A pause marks the interrupted test as untested; choosing **BACK**
retries the selected test. The status-bit meanings are part of the controller
protocol; the application does not independently measure the motor's physical
position.

## `Addresses.csv`

The CSV header defines these fields, in order:

| Field | Purpose |
|---|---|
| Address | Controller address to probe |
| Description | Device label shown in the test list and report |
| Test name | Test routine to run, or `ignore` |
| Reference | `ref` to reference before position tests; `no ref` or `ignore` skips referencing |
| Lower limit | First configured motor-test position |
| Upper limit | Second configured motor-test position |
| End position | Third configured motor-test position |
| Switch 1 | Optional relative move used by the limit-switch check, or `ignore` |
| Switch 2 | Optional second limit-switch check, or `ignore` |
| Firmware version | Stored firmware-version metadata |

The motor test uses the lower-limit, upper-limit, and end-position fields as
configured move targets; it does not use them as a range check. Switch 1 and
Switch 2 specify optional relative move increments for limit-switch checks.
Addresses marked `ignore` are not added to the operator test list.
Firmware-version mismatch checking is currently inactive; the detected
firmware version is displayed in the scan list.

## Configuration and simulation

`config.ini` contains the `simulation`, `skipshutter`, and `style` options, the
maximum `Addspan` address, the report destination, and the last operator ID. It also
contains a `logging` flag, but the current project does not read that setting
or write a separate communication/debug log; changing the flag has no effect.
The HTML test report is generated independently. In the bundled configuration,
`simulation=1` enables simulation and `Addspan=86` sets the address scan limit.
Set `simulation=0` to use the USB controller. In hardware mode, the application
tries `SEMSCA` and then `MSC20`; the main system-test workflow has no
serial-port fallback.

`style` selects the desktop appearance: `0` keeps the current design, `1`
selects Google Material You, and `3` selects Google 2026 Gradient. The default
is `0`; the cog button in the title bar opens the style settings, and choosing
a style there saves it to `config.ini`.

`skipshutter=0` is the default. Setting it to `1` skips the laser-shutter
calibration/check at the start of the interlock test and runs the remaining
interlock checks. The interlock result is then explicitly marked incomplete
and failed, never passed, and the report records that the shutter test was
skipped. Do not use a skipped/incomplete result to approve or operate a system.
This option is read by the application executable; changing the VB source
requires rebuilding the executable before the setting can take effect.

Simulation is intended for basic UI and scan development, not for validating
motor motion. Its status reply reports moves as complete but does not set both
status bits required by the referencing loop.

## COM serial command test

The form includes a reusable `CommSetup` / `fSerial` COM-port transport. To
expose the podule-version check in the UI, add a CommandButton named
`CommandSerialTest`; its click handler sends address `35`, command `140`, and
data bytes `24, 0`. After the address scan, it appends the returned podule
identification and version to `ListScan`. The test opens the COM port
independently of the USB scan mode, including when simulation is enabled.

Set `[options] port` and `[options] baud` in `config.ini` to the Windows COM
port number and baud rate. Defaults are port `1` and `115200` baud. Serial
settings are 8 data bits, no parity, one stop bit, with RTS enabled. The
transport writes five binary bytes: address, command, data 1, data 2, and the
sum of the first four bytes modulo 256. It waits up to 200 ms for a five-byte
response and returns the address, command, and two data bytes in its response
array at indices 2 through 5, plus the received checksum at index 6. The
current helper does not validate the response checksum.

For command `35, 140, 24, 0`, the response command and data bytes form the
three-byte version; the two data bytes form its two-byte version:

| Podule | Response command, data 1, data 2 | Three-byte value | Two-byte value |
|---|---:|---:|---:|
| Reflex | `140, 1, 170` | `9175466` | `426` |
| Mk3 Podule | `140, 2, 170` | `9175722` | `682` |
| Qontor Mk4 Podule | `140, 3, 170` | `9175978` | `938` |

Command `35, 141, 24, 3` updates the podule to Mk4; it is a separate
write/update command and is not sent by the version-check button.

## Keyboard controls

These are context-dependent key actions, not general application shortcuts:

| Key | Action |
|---|---|
| **Esc** | Aborts a motor reference or move, stops an address scan early, or fails certain interactive checks. During a limit-switch jog it exits the check. |
| **Down Arrow** | During a limit-switch check, sends the configured relative movement increment; while held, another increment is sent after the previous one completes. Releasing it sends the abort command for an active increment. |
| **Space** | During the filter-wheel check, confirms that the operator observed counter-clockwise rotation. |

Workflow actions, including **TEST**, **ABSENT**, **PAUSE**, **BACK**,
**FINISH**, **YES**, and **NO**, are buttons rather than keyboard shortcuts.

## Project files

- `inViaSystemTest.vbp` is the VB6 project.
- `FormSystemTest.frm` contains the application form and test logic.
- `FTDI.bas` declares the FTDI USB driver interface; `modPublic.bas` contains
  shared startup and configuration helpers.

## .NET 8 Windows Forms port

The migrated desktop application is built from `inViaSystemTest.csproj`,
`Program.cs`, `MainForm.cs`, and `MainForm.Designer.cs`. The hardware and
configuration code is separated into `FtdiD2xx.cs`, `ControllerClient.cs`,
`SerialPoduleClient.cs`, `AppConfig.cs`, `AddressCatalog.cs`,
`DeviceAddress.cs`, and `ReportWriter.cs`.

Build on Windows with the .NET 8 SDK:

```powershell
dotnet build .\inViaSystemTest.csproj -c Release
dotnet publish .\inViaSystemTest.csproj -c Release -r win-x86 --self-contained false
```

The bundled `ftd2xx.dll` is 32-bit, so the application targets x86 and can run
on 32-bit Windows or under WOW64 on 64-bit Windows. The target computer needs
the .NET 8 Windows Desktop Runtime (x86), the compatible FTDI D2XX driver, and
the application output folder's `ftd2xx.dll`. The `System.IO.Ports` dependency
is restored by `dotnet build`/`dotnet publish`.

Keep `config.ini`, `Addresses.csv`, `operator.csv`, and (where used)
`RA802Addresses.csv` beside the executable. The default list is
`Addresses.csv`; set `[options] addressfile=RA802Addresses.csv` to select the
RA802 list explicitly. If `Addresses.csv` is absent, the RA802 file is used
when present. Reports remain under `TestData\<serial number>` relative to the
application working folder. The **Read Podule Mk** action uses
`[options] port` and `[options] baud`, independently of the FTDI controller.

The scan and test routines use asynchronous I/O so that FTDI and COM-port
timeouts do not block the WinForms interface. Simulation mode remains for
interface development only; never use its results to qualify physical motion,
interlocks, or laser safety.

GitHub Actions runs the x86 Windows publish on every push and can also be
started manually from the repository's **Actions** tab with **Build Windows
desktop app** → **Run workflow**. Download the `inViaSystemTest-win-x86`
artifact from the completed workflow run's summary. It contains the `.exe`,
application files, and local configuration/data files. The target computer
still requires the .NET 8 Windows Desktop Runtime (x86) and a compatible FTDI
driver.
