VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form FormSystemTest 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "inVia System Test"
   ClientHeight    =   10500
   ClientLeft      =   90
   ClientTop       =   90
   ClientWidth     =   15795
   BeginProperty Font 
      Name            =   "Calibri"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FormSystemTest.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   10500
   ScaleWidth      =   15795
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CommandSerialTest 
      BackColor       =   &H000090FF&
      Caption         =   "Read Podule Mk"
      Height          =   375
      Left            =   13560
      TabIndex        =   29
      Top             =   8040
      Width           =   2175
   End
   Begin MSCommLib.MSComm MSComm485 
      Left            =   12240
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin VB.CommandButton CommandBack 
      BackColor       =   &H000095FF&
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5760
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.ComboBox Drive1 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   11160
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   7560
      Width           =   4560
   End
   Begin VB.CommandButton CommandCopy 
      BackColor       =   &H000095FF&
      Caption         =   "Save Report"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7080
      Width           =   2295
   End
   Begin VB.Frame FrameNotes 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "NOTES..."
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1920
      Left            =   120
      TabIndex        =   15
      Top             =   8520
      Width           =   10920
      Begin VB.TextBox TextNotes 
         BeginProperty Font 
            Name            =   "Calibri"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1440
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   8
         Top             =   360
         Width           =   10680
      End
   End
   Begin VB.CommandButton CommandAbsent 
      BackColor       =   &H000095FF&
      Caption         =   "Toggle absent/untested"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6240
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Frame FrameInterlock 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Interlock chain.."
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3975
      Left            =   13680
      TabIndex        =   19
      ToolTipText     =   "Live view of the interlock chain"
      Top             =   3480
      Width           =   2055
      Begin VB.Timer TimerIntWiz 
         Interval        =   300
         Left            =   1560
         Top             =   3120
      End
      Begin VB.CheckBox CheckEnableIntWiz 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Enable"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1080
         TabIndex        =   28
         Top             =   3600
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SHUT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   1080
         TabIndex        =   27
         Top             =   2280
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LASER"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   26
         Top             =   3480
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EXTINT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   25
         Top             =   2760
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CLASS1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   24
         Top             =   2280
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DOOR"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   23
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOP3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   22
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOP2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   21
         Top             =   840
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOP1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   20
         Top             =   360
         Width           =   735
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   8
         X1              =   1440
         X2              =   600
         Y1              =   3240
         Y2              =   3240
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   7
         X1              =   600
         X2              =   1440
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   6
         X1              =   1440
         X2              =   1440
         Y1              =   1680
         Y2              =   3240
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   5
         X1              =   600
         X2              =   600
         Y1              =   3000
         Y2              =   3480
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   4
         X1              =   600
         X2              =   600
         Y1              =   2520
         Y2              =   2760
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   3
         X1              =   600
         X2              =   600
         Y1              =   2040
         Y2              =   2280
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   2
         X1              =   600
         X2              =   600
         Y1              =   1560
         Y2              =   1800
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   1
         X1              =   600
         X2              =   600
         Y1              =   1080
         Y2              =   1320
      End
      Begin VB.Line LineInter 
         BorderWidth     =   3
         Index           =   0
         X1              =   600
         X2              =   600
         Y1              =   600
         Y2              =   840
      End
   End
   Begin VB.TextBox TextMessage 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   2655
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   18
      ToolTipText     =   "Instructions and prompts appear in this window"
      Top             =   720
      Width           =   15615
   End
   Begin VB.CommandButton CommandStop 
      BackColor       =   &H000095FF&
      Caption         =   "Pause"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   12360
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton CommandExit 
      BackColor       =   &H000090FF&
      Caption         =   "Exit"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8040
      Width           =   2295
   End
   Begin VB.CommandButton CommandNo 
      BackColor       =   &H000095FF&
      Caption         =   "No"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6240
      Width           =   1095
   End
   Begin VB.CommandButton CommandYes 
      BackColor       =   &H000095FF&
      Caption         =   "Yes"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton CommandNext 
      BackColor       =   &H000095FF&
      Caption         =   "Next >>"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   5760
      Width           =   1095
   End
   Begin VB.TextBox TextSerialNumber 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   11160
      TabIndex        =   2
      Top             =   4920
      Width           =   1575
   End
   Begin VB.ComboBox cboOperator 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   11160
      TabIndex        =   1
      Top             =   4080
      Width           =   2415
   End
   Begin VB.ListBox ListScan 
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4650
      Left            =   120
      TabIndex        =   10
      ToolTipText     =   "List of hardware to be tested. Status: U - Untested, P - Passed, F - Failed, A - Absent"
      Top             =   3840
      Width           =   10935
   End
   Begin VB.Image Image1 
      Height          =   1170
      Left            =   11160
      Picture         =   "FormSystemTest.frx":08CA
      Top             =   9000
      Width           =   4500
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Status         Address    Firmware ver.   Description"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   17
      Top             =   3480
      Width           =   10935
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Serial number:"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11160
      TabIndex        =   12
      Top             =   4560
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Operator:"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11160
      TabIndex        =   11
      Top             =   3720
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H000080FF&
      Caption         =   "  inVia system test"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   15855
   End
End
Attribute VB_Name = "FormSystemTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type TTextExtent
    cx As Long
    cy As Long
End Type

Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32A" (ByVal hdc As Long, ByVal lpString As String, ByVal c As Long, ByRef lpSize As TTextExtent) As Long
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Sub Sleep Lib "Kernel32" (ByVal dwMilliseconds As Long)

Private Const WM_NCLBUTTONDOWN As Long = &HA1
Private Const HTCAPTION As Long = 2
Private Const LB_GETITEMHEIGHT As Long = &H1A1
Private Const LOOKAHEAD As Long = 2
Private Const SERIAL_TEST_PREFIX As String = "[SERIAL TEST]"


Public USBorSerial As Boolean
Private mSimulationMode As Boolean
Private mSkipShutterTest As Boolean
Private mReportOpen As Boolean
Private mStopRequested As Boolean
Private mPausedAfterStop As Boolean
Private mScannedTestCount As Integer
Dim fwVersion As String
Public handle As Long
Dim gSerialNumber As String
Dim gDescription As String
Dim PodMessages(100) As String
Dim TestProgress As Integer
Dim MaxOps As Integer

Dim wobbleAddress As Byte
Dim wobbleTarget1 As Integer
Dim wobbleTarget2 As Integer
Dim wobbleCurrent As Integer
Dim wobbleFreq As Integer
Dim KeyResponse As String
Dim Success As Boolean
Dim flName As String
Dim Aborted As Boolean
Dim Evalues(18) As Byte
Dim OkFwVersion As Single
Dim SwVersion As Single
Dim wAdd As Byte
Dim bNeon As Byte
Dim bWLC As Byte
Dim TestList(255, 7) As String
Dim TestListPassFail(255) As String
Dim ScannedFirmware(255) As String
Dim fwVers(255) As Double
Dim NewTestIndex(255) As Integer
Dim iTestIndex As Integer
Dim keys(255) As Boolean
Dim inViaDisconnected As Boolean
Dim dirName As String
Dim SysName As String
Private mAutoStartInvoked As Boolean

Private Sub LoadOperators()

    Dim sLine As String

    On Error Resume Next

    Open App.Path & "\operator.csv" For Input As #99

    Do Until EOF(99)
        Line Input #99, sLine

        If Trim(sLine) <> "" Then
            cboOperator.AddItem sLine
        End If
    Loop

    Close #99

End Sub

Private Sub CommandAbsent_Click()
KeyResponse = "ABSENT"
End Sub

Private Sub CommandSerialTest_Click()
    Dim response As Variant
    Dim poduleName As String
    Dim twoByteVersion As Long
    Dim threeByteVersion As Long

    On Error GoTo ErrorHandler

    CommSetup
    response = fSerial(35, 140, 24, 0)
    If response(2) <> 35 Then
        Err.Raise vbObjectError + 520, "CommandSerialTest_Click", _
                  "The serial response address did not match address 35."
    End If
    If response(3) <> 140 Then
        Err.Raise vbObjectError + 521, "CommandSerialTest_Click", _
                  "The serial response command did not match command 140."
    End If

    twoByteVersion = CLng(response(4)) * 256 + CLng(response(5))
    threeByteVersion = CLng(response(3)) * 65536 + twoByteVersion
    Select Case response(4)
        Case 1
            poduleName = "Reflex"
        Case 2
            poduleName = "Mk3 Podule"
        Case 3
            poduleName = "Qontor Mk4 Podule"
        Case Else
            poduleName = "Unknown podule"
    End Select

    AddSerialTestResult poduleName & "; response " & CStr(response(3)) & "," & _
                        CStr(response(4)) & "," & CStr(response(5)) & "; version " & _
                        CStr(threeByteVersion) & " (3-byte), " & _
                        CStr(twoByteVersion) & " (2-byte)"
    Exit Sub

ErrorHandler:
    AddSerialTestResult "Failed: " & Err.Description
End Sub

Private Sub AddSerialTestResult(ByVal resultText As String)
    ListScan.AddItem SERIAL_TEST_PREFIX & " " & resultText
    ListScan.TopIndex = ListScan.ListCount - 1
End Sub

Private Sub RemoveSerialTestResults()
    Dim itemIndex As Long

    For itemIndex = ListScan.ListCount - 1 To 0 Step -1
        If Left$(ListScan.List(itemIndex), Len(SERIAL_TEST_PREFIX)) = SERIAL_TEST_PREFIX Then
            ListScan.RemoveItem itemIndex
        End If
    Next
End Sub

Private Sub CommandBack_Click()
If mPausedAfterStop Then KeyResponse = "BACK"
End Sub

Private Sub CommandCopy_Click()

Dim DestDir As String
Dim fso As Object
On Error GoTo ErrorHandler

If Drive1.ListIndex < 0 Then
    MsgBox "Select a destination before saving the report."
    Exit Sub
End If

If Len(flName) = 0 Or Len(Dir$(flName)) = 0 Then
    Err.Raise vbObjectError + 517, "CommandCopy_Click", "The completed test report could not be found."
End If

Set fso = CreateObject("scripting.FileSystemObject")
DestDir = Drive1.List(Drive1.ListIndex)
UpdateReportNotes
fso.CopyFolder dirName, DestDir, True
AddtoList "Updated report copied successfully to " & DestDir, False, True, True
Exit Sub

ErrorHandler:

AddtoList "Failed to update or copy report: " & Err.Description, False, True, True


End Sub

Private Sub UpdateReportNotes()
    Dim reportContent As String
    Dim notesStart As Long
    Dim notesEnd As Long
    Dim notesOpenTag As Long
    Dim fileNumber As Integer
    Dim tempFileName As String
    Dim fso As Object

    fileNumber = FreeFile
    Open flName For Binary Access Read As #fileNumber
    reportContent = Space$(LOF(fileNumber))
    If Len(reportContent) > 0 Then Get #fileNumber, , reportContent
    Close #fileNumber

    notesStart = InStr(1, reportContent, "<H2>NOTES</H2>", vbTextCompare)
    If notesStart = 0 Then
        Err.Raise vbObjectError + 518, "UpdateReportNotes", "The NOTES section was not found in the completed report."
    End If
    notesOpenTag = InStr(notesStart, reportContent, "<PRE>", vbTextCompare)
    notesEnd = InStr(notesOpenTag + Len("<PRE>"), reportContent, "</PRE>", vbTextCompare)
    If notesOpenTag = 0 Or notesEnd = 0 Then
        Err.Raise vbObjectError + 519, "UpdateReportNotes", "The report's NOTES section is incomplete."
    End If

    reportContent = Left$(reportContent, notesOpenTag + Len("<PRE>") - 1) & _
                    EscapeHtml(TextNotes.text) & _
                    Mid$(reportContent, notesEnd)

    tempFileName = flName & ".tmp"
    fileNumber = FreeFile
    Open tempFileName For Binary Access Write As #fileNumber
    Put #fileNumber, , reportContent
    Close #fileNumber

    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile tempFileName, flName, True
    Kill tempFileName
End Sub

Private Function EscapeHtml(ByVal text As String) As String
    text = Replace(text, "&", "&amp;")
    text = Replace(text, "<", "&lt;")
    text = Replace(text, ">", "&gt;")
    EscapeHtml = text
End Function

Private Sub Drive1_Change()
CommandCopy.Enabled = True

End Sub

Private Sub RefreshDriveList()
    Dim fso As Object
    Dim drive As Object
    Dim reportPath As String
    Dim selectedPath As String
    Dim i As Integer

    If Drive1.ListIndex >= 0 Then selectedPath = Drive1.List(Drive1.ListIndex)
    Drive1.Clear
    Set fso = CreateObject("Scripting.FileSystemObject")

    For Each drive In fso.Drives
        If drive.IsReady Then Drive1.AddItem drive.DriveLetter & ":\"
    Next

    reportPath = Trim$(strGetINI(gstrINIFile, "server", "reportpath", ""))
    If Len(reportPath) >= 2 Then
        If Left$(reportPath, 1) = """" And Right$(reportPath, 1) = """" Then
            reportPath = Mid$(reportPath, 2, Len(reportPath) - 2)
        End If
    End If

    If Len(reportPath) > 0 Then
        For i = 0 To Drive1.ListCount - 1
            If StrComp(Drive1.List(i), reportPath, vbTextCompare) = 0 Then Exit For
        Next
        If i = Drive1.ListCount Then Drive1.AddItem reportPath
    End If

    If Len(selectedPath) > 0 Then
        For i = 0 To Drive1.ListCount - 1
            If StrComp(Drive1.List(i), selectedPath, vbTextCompare) = 0 Then
                Drive1.ListIndex = i
                Exit Sub
            End If
        Next
    End If

    If Drive1.ListCount > 0 Then Drive1.ListIndex = 0
End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
   'The key KeyCode is pressed now...
   keys(KeyCode) = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
   'The key KeyCode is NOT pressed now...
   keys(KeyCode) = False
End Sub


Private Sub ListScan_Click()
    Dim itemHeightPixels As Long
    Dim itemHeightTwips As Long
    Dim visibleRows As Long
    Dim lastVisible As Long
    Dim topRow As Long

    If ListScan.ListIndex < 0 Or ListScan.ListCount = 0 Then Exit Sub
    If Left$(ListScan.List(ListScan.ListIndex), Len(SERIAL_TEST_PREFIX)) = SERIAL_TEST_PREFIX Then
        If iTestIndex >= 0 And iTestIndex < ListScan.ListCount Then
            ListScan.ListIndex = iTestIndex
        End If
        Exit Sub
    End If
    iTestIndex = ListScan.ListIndex

    itemHeightPixels = SendMessage(ListScan.hwnd, LB_GETITEMHEIGHT, 0, 0)
    If itemHeightPixels <= 0 Then Exit Sub

    itemHeightTwips = Me.ScaleY(itemHeightPixels, vbPixels, vbTwips)
    If itemHeightTwips <= 0 Then Exit Sub
    visibleRows = ListScan.Height \ itemHeightTwips
    If visibleRows <= 0 Then Exit Sub

    lastVisible = ListScan.TopIndex + visibleRows - 1
    If ListScan.ListIndex > lastVisible - LOOKAHEAD Then
        topRow = ListScan.ListIndex - (visibleRows - 1 - LOOKAHEAD)
        If topRow < 0 Then topRow = 0
        ListScan.TopIndex = topRow
    End If
End Sub

Private Function DisplayTestStatus(ByVal statusCode As String) As String
    Select Case statusCode
        Case "U"
            DisplayTestStatus = "Untested  "
        Case "A"
            DisplayTestStatus = "Absent    "
        Case "F"
            DisplayTestStatus = "Failed    "
        Case "P"
            DisplayTestStatus = "Passed    "
        Case Else
            DisplayTestStatus = statusCode
    End Select
End Function

Private Function FormatScanRow(ByVal statusCode As String, ByVal address As String, ByVal firmwareVersion As String, ByVal Description As String) As String
    Dim hdc As Long
    Dim header As String
    Dim addressColumn As Long
    Dim firmwareColumn As Long
    Dim descriptionColumn As Long
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    On Error GoTo ErrorHandler
    header = Label4.Caption
    addressColumn = InStr(1, header, "Address", vbTextCompare)
    firmwareColumn = InStr(1, header, "Firmware ver.", vbTextCompare)
    descriptionColumn = InStr(1, header, "Description", vbTextCompare)
    If addressColumn = 0 Or firmwareColumn = 0 Or descriptionColumn = 0 Then
        Err.Raise vbObjectError + 513, "FormatScanRow", "The ListScan column heading is missing a required column name."
    End If

    hdc = GetDC(ListScan.hwnd)
    If hdc = 0 Then
        Err.Raise vbObjectError + 514, "FormatScanRow", "Unable to measure the ListScan font."
    End If

    FormatScanRow = PadScanTextToColumn(" " & DisplayTestStatus(statusCode), Left$(header, addressColumn - 1), hdc) & _
                    Trim$(address)
    FormatScanRow = PadScanTextToColumn(FormatScanRow, Left$(header, firmwareColumn - 1), hdc) & _
                    firmwareVersion
    FormatScanRow = PadScanTextToColumn(FormatScanRow, Left$(header, descriptionColumn - 1), hdc) & _
                    Description
    Call ReleaseDC(ListScan.hwnd, hdc)
    Exit Function

ErrorHandler:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    If hdc <> 0 Then Call ReleaseDC(ListScan.hwnd, hdc)
    Err.Raise errorNumber, errorSource, errorDescription
End Function

Private Function PadScanTextToColumn(ByVal text As String, ByVal headerPrefix As String, ByVal hdc As Long) As String
    Dim textExtent As TTextExtent
    Dim targetExtent As TTextExtent

    If GetTextExtentPoint32(hdc, headerPrefix, Len(headerPrefix), targetExtent) = 0 Then
        Err.Raise vbObjectError + 515, "PadScanTextToColumn", "Unable to measure a ListScan column heading."
    End If
    If GetTextExtentPoint32(hdc, text, Len(text), textExtent) = 0 Then
        Err.Raise vbObjectError + 516, "PadScanTextToColumn", "Unable to measure ListScan row text."
    End If

    Do While textExtent.cx < targetExtent.cx
        text = text & " "
        If GetTextExtentPoint32(hdc, text, Len(text), textExtent) = 0 Then
            Err.Raise vbObjectError + 516, "PadScanTextToColumn", "Unable to measure ListScan row text."
        End If
    Loop
    PadScanTextToColumn = text
End Function

Private Sub LoadInTestData(sFileNameAddressLUT As String)
Dim X As Integer
Dim Y As Integer
Dim d As String
    
    
On Error GoTo ErrorHandler
    
    Open App.Path & sFileNameAddressLUT For Input As 1
    For Y = 0 To 9
            Input #1, d
    Next
    Do Until EOF(1)
        Input #1, X
        For Y = 0 To 7
            Input #1, TestList(X, Y)
        Next
        Input #1, fwVers(X)
    Loop
    Close #1
Exit Sub
ErrorHandler:

MsgBox "Error opening addresses.csv"
    
End Sub

Private Sub CommandStop_Click()
If mPausedAfterStop Then
    KeyResponse = "FINISH"
Else
    mStopRequested = True
    KeyResponse = "STOP"
End If
End Sub

Private Function HasUntestedMotors() As Boolean
    Dim testIndex As Integer
    Dim address As Integer

    For testIndex = 0 To mScannedTestCount - 1
        address = NewTestIndex(testIndex)
        If TestListPassFail(address) = "U" Then
            HasUntestedMotors = True
            Exit Function
        End If
    Next
End Function

Private Function PauseForStop() As Boolean
    mPausedAfterStop = True
    CommandBack.Visible = True
    CommandNext.Visible = False
    CommandStop.Caption = "Finish"
    CommandStop.Visible = True
    ListScan.Enabled = False
    CommandAbsent.Visible = False
    AddtoList "Testing paused. Click Back to continue, or Stop again to finish the report.", True, True, True

    KeyResponse = ""
    Do While KeyResponse = ""
        DoEvents
    Loop

    PauseForStop = (KeyResponse = "BACK")
    mPausedAfterStop = False
    mStopRequested = False
    KeyResponse = ""
    CommandBack.Visible = False
    CommandStop.Caption = "Pause"
    CommandAbsent.Visible = False
End Function







Private Sub SysInfo1_DeviceArrival(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
RefreshDriveList

End Sub


Private Sub SysInfo1_DeviceRemoveComplete(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
RefreshDriveList

End Sub

Private Sub TimerIntWiz_Timer()
Dim chain As Byte
Dim v As Variant
    If CheckEnableIntWiz.Value = 0 Then Exit Sub
    
    v = fPassThrough(6, 128, 0, 1) ' chain status
    If v(1) = 0 Then
        chain = v(4)
        If (chain And 1) = 1 Then LineInter(5).BorderColor = &H80000008 Else LineInter(5).BorderColor = &H8000000A
        If (chain And 4) = 4 Then LineInter(0).BorderColor = &H80000008 Else LineInter(0).BorderColor = &H8000000A
        If (chain And 8) = 8 Then LineInter(1).BorderColor = &H80000008 Else LineInter(1).BorderColor = &H8000000A
        If (chain And 16) = 16 Then LineInter(2).BorderColor = &H80000008 Else LineInter(2).BorderColor = &H8000000A
        If (chain And 64) = 64 Then LineInter(3).BorderColor = &H80000008 Else LineInter(3).BorderColor = &H8000000A
        If (chain And 128) = 128 Then LineInter(4).BorderColor = &H80000008 Else LineInter(4).BorderColor = &H8000000A
        If (chain And 2) = 2 Then
            LineInter(6).BorderColor = &H80000008
            LineInter(7).BorderColor = &H80000008
            LineInter(8).BorderColor = &H80000008
        Else
            LineInter(6).BorderColor = &H8000000A
            LineInter(7).BorderColor = &H8000000A
            LineInter(8).BorderColor = &H8000000A
        End If
    Else
        ' this is where we set a flag to tell the user to exit the program
        inViaDisconnected = True   ' disconnect detected
    End If
    
End Sub



Private Sub AddtoList(Words As String, Clr As Boolean, NwLine As Boolean, Slw As Boolean)
Dim currentText As String

If Clr Then
    currentText = Words
Else
    currentText = TextMessage.text
    If NwLine Then currentText = currentText & vbNewLine
    currentText = currentText & Words
End If
TextMessage.text = currentText
TextMessage.SelStart = Len(TextMessage.text)


End Sub
Function TimeDelay(Delay As Double)
  Dim Start As Double
  Dim elapsed As Double

  Start = Timer
  Do
    DoEvents
    Sleep 1
    elapsed = Timer - Start
    If elapsed < 0 Then elapsed = elapsed + 86400
  Loop While elapsed < Delay
End Function


Private Function CheckSerialNumber() As Boolean
Dim Snum As String
Dim X As Integer
Dim Cnum As Byte
Dim ValidSerial As Boolean

    ValidSerial = False
    Snum = TextSerialNumber.text
    If Len(Snum) = 6 Then
        ValidSerial = True
        For X = 1 To 6
            Cnum = CByte(Asc(Mid(Snum, X, 1)))
            If Cnum < 48 Then ValidSerial = False
            If Cnum > 122 Then ValidSerial = False
            If (Cnum > 57) And (Cnum < 65) Then ValidSerial = False
            If (Cnum > 90) And (Cnum < 97) Then ValidSerial = False
        Next
        
    End If
    CheckSerialNumber = ValidSerial
        
End Function
Private Function reformatSerial(sSerial As String) As String
Dim Snum As String
Dim sNewSnum As String
Dim X As Integer
Dim Cnum As Byte
Dim ValidSerial As Boolean
    sNewSnum = ""
    Snum = TextSerialNumber.text
    If Len(Snum) = 6 Then
        For X = 1 To 6
            Cnum = CByte(Asc(Mid(Snum, X, 1)))
            If (Cnum > 96) And (Cnum < 123) Then Cnum = Cnum - 32
            sNewSnum = sNewSnum & Chr(Cnum)
        Next
        
    End If
    reformatSerial = sNewSnum

End Function

Private Sub Label1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton Then
        Call ReleaseCapture
        Call SendMessage(Me.hwnd, WM_NCLBUTTONDOWN, HTCAPTION, 0)
    End If
End Sub

Private Sub CommandExit_Click()
'Call CleanClose
'Close #1
Unload Me

End Sub

Private Sub CommandNext_Click()
KeyResponse = "NEXT"

End Sub

Private Sub CommandNo_Click()
KeyResponse = "NO"

End Sub

Private Sub StartTest()

Dim v As Variant
Dim OkCan

On Error GoTo ErrorHandler

    If USBorSerial = False Then Exit Sub
    
    v = fPassThrough(6, 137, 0, 0)  ' find out of we are connected
    Do Until v(1) = 0
        v = fPassThrough(6, 137, 0, 0)  ' find out of we are connected
        If v(1) <> 0 Then OkCan = MsgBox("Switch on and connect the system", vbOKCancel)
        If OkCan = 2 Then Exit Do
    Loop
    If v(1) <> 0 Then Exit Sub
    
    inViaDisconnected = False
    CommandExit.Visible = False
    Label3.Visible = True
    cboOperator.Visible = True
    cboOperator.SetFocus
    AddtoList "Enter operator ID in the box provided.", True, False, True
    Do While cboOperator.text = ""
        DoEvents
    Loop
        writeINI gstrINIFile, "Operator", "Last", cboOperator.text
    
    AddtoList "Enter " & SysName & " serial number in the box provided.", False, True, True
    CommandNext.Caption = "Scan"
    AddtoList "Then click Scan.", False, True, True
    Label2.Visible = True
    TextSerialNumber.Visible = True
NaughtyGoto:
    Do While CheckSerialNumber = False
    DoEvents
    Loop
    
    CommandNext.Visible = True
    
    KeyResponse = ""
        Do Until KeyResponse = "NEXT"
            DoEvents
        Loop
    'Loop
        'AddtoList "Serial number format incorrect - please try again",true
    If CheckSerialNumber = False Then
        TextSerialNumber.SetFocus
        TextSerialNumber.text = ""
        AddtoList "Invalid serial number.", True, True, True
        AddtoList "Enter " & SysName & " serial number in the box provided.", False, True, True
        CommandNext.Caption = "Scan"
        AddtoList "Then click Scan.", False, True, True
        GoTo NaughtyGoto
    End If
    TextSerialNumber.text = reformatSerial(TextSerialNumber.text)
    TextSerialNumber.Enabled = False
    cboOperator.Enabled = False
    
    dirName = App.Path & "\TestData"
    If (Dir$(dirName & "\nul") = "") Then  ' folder doesn't exist
        MkDir dirName
    End If
    
    dirName = App.Path & "\TestData\" & TextSerialNumber
    If (Dir$(dirName & "\nul") = "") Then  ' folder doesn't exist
        MkDir dirName
    End If
    
    flName = dirName & "\" & SysName & "SystemTest " & TextSerialNumber.text '& ".htm"
    Dim inc As Integer
    inc = 1
    Do While Dir(flName & "*") <> ""
        flName = dirName & "\" & SysName & "SystemTest " & TextSerialNumber.text & "_" & Str(inc) '& ".htm"
        inc = inc + 1
    Loop
    flName = flName & ".htm"
    Open flName For Output As 1
    mReportOpen = True
    Print #1, "<html><head><TITLE>" & SysName & " electromechanical system test report</TITLE></head><body>"
    Print #1, "<H1>" & SysName & " electromechanical system test report</TITLE></H1>"
    Print #1, "<H2>" & SysName & " serial number: " & TextSerialNumber.text & "</H2>"
    Print #1, "<P><a href=""#SUMMARY"">Test summary</a>"
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    Print #1, "<P><b>" & flName & "</b><br>"
    Print #1, "<b>Test software version:</b> " & fwVersion & "<br>"
    Print #1, "<b>Operator:</b> ", " " & cboOperator.text & "<br>"
    Print #1, "<b>Date:</b> ", " " & Date & "<br>"
    Print #1, "<b>Time:</b> ", " " & Time & "</P>"
    TestProgress = 3
    Success = True
    Aborted = False
    Call RunTest

Exit Sub
ErrorHandler:
If Err = 76 Then MkDir (App.Path & "\TestData")
AddtoList "Test data folder created. Enter the operator and serial number to continue.", False, True, True
CommandNext.Visible = False
CommandExit.Visible = True

End Sub
Private Sub RunTest()
Dim flName2 As String

On Error GoTo ErrorHandler

    Aborted = False
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    DoEvents
    If inViaScan = 0 Then  ' no hardware found so nothing to test
        AddtoList "No hardware found.  Seek advice from your supervisor.", False, True, True
        Aborted = True
        GoTo Abort
    End If
    
    CommandNext.Caption = "Test"
    CommandNext.Visible = True
    CommandStop.Visible = True
    AddtoList "Click TEST to test the selected item or click ABSENT to remove the selected item from the test. Select an item if necessary.", False, True, True
    iTestIndex = 0
    ListScan.ListIndex = iTestIndex



Dim ThisTest As Integer
Dim thisTestPassed As Boolean
Dim testFinished As Boolean
Dim TstLstStg As String
    testFinished = False
    Do Until testFinished               '(iTestIndex = ListScan.ListCount)
        CommandNext.Visible = True
        CommandStop.Visible = True
        CommandYes.Visible = False
        CommandNo.Visible = False
        KeyResponse = ""
        ListScan.Enabled = True
        CommandAbsent.Visible = True
        Do While KeyResponse = ""
            DoEvents
            If inViaDisconnected = True Then Exit Do   ' disconnect detected
        Loop
        CommandAbsent.Visible = False
        If mStopRequested Then
            If HasUntestedMotors() Then
                If PauseForStop() Then
                    iTestIndex = ListScan.ListIndex
                    GoTo ContinueTestLoop
                Else
                    Aborted = True
                    Exit Do
                End If
            Else
                Exit Do
            End If
        End If
        If KeyResponse = "STOP" Then Exit Do
        If inViaDisconnected = True Then Exit Do   ' disconnect detected

        ListScan.Enabled = False
        
        ListScan.ListIndex = iTestIndex
        ThisTest = NewTestIndex(iTestIndex)
        thisTestPassed = True
        If KeyResponse = "ABSENT" Then
            If TestListPassFail(ThisTest) = "A" Then
                TestListPassFail(ThisTest) = "U"
                AddtoList TestList(ThisTest, 0) & " set to untested", True, True, True
            Else
                TestListPassFail(ThisTest) = "A"
                AddtoList TestList(ThisTest, 0) & " set to absent", True, True, True
            End If
        End If
    If (TestListPassFail(ThisTest) <> "A" And KeyResponse <> "ABSENT") Then
        Print #1, "<HR SIZE=4 WIDTH=""100%"">"
        
        Select Case TestList(ThisTest, 1)
        Case "slit"
            If TestSlit(ThisTest) = False Then thisTestPassed = False
        Case "futaba"
            If TestFutaba(ThisTest) = False Then thisTestPassed = False
        Case "shutter"
            If TestShutter() = False Then thisTestPassed = False
        Case "interlock"
            If TestInterlock(ThisTest) = False Then thisTestPassed = False
        Case "motor"
            If TestMotor(ThisTest) = False Then thisTestPassed = False
        Case "interlock"
            If TestInterlock(ThisTest) = False Then thisTestPassed = False
        Case "pod lamps"
            If TestPodLamps() = False Then thisTestPassed = False
        Case "filter wheel"
            If TestfWheel(ThisTest) = False Then thisTestPassed = False
        Case Else
            thisTestPassed = False
        End Select
        If mStopRequested Then
            TestListPassFail(ThisTest) = "U"
        ElseIf thisTestPassed = False Then
            Success = False
            TestListPassFail(ThisTest) = "F" ' for failed
            Print #1, "<P>" & TestList(ThisTest, 0) & " test failed</P>"
        Else
            TestListPassFail(ThisTest) = "P" ' for passed
            Print #1, "<P>" & TestList(ThisTest, 0) & " test passed</P>"
        End If
    End If
        ListScan.List(iTestIndex) = FormatScanRow(TestListPassFail(ThisTest), CStr(ThisTest), ScannedFirmware(ThisTest), TestList(ThisTest, 0))

        If mStopRequested Then
            If PauseForStop() Then
                iTestIndex = ListScan.ListIndex
                GoTo ContinueTestLoop
            Else
                Aborted = True
                Exit Do
            End If
        End If
        
        iTestIndex = iTestIndex + 1
        'AddtoList "Click STOP to end the test, click NEXT to continue testing or click ABSENT to remove the selected item from the test. Select an item if necessary.", True, True, False
        AddtoList "Click TEST to test the selected item or click ABSENT to remove the selected item from the test or click STOP to end the test. Select an item if necessary.", True, True, False
        If iTestIndex = mScannedTestCount Then
            iTestIndex = 0
            If HasUntestedMotors() Then
                CommandStop.Caption = "Pause"
            Else
                CommandStop.Caption = "Stop"
            End If
        End If
        ListScan.ListIndex = iTestIndex
ContinueTestLoop:
    Loop
Abort:
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
Dim X As Integer
    Success = False
    For X = 0 To 255    ' first check that something passed otherwise call it a fail
        If TestListPassFail(X) = "P" Then Success = True
    Next
    For X = 0 To 255
        If TestListPassFail(X) = "F" Then Success = False
    Next


    
    Print #1, "<H2><a name=""SUMMARY"">Test summary</a></H2>"
    
    If inViaDisconnected = True Then   ' disconnect detected
        AddtoList "The system has been disconnected or switched off.  Exit and restart software.", True, True, False
        Aborted = True
    End If
    If Aborted = True Then
        Print #1, "<P><B>Test aborted</B></P>"
        AddtoList "Test aborted.", False, True, True
        flName2 = Mid(flName, 1, (Len(flName) - 4)) & "-aborted.htm"

    ElseIf Success = True Then
        Print #1, "<P><B>Test Completed: Test passed</B></P>"
        AddtoList "Test completed: PASSED", True, True, True
        flName2 = Mid(flName, 1, (Len(flName) - 4)) & "-passed.htm"

    Else
        Print #1, "<P><B>Test Completed: Test failed</B></P>"
        AddtoList "Test completed: FAILED - Diagnose failure and repeat test", True, True, True
        flName2 = Mid(flName, 1, (Len(flName) - 4)) & "-failed.htm"
    End If
    ' create summary report
    Print #1, "<TABLE BORDER = 1><TH>Address</TH><TH>Stage</TH><TH>Test result</TH></TR>"

    For X = 0 To 255
        If TestListPassFail(X) = "F" Then Print #1, "<TR><TD>" & Str(X) & "</TD><TD>" & TestList(X, 0) & "</TD><TD><font color=#FF0000>Failed</font></TD></TR>"
        If TestListPassFail(X) = "P" Then Print #1, "<TR><TD>" & Str(X) & "</TD><TD>" & TestList(X, 0) & "</TD><TD><font color=#008000>Passed</font></TD></TR>"
        If TestListPassFail(X) = "U" Then Print #1, "<TR><TD>" & Str(X) & "</TD><TD>" & TestList(X, 0) & "</TD><TD><font color=#FF0000>Untested</font></TD></TR>"
        If TestListPassFail(X) = "A" Then Print #1, "<TR><TD>" & Str(X) & "</TD><TD>" & TestList(X, 0) & "</TD><TD>Absent</TD></TR>"
    Next
    Print #1, "</TABLE>"
    
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    Print #1, "<H2>NOTES</H2>"
    Print #1, "<PRE>" & TextNotes.text & "</PRE>"
    Print #1, "<HR SIZE=4 WIDTH=""100%""></html>"
    Print #1, "<P><B>Signed by operator ........................................</B></P>"
    Close #1
    mReportOpen = False
    Name flName As flName2      ' rename file as appropriate
    flName = flName2            ' replace stored file name
    CommandStop.Visible = False
    CommandBack.Visible = False
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandBack.Visible = True
    CommandExit.Visible = True
    CommandCopy.Visible = True
    CommandCopy.Enabled = True
    Drive1.Visible = True
    
    AddtoList "To save the latest report and notes, insert the memory stick or select a network destination, then click ""Save Report"".", False, True, True

Exit Sub
ErrorHandler:

MsgBox "Software fault - alert your supervisor"


End Sub
Private Function TestPodLamps() As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim n As Boolean
    CommandYes.Visible = True
    CommandNo.Visible = True
    CommandNext.Visible = False
    CommandStop.Visible = True
    TestPodLamps = True   ' PASS = TRUE

    sWhatMotor = "Testing podule lamps"
    AddtoList sWhatMotor, True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    v = fPassThrough(45, 151, 2, 255)    ' WLI full brightness
    AddtoList "Is the white light illumination switched on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "White light illumination passed.<BR>"
    Else
        TestPodLamps = False
        Print #1, "White light illumination failure.<BR>"
    End If
    v = fPassThrough(45, 151, 2, 0)    ' WLI full brightness
    v = fPassThrough(45, 151, 1, 1)    ' WLC full brightness
    AddtoList "Is the white light calibration switched on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "White light calibration passed.<BR>"
    Else
        TestPodLamps = False
        Print #1, "White light calibration failure.<BR>"
    End If
    v = fPassThrough(45, 151, 1, 0)    ' WLI full brightness
    v = fPassThrough(45, 151, 3, 1)    ' WLC full brightness
    AddtoList "Is the neon calibration switched on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "   White neon calibration passed.<BR>"
    Else
        TestPodLamps = False
        Print #1, "   White neon calibration failure.<BR>"
    End If
    v = fPassThrough(45, 151, 3, 0)    ' WLC full brightness
    
    If TestPodLamps = False Then
        AddtoList "Podule lamp test failed.", True, True, True
    Else
        AddtoList "Podule lamp test passed.", True, True, True
    End If
    TimeDelay (2)
    
End Function
Private Function TestInterlock(ThisTest As Integer) As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim n As Boolean
Dim shutterSkipped As Boolean
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandStop.Visible = True
    ' shutter must be tested first
    TestInterlock = True   ' PASS = TRUE
    If mSkipShutterTest Then
        shutterSkipped = True
        AddtoList "WARNING: laser shutter test skipped by configuration. Remaining interlock checks will run, but this test cannot pass.", True, True, True
        Print #1, "<P>WARNING: laser shutter test skipped by configuration. Interlock test cannot pass.</P>"
    ElseIf TestShutter() = False Then
        TestInterlock = False
        Exit Function
    End If
    CommandNext.Visible = False
    sWhatMotor = "Testing " & TestList(ThisTest, 0)
    AddtoList sWhatMotor & ". The interlock chain will now be tested automatically. Switch the four laser switches to the up position.", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    
    If TestRelay(0, 0) <> 0 Then TestInterlock = False
    If TestRelay(0, 170) <> 0 Then TestInterlock = False
    If TestRelay(170, 0) <> 0 Then TestInterlock = False
    If TestRelay(170, 170) <> 15 Then TestInterlock = False
    If TestInterlock = False Then
        AddtoList "relay test failure. Test aborted.", False, True, True
        Print #1, "   Relay test failure<BR>"
        TimeDelay (2)
        Exit Function
    End If
    AddtoList "relay test passed.", False, True, True
    Print #1, "   Relay test passed<BR>"
    TimeDelay (1)
    AddtoList "Disconnect the three FOP connectors and open the system door or remove the override. ", False, True, True
    AddtoList "Open the class 1 door if present, otherwise unplug the class 1 override.  Unplug the EXT interlock plug.", False, False, True
    AddtoList " The interlock chain diagram can be used as a guide.", False, False, True
    KeyResponse = ""
    Do While TestChain <> 0
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function
    
    AddtoList "Reconnect FOP1", False, True, True
    KeyResponse = ""
    Do While TestChain <> 4
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function
    
    AddtoList "Reconnect FOP2", False, True, True
    KeyResponse = ""
    Do While TestChain <> 12
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function
    
    AddtoList "Reconnect FOP3", False, True, True
    KeyResponse = ""
    Do While TestChain <> 28
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function
    
    AddtoList "Close the system door or replace the override.", False, True, True
    KeyResponse = ""
    Do While TestChain <> 92
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function
    
    AddtoList "Close the class 1 door if present, otherwise reconnect class 1 override plug.", False, True, True
    KeyResponse = ""
    Do While TestChain <> 220
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function

    AddtoList "Reconnect EXT interlock override plug.", False, True, True
    KeyResponse = ""
    Do While TestChain <> 221
        DoEvents
        If KeyResponse = "STOP" Then
            TestInterlock = False
            Exit Do
        End If
    Loop
    If TestInterlock = False Then Exit Function
    
    n = TestRelay(170, 170) ' enable relays
    AddtoList "Interlock chain test complete", False, True, True
    Print #1, "Interlock chain test complete<BR>"
    TimeDelay (2)
    ' now test for a class 1 chamber
    Dim c1
    AddtoList "Class 1 chamber tests", True, True, True
    c1 = 0
    Do Until c1 = vbCancel
        v = fPassThrough(6, 128, 0, 1) ' check peripherals
        If (v(5) And 8) = 8 Then
            Exit Do ' there's a class 1 chamber
        Else
            c1 = MsgBox("Class 1 chamber not detected.  If there is a class 1 chamber, ensure it is plugged in and click retry, otherwise click cancel", vbRetryCancel, "Class 1 test")
        End If
    Loop
    
'    v = fPassThrough(6, 128, 0, 1) ' check peripherals
    If (v(5) And 8) = 8 Then ' there's a class 1 chamber
        v = fPassThrough(7, 0, 12, 0) ' open shutter
        v = fPassThrough(6, 133, 0, 32) ' open shutter
        Print #1, "Class 1 chamber tests<BR>"
        CommandNext.Visible = True
        AddtoList "Observe on the class 1 chamber that the two green LEDs are on and that the red LED is flashing. Click next if correct, otherwise click STOP.", False, True, True
        KeyResponse = ""
        Do While KeyResponse = ""
            DoEvents
        Loop
        If KeyResponse = "STOP" Then
                TestInterlock = False
                Print #1, "   class 1 LED failure.<BR>"
                Exit Function
        End If
        v = fPassThrough(6, 133, 0, 0) ' open shutter
        AddtoList "Press the Class 1 chamber button and quickly open the door. ", False, True, True
        AddtoList "observe that the shutter closes, the door opens freely and the chamber light comes on. Click next if correct, otherwise click STOP.", False, False, True
        KeyResponse = ""
        Do While KeyResponse = ""
            DoEvents
        Loop
        If KeyResponse = "STOP" Then
                Print #1, "   class 1 door release/white light failure.<BR>"
                TestInterlock = False
                Exit Function
        End If
    Else
        AddtoList "No class 1 chamber detected", False, True, True
        Print #1, "No class 1 chamber present<BR>"
    End If
    If shutterSkipped Then
        TestInterlock = False
        AddtoList "INTERLOCK TEST INCOMPLETE - NOT PASSED: laser shutter test was skipped.", False, True, True
        Print #1, "<P>INTERLOCK TEST INCOMPLETE - NOT PASSED: laser shutter test was skipped.</P>"
    Else
        AddtoList "Interlock tests passed.", False, True, True
    End If
    TimeDelay (2)
    
    
endTestInt:

End Function
Private Function TestRelay(r1 As Byte, r2 As Byte) As Byte
Dim v As Variant
    v = fPassThrough(6, 130, r1, r2) ' disable relays
    Call TimeDelay(0.1)
    v = fPassThrough(6, 132, 0, 0) ' check bits
    TestRelay = v(4) And 15

End Function
Private Function TestChain() As Byte
Dim v As Variant
    v = fPassThrough(6, 128, 0, 1) ' chain status
    TestChain = v(4) And 253
End Function

Private Function TestShutter() As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer

'    Print #1, sWhatMotor
    CommandYes.Visible = False
    CommandNo.Visible = False

    TestShutter = True   ' PASS = TRUE
    CommandNext.Visible = False
    CommandStop.Visible = True
    
    sWhatMotor = "Testing laser shutter"
    AddtoList sWhatMotor & ". The laser shutter will be calibrated by the interlock board and the closed position will be reported back. ", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    AddtoList "Calibrating shutter...", False, True, True
    v = fPassThrough(7, 142, 0, 0)
    TimeDelay (2)
    v(4) = 224
    Do Until ((v(4) And 224) = 0)
        v = fPassThrough(6, 128, 0, 0)
    Loop
    v = fPassThrough(7, 140, 6, 7)
    PosVal = v(4) * 256 + v(5)
    If PosVal > 5050 Or PosVal < 4100 Then
        TestShutter = False   ' PASS = TRUE
        AddtoList "Shutter calibration failed (returned " & Str(PosVal) & ")", False, True, True
        Print #1, "   Failed calibration (returned " & Str(PosVal) & ")<BR>"

    Else
        AddtoList "Shutter closed position is " & Str(PosVal), False, True, True
        Print #1, "   Closed position " & Str(PosVal) & "<BR>"
' for v0.18 need to check that the shutter is still closed after the power goes off
' So wait 2 seconds and then read switch position
        TimeDelay (2) ' wait for a bit
        v = fPassThrough(6, 128, 0, 0) ' query the shutter switch
        If (v(4) And 2) = 0 Then   ' if the shutter
            TestShutter = False   ' PASS = TRUE
            AddtoList "Shutter failed - switch contacts are open circuit after calibration", False, True, True
            Print #1, "   Shutter failed - switch contacts are open circuit after calibration. <BR>"
        End If
'       This is where the shutter current test should go
    End If
    TimeDelay (2)
    AddtoList "Click next.", False, True, True
    CommandNext.Visible = True
    KeyResponse = ""
    Do While KeyResponse = ""
        DoEvents
    Loop
'    If KeyResponse = "STOP" Then
'        TestInterlock = False
'        Exit Function
'    End If
End Function
Private Function TestSlit(ThisTest As Integer) As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer

    TestSlit = True   ' PASS = TRUE
    CommandNext.Visible = False
    sWhatMotor = "Testing " & TestList(ThisTest, 0)
    AddtoList sWhatMotor & ". If the slit assembly fails to operate or exhibits unusual behavior then click PAUSE to abort the test.", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    AddtoList "referencing slit master...", False, True, True
    If RefMotor(CByte(ThisTest)) Then
        AddtoList "Passed.", False, False, True
        Print #1, "   Passed master referencing.<BR>"
    Else
        AddtoList "Failed.", False, False, True
        Print #1, "   Failed master referencing.<BR>"
        TestSlit = False   ' PASS = TRUE
    End If
    
    If TestSlit = False Then GoTo EndSlitTest
    AddtoList "referencing slit slave...", False, True, True
    If RefMotor(CByte(ThisTest) + 1) Then
        AddtoList "Passed.", False, False, True
        Print #1, "   Passed slave referencing.<BR>"
    Else
        AddtoList "Failed.", False, False, True
        Print #1, "   Failed slave referencing.<BR>"
        TestSlit = False   ' PASS = TRUE
    End If
    
    If TestSlit = False Then GoTo EndSlitTest
    PosVal = Int(Val(TestList(ThisTest, 4)))
    AddtoList "moving slave to " & Str(PosVal) & "...", False, True, True
    If MoveMotor(CByte(ThisTest) + 1, PosVal) Then
        AddtoList "Passed.", False, False, True
        Print #1, "   Passed slave move to " & Str(PosVal) & "<BR>"
    Else
        AddtoList "Failed.", False, False, True
        Print #1, "   Failed slave move to " & Str(PosVal) & " <BR>"
        TestSlit = False   ' PASS = TRUE
    End If
    
    If TestSlit = False Then GoTo EndSlitTest
    PosVal = Int(Val(TestList(ThisTest, 4))) - 100
    AddtoList "moving master to " & Str(PosVal) & "...", False, True, True
    If MoveMotor(CByte(ThisTest), PosVal) Then
        AddtoList "Passed.", False, False, True
        Print #1, "   Passed master move to " & Str(PosVal) & "<BR>"
    Else
        AddtoList "Failed.", False, False, True
        Print #1, "   Failed master move to " & Str(PosVal) & "<BR>"
        TestSlit = False   ' PASS = TRUE
    End If
    
    If TestSlit = False Then GoTo EndSlitTest
    PosVal = Int(Val(TestList(ThisTest, 5))) - 1000
    AddtoList "moving master to " & Str(PosVal) & "...", False, True, True
    If MoveMotor(CByte(ThisTest), PosVal) Then
        AddtoList "Passed.", False, False, True
        Print #1, "   Passed master move to " & Str(PosVal) & "<BR>"
    Else
        AddtoList "Failed.", False, False, True
        Print #1, "   Failed master move to " & Str(PosVal) & "<BR>"
        TestSlit = False   ' PASS = TRUE
    End If
    
    If TestSlit = False Then GoTo EndSlitTest
    PosVal = Int(Val(TestList(ThisTest, 5)))
    AddtoList "moving slave to " & Str(PosVal) & "...", False, True, True
    If MoveMotor(CByte(ThisTest) + 1, PosVal) Then
        AddtoList "Passed.", False, False, True
        Print #1, "   Passed slave move to " & Str(PosVal) & "<BR>"
    Else
        AddtoList "Failed.", False, False, True
        Print #1, "   Failed slave move to " & Str(PosVal) & "<BR>"
        TestSlit = False   ' PASS = TRUE
    End If
    'AddtoList "Click next.", False, True, True

EndSlitTest:

        
        

End Function

Private Function TestFutaba(ThisTest As Integer) As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim Start
Dim testnotfinished As Boolean

    TestFutaba = False   ' PASS = TRUE
    CommandNext.Visible = False
    sWhatMotor = "Testing " & TestList(ThisTest, 0)
    AddtoList sWhatMotor & ". The assembly will be moved between two positions and should not collide with any other object. If the futaba assembly operates as expected then click YES, otherwise click NO.", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    testnotfinished = True
    CommandYes.Visible = True
    CommandNo.Visible = True
    
    ' loop between two futaba positions with a 1 second delay between
    Do While testnotfinished
    
        Start = Timer    ' Set start time.
        PosVal = Int(Val(TestList(ThisTest, 3)))
        Finished = MoveMotor(CByte(ThisTest), PosVal)
        Do While Timer < Start + 1
            DoEvents    ' Yield to other processes.
'            If KeyResponse = "STOP" Then Exit Do
        Loop
        DoEvents
        If KeyResponse <> "" Then Exit Do
        Start = Timer    ' Set start time.
        PosVal = Int(Val(TestList(ThisTest, 4)))
        Finished = MoveMotor(CByte(ThisTest), PosVal)
        Do While Timer < Start + 1
            DoEvents    ' Yield to other processes.
 '           If KeyResponse = "STOP" Then Exit Do
        Loop
        DoEvents
        If KeyResponse <> "" Then Exit Do
    Loop
    If KeyResponse = "YES" Then TestFutaba = True
    
    'AddtoList "Click next.", False, True, True

End Function

Private Function TestfWheel(ThisTest As Integer) As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim FindSwitchMoveSize As Integer
Dim GotSwitchEvent As Boolean
    
    TestfWheel = True   ' PASS = TRUE
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandStop.Visible = False
    
    sWhatMotor = "Testing " & TestList(ThisTest, 0)
    AddtoList sWhatMotor & ". If the assembly fails to operate or exhibits unusual behavior then hit Esc to abort the test.", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    v = fPassThrough(CByte(ThisTest), 132, 0, 0)
    AddtoList "If the motor spindle is rotating anti-clockwise press Space otherwise press Esc to abort.", False, True, True
    keys(vbKeyEscape) = False
    keys(vbKeySpace) = False
    Me.KeyPreview = True
    GotSwitchEvent = False
    Do Until GotSwitchEvent
        DoEvents
        If keys(vbKeyEscape) = True Then GotSwitchEvent = True
        If keys(vbKeySpace) = True Then Exit Do
    Loop
    If GotSwitchEvent = True Then
        AddtoList "Failed to detect rotation.", False, True, True
        Print #1, "   Failed to detect rotation.<BR>"
        TestfWheel = False
        Me.KeyPreview = False
        TimeDelay (2)
        Exit Function
    End If
    AddtoList "Rotation detected.", False, True, True
    Print #1, "   Rotation detected.<BR>"
    TimeDelay (2)
    
    AddtoList "Press the switch. If the switch isn't detected then press Esc.", False, True, True
    keys(vbKeyEscape) = False
    GotSwitchEvent = False
    Do Until GotSwitchEvent
        v = fPassThrough(CByte(ThisTest), 128, 0, 0)
        If (v(5) And 8) = 8 Then Exit Do
        DoEvents
        If keys(vbKeyEscape) = True Then GotSwitchEvent = True
    Loop
    If GotSwitchEvent = True Then
        AddtoList "Failed to detect switch.", False, True, True
        Print #1, "   Failed to detect switch.<BR>"
        TestfWheel = False
        TimeDelay (2)
        Me.KeyPreview = False
        Exit Function
    End If
    AddtoList "Switch detected.", False, True, True
    Print #1, "   Switch detected.<BR>"
    TimeDelay (2)
    AddtoList "Filter wheel passed.", False, True, True
    Me.KeyPreview = False
End Function

Private Function TestMotor(ThisTest As Integer) As Boolean
    
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim FindSwitchMoveSize As Integer
    TestMotor = True   ' PASS = TRUE
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    
    sWhatMotor = "Testing " & TestList(ThisTest, 0)
    AddtoList sWhatMotor & ". If the assembly fails to operate or exhibits unusual behavior then click STOP or press Esc to abort the test.", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    ' test switches if there are any
    If TestList(ThisTest, 6) <> "ignore" Then
        FindSwitchMoveSize = Val(TestList(ThisTest, 6))
        If swMotor(CByte(ThisTest), FindSwitchMoveSize, 8) = False Then
            TestMotor = False   ' PASS = TRUE
            Exit Function
        End If
    End If
    If TestList(ThisTest, 7) <> "ignore" Then
        FindSwitchMoveSize = Val(TestList(ThisTest, 7))
        If swMotor(CByte(ThisTest), FindSwitchMoveSize, 16) = False Then
            TestMotor = False   ' PASS = TRUE
            Exit Function
        End If
    End If
    
    If TestList(ThisTest, 2) = "ref" Then
        AddtoList "referencing motor...", False, True, True
        If RefMotor(CByte(ThisTest)) Then
            AddtoList "Passed.", False, False, True
            Print #1, "   Passed referencing.<BR>"
        Else
            AddtoList "Failed.", False, False, True
            Print #1, "   Failed referencing.<BR>"
            TestMotor = False   ' PASS = TRUE
        End If
    End If
    TimeDelay (0.5)
    For xMoves = 3 To 5
        If TestList(ThisTest, xMoves) <> "ignore" Then
            If TestMotor Then
                PosVal = Int(Val(TestList(ThisTest, xMoves)))
'                AddtoList sWhatMotor & ". If the assembly fails to operate or exhibits unusual behavior then click STOP or press Esc to abort the test.", False, True, False
                AddtoList "moving motor to " & TestList(ThisTest, xMoves) & "...", False, True, True
                If MoveMotor(CByte(ThisTest), PosVal) Then
                    AddtoList "Passed.", False, False, True
                    Print #1, "   Passed move to " & TestList(ThisTest, xMoves) & "<BR>"
                Else
                    AddtoList "Failed.", False, False, True
                    Print #1, "   Failed move to " & TestList(ThisTest, xMoves) & "<BR>"
                    TestMotor = False   ' PASS = TRUE
                End If
            End If
        End If
        TimeDelay (0.5)
    
    Next
   ' AddtoList "Click next.", False, True, True

End Function
Private Function swMotor(addr As Byte, FindSwitchMoveSize As Integer, swMask As Integer) As Boolean
Dim GotSwitchEvent As Boolean
Dim v As Variant
Dim d2 As Long
Dim d3 As Long
Dim d As Long
Dim jogMoveActive As Boolean
    swMotor = False
    KeyResponse = ""
    CommandStop.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    
    keys(vbKeyEscape) = False
    keys(vbKeyDown) = False
    Me.KeyPreview = True
    GotSwitchEvent = False
    d = FindSwitchMoveSize
    If FindSwitchMoveSize < 0 Then d = (FindSwitchMoveSize + 65535) + 1
    d2 = (Int((d) / 256))
    d3 = (Int(d - d2 * 256))
    AddtoList "Checking limit switch. Hold the down arrow until the switch is registered.  If the limit is reached and the switch does not register, press ESC to fail.", False, True, True

    Do Until swMotor ' switch registered or stop
        DoEvents
        If keys(vbKeyDown) = True Then
            If Not jogMoveActive Then
                v = fPassThrough(addr, 130, CByte(d2), CByte(d3))  ' send a relative move
                jogMoveActive = True
            End If
        ElseIf jogMoveActive Then
            v = fPassThrough(addr, 131, 0, 0)    ' send abort move
            jogMoveActive = False
        End If
        v = fPassThrough(addr, 128, 0, 0)        ' check status
        If (v(5) And swMask) <> 0 Then swMotor = True
        If (v(5) And 2) = 2 Then jogMoveActive = False
        If keys(vbKeyEscape) = True Then Exit Do ' check for stop
    Loop
    If swMotor = True Then
        AddtoList "Found limit switch.", False, True, True
        Print #1, "   limit switch found.<BR>"
    Else
        AddtoList "Failed to Find limit switch.", False, True, True
        Print #1, "   limit switch not found.<BR>"
    End If
    Me.KeyPreview = False
    TimeDelay (2)
    
    ' if stop then fail test
    
        
        


End Function
Private Function RefMotor(addr As Byte) As Boolean
Dim v As Variant
    v = fPassThrough(addr, 132, 0, 0)
    RefMotor = False
    CommandStop.Visible = True
    'CommandYes.Visible = False
    'CommandNo.Visible = False
    
    KeyResponse = ""
    keys(vbKeyEscape) = False
    Me.KeyPreview = True
    Do Until RefMotor
        v = fPassThrough(addr, 128, 0, 0)
        If (v(5) And 3) = 3 Then RefMotor = True
        DoEvents
        If (KeyResponse = "STOP") Or (keys(vbKeyEscape) = True) Then
            v = fPassThrough(addr, 131, 0, 0) ' abort
            Exit Do
        End If
    Loop
    Me.KeyPreview = False

End Function
Private Function MoveMotor(addr As Byte, pos As Long) As Boolean
Dim v As Variant
Dim cmd As Byte
Dim d1 As Byte
Dim d2 As Byte
    cmd = CByte(Int(pos / 65536) And 255)
    d1 = CByte(Int(pos / 256) And 255)
    d2 = CByte(pos And 255)
    v = fPassThrough(addr, cmd, d1, d2)
    MoveMotor = False
    CommandStop.Visible = True
    'CommandYes.Visible = False
    'CommandNo.Visible = False
    
    KeyResponse = ""
    keys(vbKeyEscape) = False
    Me.KeyPreview = True
    Do Until MoveMotor
        v = fPassThrough(addr, 128, 0, 0)
        If (v(5) And 2) = 2 Then MoveMotor = True
        DoEvents
        If (KeyResponse = "STOP") Or (keys(vbKeyEscape) = True) Then
            v = fPassThrough(addr, 131, 0, 0) ' abort
            Exit Do
        End If
    Loop
    Me.KeyPreview = False

End Function

Private Function inViaScan() As Integer
Dim X As Integer
Dim v As Variant
Dim Vers As Single
Dim sVers As String
Dim testNumber As Integer
Dim addressSpan As Integer
    CheckEnableIntWiz.Value = 0
    RemoveSerialTestResults
    AddtoList "Scanning " & SysName & " address space.  Please wait...", True, True, True
    AddtoList ".", False, True, False
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    Print #1, "<H3>Detected stage list and firmware version summary</H3>"
    Print #1, "<TABLE border=1><TR><TH>Address</TH><TH>Firmware version</TH><TH>Stage description</TH><TH>Status</TH></TR>"
    testNumber = 0
    addressSpan = Val(strGetINI(gstrINIFile, "address span", "Addspan", "127"))
    
    keys(vbKeyEscape) = False
    Me.KeyPreview = True
    For X = 0 To addressSpan
        TestListPassFail(X) = "N" ' for not to be tested
        AddtoList ".", False, False, False
        v = fPassThrough(CByte(X), 137, 0, 0)
        If (v(2) = X) And (v(3) = 137) Then
            Vers = v(4) + (v(5) / 100)
            sVers = Str(Vers)
            If v(4) = 0 Then sVers = "0" & sVers
            If v(5) = 0 Then sVers = sVers & "."
            If (v(5) - (Int(v(5) / 10) * 10)) = 0 Then sVers = sVers & "0"
            If TestList(X, 1) <> "ignore" Then
                TestListPassFail(X) = "U" ' for untested
                ScannedFirmware(X) = sVers
                ListScan.AddItem FormatScanRow(TestListPassFail(X), CStr(X), sVers, TestList(X, 0))
                NewTestIndex(testNumber) = X   ' cross reference test number index with table position
                testNumber = testNumber + 1
                'If Vers = fwVers(x) Then
                '   Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & sVers & "</TD><TD>" & TestList(x, 0) & "</TD><TD>correct version</TD></TR>"
                'Else
                '    Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & sVers & "</TD><TD>" & TestList(x, 0) & "</TD><TD>wrong version (" & Str(fwVers(x)) & " expected)</TD></TR>"
                '    If MsgBox("Click Ok to continue or Cancel to abort test?", vbOKCancel, "Incorrect firmware version") = vbCancel Then
                '        AddtoList "Test aborted due wrong firmware version.", False, True, True
                '        TimeDelay (2)
                '        testNumber = 0
                '        Exit For
                '    End If
                'End If
            End If
        Else
            TestList(X, 1) = "ignore"    ' clear test from list
        End If
        DoEvents
        If keys(vbKeyEscape) Then Exit For
    Next
    Print #1, "</TABLE>"
    Me.KeyPreview = False
    CheckEnableIntWiz.Value = 1
    
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    AddtoList "Scan complete.", True, True, True
    mScannedTestCount = testNumber
    inViaScan = testNumber
   
    
End Function


Private Sub CommandYes_Click()
KeyResponse = "YES"

End Sub

Private Sub Form_Load()


    Dim sFileNameAddressLUT As String

    inViaDisconnected = False
    FormSystemTest.Top = 0
    FormSystemTest.Left = 0
    CheckEnableIntWiz.Enabled = False
    CheckEnableIntWiz.Value = 0
'    FormPoduleTest.Width = 10890
'    TimerWobbleFutaba.Enabled = False
    CommandNext.Caption = "Scan"
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandStop.Visible = False
    CommandCopy.Visible = False
    Drive1.Visible = False

    Label2.Visible = False
    TextSerialNumber.Visible = False
    cboOperator.Visible = False
    Label3.Visible = False
    fwVersion = "0.24  31/05/2024"
    
    gstrINIFile = App.Path & "\config.ini"                     ' store the location of the INI file
    RefreshDriveList
    
            Call LoadOperators
        cboOperator.text = strGetINI( _
    gstrINIFile, _
    "Operator", _
    "Last", _
    "")
    
    mSimulationMode = (strGetINI(gstrINIFile, "options", "simulation", "0") = "1")
    mSkipShutterTest = (strGetINI(gstrINIFile, "options", "skipshutter", "0") = "1")
    If mSimulationMode Then

    USBorSerial = True
    SysName = "inVia"

    sFileNameAddressLUT = "\Addresses.csv"

    Call LoadInTestData(sFileNameAddressLUT)

    TextMessage.text = "Simulation mode enabled"

    Exit Sub

    End If
    
    'end of sim code
    
    USBorSerial = True
    SysName = "inVia"
    sFileNameAddressLUT = "\Addresses.csv"
    Call Open_USB("SEMSCA")
    If USBorSerial = False Then
        USBorSerial = True
        Call Open_USB("MSC20")
    End If
    If USBorSerial = False Then
        TextMessage.text = "No supported USB controller was detected. Connect the system using USB and restart the program."
        Exit Sub
    End If
    Label1.Caption = SysName & " system test"
'    MaxOps = 20
'    TestProgress = 1
'    Call DefineEERPOM
    
    TextMessage.text = "This software tests the " & SysName & " electromechanical assemblies. The system will be scanned for occupied addresses. Ensure that " & SysName & " is switched on and enter the requested operator and serial number."
    Call LoadInTestData(sFileNameAddressLUT)
    
End Sub

Private Sub Form_Activate()
    If Not mAutoStartInvoked Then
        mAutoStartInvoked = True
        StartTest
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Call CleanClose
    If mReportOpen Then
        Close #1
        mReportOpen = False
    End If

End Sub

'**************************************************************************************
'* Comms parts from here down
'**************************************************************************************

Public Sub CommSetup()
    Dim portNumber As Long
    Dim baudRate As String

    portNumber = Val(strGetINI(gstrINIFile, "options", "port", "1"))
    baudRate = Trim$(strGetINI(gstrINIFile, "options", "baud", "115200"))
    If portNumber < 1 Then
        Err.Raise vbObjectError + 522, "CommSetup", "The serial port number must be greater than zero."
    End If
    If Len(baudRate) = 0 Then
        Err.Raise vbObjectError + 523, "CommSetup", "The serial baud rate is not configured."
    End If

    With MSComm485
        If .PortOpen Then .PortOpen = False
        .Settings = baudRate & ",n,8,1"
        .InputMode = comInputModeBinary
        .CommPort = portNumber
        .RTSEnable = True
        .RThreshold = 5
        .PortOpen = True
    End With
End Sub

Public Function fSerial(ByVal Add As Byte, ByVal cmd As Byte, _
                        ByVal Dat1 As Byte, ByVal Dat2 As Byte) As Variant
    Dim request(4) As Byte
    Dim response(7) As Byte
    Dim outputData As Variant
    Dim inputData As Variant
    Dim staleData As Variant
    Dim startedAt As Single
    Dim elapsed As Single
    Dim i As Long
    Dim inputBase As Long
    Dim inputLimit As Long

    If Not MSComm485.PortOpen Then
        Err.Raise vbObjectError + 524, "fSerial", "The serial port is not open."
    End If

    MSComm485.InputLen = 0
    If MSComm485.InBufferCount > 0 Then staleData = MSComm485.Input

    request(0) = Add
    request(1) = cmd
    request(2) = Dat1
    request(3) = Dat2
    request(4) = CByte((CLng(Add) + CLng(cmd) + CLng(Dat1) + CLng(Dat2)) And &HFF&)
    outputData = request
    MSComm485.Output = outputData

    startedAt = Timer
    Do While MSComm485.InBufferCount < 5
        DoEvents
        elapsed = Timer - startedAt
        If elapsed < 0 Then elapsed = elapsed + 86400
        If elapsed >= 0.2 Then
            Err.Raise vbObjectError + 525, "fSerial", _
                      "Timed out waiting for the five-byte serial response."
        End If
    Loop

    MSComm485.InputLen = 5
    inputData = MSComm485.Input
    If Not IsArray(inputData) Then
        Err.Raise vbObjectError + 526, "fSerial", "The serial response was not returned as binary data."
    End If
    inputBase = LBound(inputData)
    inputLimit = UBound(inputData)
    If inputLimit - inputBase + 1 <> 5 Then
        Err.Raise vbObjectError + 527, "fSerial", "The serial response did not contain exactly five bytes."
    End If

    For i = 0 To 4
        response(i + 2) = inputData(inputBase + i)
    Next
    fSerial = response
End Function

Public Function fPassThrough(Add, cmd, Dat1, Dat2 As Byte) As Variant

    If mSimulationMode Then

        fPassThrough = SimPassThrough(Add, cmd, Dat1, Dat2)
        Exit Function

    End If

    Dim wbuffer As String * 8
    Dim rbuffer As String * 8
    Dim cksum As Byte
    Dim icksum As Integer
    icksum = (Add + cmd + Dat1 + Dat2) And 255
    cksum = CByte(icksum)
    wbuffer = Chr$(0) & Chr$(0) & Chr$(Add) & Chr$(cmd) & Chr$(Dat1) & Chr$(Dat2) & Chr$(cksum) & Chr$(0)
    fPassThrough = fUSBTalk(wbuffer, 8, rbuffer)
    
        
End Function

Public Function SimPassThrough(Add, cmd, Dat1, Dat2 As Byte) As Variant

    Dim r(7) As Byte

    r(1) = 0
    r(2) = Add
    r(3) = cmd

    Select Case cmd

        Case 137     ' firmware version
            r(4) = 5
            r(5) = 1

        Case 128     ' status
            r(4) = 0
            r(5) = 2

        Case Else
            r(4) = 0
            r(5) = 0

    End Select

    SimPassThrough = r

End Function

Public Function fUSBTalk(wbuffer As String, numRead As Long, ByVal rbuffer As String) As Variant
    Dim i As Long, v As Variant
    Dim btReturn As Long
    Dim bSent As Long
    Dim fts As Long: fts = FT_OK
    Dim cbWrote As Long: cbWrote = 0
    Dim cbRead As Long: cbRead = 0
    Dim X As Long
    
    btReturn = 8
    fts = FT_Write(handle, wbuffer, 8, cbWrote)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_Write", "failed to write buffer"
    
    fts = FT_Read(handle, rbuffer, numRead, cbRead)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_Read", "failed to read buffer"
    Dim w() As Byte
    X = Len(rbuffer) - 1
    ReDim w(X)
    
    For i = 0 To X
        w(i) = Asc(Mid(rbuffer, (i + 1), 1))
    Next
    v = w
    fUSBTalk = v
    Exit Function
    
ErrorHandler:
    Call DisplayError
    Unload Me


End Function

Public Sub Open_USB(sName As String)
On Error GoTo ErrorHandler
'    Dim sName As String: sName = "MSC20"
    Dim latency As Byte: latency = 2
    Dim freq As Currency: freq = 0: QueryPerformanceFrequency freq
    Dim fts As Long: fts = FT_OK
    Dim count As Long: count = 0
    Dim SerialNumber As String * 16
    Dim Description As String * 64

    fts = FT_CreateDeviceInfoList(count)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_CreateDeviceInfoList", "failed to create device info list"

    Dim n As Long
    Dim Flags As Long, DeviceType As Long, ID As Long, LocId As Long
    Dim m As Integer
    For n = 0 To count - 1
        fts = FT_GetDeviceInfoDetail(n, Flags, DeviceType, ID, LocId, SerialNumber, Description, handle)
        If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_GetDeviceInfoDetail", "failed to get device information for device index " & n
        SerialNumber = Mid(SerialNumber, 1, InStr(SerialNumber, Chr(0)) - 1)
        gSerialNumber = Mid(SerialNumber, 1, InStr(SerialNumber, Chr(32)) - 1)
        Description = Mid(Description, 1, InStr(Description, Chr(0)) - 1)
        gDescription = Mid(Description, 1, InStr(Description, Chr(32)) - 1)
    Next
    
    handle = 0
    fts = FT_OpenEx(sName, FT_OPEN_BY_DESCRIPTION, handle)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_OpenEx", "failed to open device"
    
    fts = FT_SetTimeouts(handle, 500, 500)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_SetTimeouts", "failed to set timeouts"
    
    fts = FT_SetLatencyTimer(handle, 2)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_SetLatencyTimer", "failed to set latency"
    
    latency = 0
    fts = FT_GetLatencyTimer(handle, latency)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_GetLatencyTimer", "failed to get latency"
    Exit Sub
    
ErrorHandler:
'    MsgBox "Error: " & err.Description, vbOKOnly
    If handle <> 0 Then FT_Close handle
    USBorSerial = False
End Sub
Private Sub CleanClose()
Dim fts As Long: fts = FT_OK

On Error GoTo Error_Handler
If MSComm485.PortOpen Then MSComm485.PortOpen = False

If USBorSerial = True And Not mSimulationMode Then

        fts = FT_Close(handle)
        If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_Close", "failed to close handle"
End If
Exit Sub


Error_Handler:

MsgBox "Failed to close device", vbOKCancel
End

End Sub

Public Sub DisplayError()
    MsgBox "Error (" & Err.Source & "): " & Err.Description, vbOKCancel

End Sub
