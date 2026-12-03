VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Object = "{C20B9654-896E-49A2-A0CA-7E4E6D916987}#5.0#0"; "SPDactiveX2.ocx"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "sysinfo.Ocx"
Begin VB.Form FormSystemTest 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9405
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   15600
   ControlBox      =   0   'False
   Icon            =   "FormSystemTest.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9405
   ScaleWidth      =   15600
   StartUpPosition =   3  'Windows Default
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   12840
      Top             =   8280
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin VB.DriveListBox Drive1 
      Height          =   315
      Left            =   9120
      TabIndex        =   53
      Top             =   7440
      Width           =   2775
   End
   Begin VB.CommandButton CommandCopy 
      BackColor       =   &H0080C0FF&
      Caption         =   "Copy to memory stick"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   7800
      Width           =   2775
   End
   Begin VB.CommandButton CommandShCurrentTest 
      BackColor       =   &H0080C0FF&
      Caption         =   "Shutter current"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   51
      Top             =   8400
      Width           =   2775
   End
   Begin VB.Frame FrameNotes 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "NOTES..."
      ForeColor       =   &H80000008&
      Height          =   8655
      Left            =   2880
      TabIndex        =   44
      Top             =   8880
      Width           =   11655
      Begin VB.CommandButton CommandClosenotes 
         BackColor       =   &H0080C0FF&
         Caption         =   "Close notes pane"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   8400
         Style           =   1  'Graphical
         TabIndex        =   47
         Top             =   8040
         Width           =   2775
      End
      Begin VB.TextBox TextNotes 
         Height          =   7575
         Left            =   240
         MultiLine       =   -1  'True
         TabIndex        =   45
         Top             =   360
         Width           =   10935
      End
   End
   Begin VB.CheckBox CheckFast 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Fast text"
      ForeColor       =   &H80000007&
      Height          =   255
      Left            =   10920
      TabIndex        =   50
      ToolTipText     =   "Check to speed up instruction text"
      Top             =   3600
      Width           =   975
   End
   Begin VB.CommandButton CommandAbsent 
      BackColor       =   &H0080C0FF&
      Caption         =   "Toggle absent/untested"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   6360
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.CommandButton CommandNotes 
      BackColor       =   &H0080C0FF&
      Caption         =   "Open notes pane"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   46
      Top             =   7320
      Width           =   2775
   End
   Begin VB.Frame fraAnyCommand 
      BackColor       =   &H00FFFFFF&
      Caption         =   "AnyCommand..."
      Height          =   2295
      Left            =   13320
      TabIndex        =   30
      Top             =   1200
      Width           =   1695
      Begin VB.TextBox txtResultAddress 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0FF&
         Height          =   285
         Left            =   120
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdAnyCommandSend 
         BackColor       =   &H0080C0FF&
         Caption         =   "Send"
         Height          =   375
         Left            =   720
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox txtResultCommand 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0FF&
         Height          =   285
         Left            =   480
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.TextBox txtResultData1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0FF&
         Height          =   285
         Left            =   840
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.TextBox txtResultData2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0FF&
         Height          =   285
         Left            =   1200
         Locked          =   -1  'True
         MaxLength       =   3
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin SPDactiveX.IntegerBox itxtData2 
         Height          =   285
         Left            =   1200
         TabIndex        =   36
         Top             =   480
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   503
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxLength       =   3
         MaxValue        =   255
         MinValue        =   0
         Text            =   "0"
      End
      Begin SPDactiveX.IntegerBox itxtData1 
         Height          =   285
         Left            =   840
         TabIndex        =   37
         Top             =   480
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   503
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxLength       =   3
         MaxValue        =   255
         MinValue        =   0
         Text            =   "0"
      End
      Begin SPDactiveX.IntegerBox itxtCommand 
         Height          =   285
         Left            =   480
         TabIndex        =   38
         Top             =   480
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   503
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxLength       =   3
         MaxValue        =   255
         MinValue        =   0
         Text            =   "137"
      End
      Begin SPDactiveX.IntegerBox itxtAddress 
         Height          =   285
         Left            =   120
         TabIndex        =   39
         Top             =   480
         Width           =   375
         _ExtentX        =   661
         _ExtentY        =   503
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxLength       =   3
         MaxValue        =   255
         MinValue        =   0
         Text            =   "6"
      End
      Begin VB.Label LabelAnyHide 
         BackColor       =   &H00FFFFFF&
         Caption         =   "<<"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   42
         Top             =   1800
         Width           =   255
      End
      Begin VB.Label lbl2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Reply:"
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   840
         Width           =   615
      End
      Begin VB.Label lbl1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Command:"
         Height          =   255
         Left            =   120
         TabIndex        =   40
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.Frame FrameInterlock 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Interlock chain.."
      Height          =   4215
      Left            =   12120
      TabIndex        =   20
      ToolTipText     =   "Live view of the interlock chain"
      Top             =   3600
      Width           =   2055
      Begin VB.Timer TimerIntWiz 
         Interval        =   300
         Left            =   1320
         Top             =   3360
      End
      Begin VB.CheckBox CheckEnableIntWiz 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Enable"
         Height          =   255
         Left            =   240
         TabIndex        =   29
         Top             =   3840
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "SHUT"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   7
         Left            =   1080
         TabIndex        =   28
         Top             =   2280
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LASER"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   27
         Top             =   3480
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EXTINT"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   26
         Top             =   2760
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CLASS1"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   25
         Top             =   2280
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DOOR"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   24
         Top             =   1800
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOP3"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   23
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOP2"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   22
         Top             =   840
         Width           =   735
      End
      Begin VB.Label LabelInt 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FOP1"
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   21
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
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   2295
      Left            =   240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   19
      ToolTipText     =   "Instructions and prompts appear in this window"
      Top             =   1200
      Width           =   11775
   End
   Begin VB.CommandButton CommandStop 
      BackColor       =   &H0080C0FF&
      Caption         =   "Stop"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   4440
      Width           =   975
   End
   Begin VB.CommandButton CommandExit 
      BackColor       =   &H0080C0FF&
      Caption         =   "Exit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   6360
      Width           =   975
   End
   Begin VB.CommandButton CommandStart 
      BackColor       =   &H0080C0FF&
      Caption         =   "Start"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3960
      Width           =   975
   End
   Begin VB.CommandButton CommandNo 
      BackColor       =   &H0080C0FF&
      Caption         =   "No"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   4920
      Width           =   975
   End
   Begin VB.CommandButton CommandYes 
      BackColor       =   &H0080C0FF&
      Caption         =   "Yes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   5400
      Width           =   975
   End
   Begin VB.CommandButton CommandNext 
      BackColor       =   &H0080C0FF&
      Caption         =   "Next >>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton CommandReport 
      BackColor       =   &H0080C0FF&
      Caption         =   "Open test report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   6840
      Width           =   2775
   End
   Begin VB.TextBox TextSerialNumber 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9000
      TabIndex        =   8
      Top             =   5280
      Width           =   1575
   End
   Begin VB.TextBox Textoperator 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9000
      TabIndex        =   7
      Top             =   4440
      Width           =   1575
   End
   Begin VB.ListBox ListScan 
      Height          =   4350
      Left            =   240
      TabIndex        =   6
      ToolTipText     =   "List of hardware to be tested. Key to letter before address: U - Untested, P - Passed, F - Failed, A - Absent"
      Top             =   3840
      Width           =   8535
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "X"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   15000
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Quit"
      Top             =   0
      Width           =   375
   End
   Begin MSCommLib.MSComm MSComm485 
      Left            =   12240
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Protocol..."
      Height          =   2295
      Left            =   12120
      TabIndex        =   0
      ToolTipText     =   "Connection status - will display the USB symbol if connected"
      Top             =   1200
      Width           =   1095
      Begin VB.PictureBox Picture2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1095
         Left            =   120
         Picture         =   "FormSystemTest.frx":08CA
         ScaleHeight     =   1095
         ScaleWidth      =   855
         TabIndex        =   2
         Top             =   960
         Width           =   855
      End
      Begin VB.PictureBox Picture1 
         BackColor       =   &H80000009&
         BorderStyle     =   0  'None
         Height          =   1695
         Left            =   120
         Picture         =   "FormSystemTest.frx":1195
         ScaleHeight     =   1695
         ScaleWidth      =   735
         TabIndex        =   1
         Top             =   240
         Width           =   735
      End
      Begin VB.Label LabelPortType 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "NULL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   3
         ToolTipText     =   "This is the communications protocol used by the test box"
         Top             =   2040
         Width           =   735
      End
   End
   Begin VB.Timer Timer1 
      Left            =   12960
      Top             =   240
   End
   Begin VB.Label Labelversion 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Version"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   48
      Top             =   8280
      Width           =   2295
   End
   Begin VB.Label LabelAnyHide 
      BackColor       =   &H00FFFFFF&
      Caption         =   ">>"
      Height          =   255
      Index           =   1
      Left            =   13440
      TabIndex        =   43
      Top             =   3000
      Width           =   255
   End
   Begin VB.Label Label4 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   " Address                   Firmware vs.            Description"
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   3600
      Width           =   8535
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Serial number:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9000
      TabIndex        =   10
      Top             =   4920
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Operator:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9000
      TabIndex        =   9
      Top             =   4080
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackColor       =   &H000080FF&
      Caption         =   " inVia system test"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      TabIndex        =   4
      Top             =   480
      Width           =   15615
   End
End
Attribute VB_Name = "FormSystemTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Public USBorSerial As Boolean
Public Comtimeout As Boolean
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
Dim fwVers(255) As Double
Dim NewTestIndex(255) As Integer
Dim iTestIndex As Integer
Dim keys(255) As Boolean
Dim inViaDisconnected As Boolean
Dim dirName As String
Dim SysName As String





Private Sub CommandAbsent_Click()
KeyResponse = "ABSENT"


End Sub

Private Sub CommandClosenotes_Click()
FrameNotes.Visible = False
End Sub

Private Sub CommandCopy_Click()

Dim DestDir As String
Dim fso
On Error GoTo ErrorHandler

Set fso = CreateObject("scripting.FileSystemObject")
DestDir = Mid(Drive1.Drive, 1, 2) & "\"
fso.copyfolder dirName, DestDir
AddtoList "Copied successfully.", False, True, True
Exit Sub

ErrorHandler:

AddtoList "Failed to copy.", False, True, True


End Sub

Private Sub CommandNotes_Click()
FrameNotes.Visible = True
End Sub

Private Sub CommandShCurrentTest_Click()
Dim tst As Boolean
tst = ShutterCurrent(4500)

End Sub

Private Sub Drive1_Change()
'Label5.Caption = Drive1.Drive
CommandCopy.Enabled = True

End Sub


Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
   'The key KeyCode is pressed now...
   keys(KeyCode) = True
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
   'The key KeyCode is NOT pressed now...
   keys(KeyCode) = False
End Sub

Private Sub cmdAnyCommandSend_Click()
    Call AnyCommand

End Sub

Private Sub LabelAnyHide_Click(index As Integer)
If index = 0 Then
    fraAnyCommand.Visible = False
Else
    fraAnyCommand.Visible = True
End If


End Sub

Private Sub ListScan_Click()
    iTestIndex = ListScan.ListIndex
End Sub

Private Sub LoadInTestData(sFileNameAddressLUT As String)
Dim x As Integer
Dim Y As Integer
Dim d As String
    
    
On Error GoTo ErrorHandler
    
    Open App.Path & sFileNameAddressLUT For Input As 1
    For Y = 0 To 9
            Input #1, d
    Next
    Do Until EOF(1)
        Input #1, x
        For Y = 0 To 7
            Input #1, TestList(x, Y)
        Next
        Input #1, fwVers(x)
    Loop
    Close #1
Exit Sub
ErrorHandler:

MsgBox "Error opening addresses.csv"
    
End Sub

Private Sub CommandReport_Click()
'    Shell "notepad.exe " & flName, 1
    ShellExecute Me.hwnd, "open", flName, "", "", vbNormalFocus
    
End Sub

Private Sub CommandStop_Click()
KeyResponse = "STOP"
End Sub







Private Sub SysInfo1_DeviceArrival(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
Drive1.Refresh

End Sub


Private Sub SysInfo1_DeviceRemoveComplete(ByVal DeviceType As Long, ByVal DeviceID As Long, ByVal DeviceName As String, ByVal DeviceData As Long)
Drive1.Refresh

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
Dim a As String
Dim x As Long
Dim TD As Double
If NwLine Then TextMessage.Text = TextMessage.Text & vbNewLine
If Clr Then TextMessage.Text = ""
If CheckFast.Value = 1 Then Slw = False
If Slw Then
    For x = 1 To Len(Words)
        TimeDelay (0.002)
        TextMessage.Text = TextMessage.Text + Mid(Words, x, 1)
        'DoEvents
        TextMessage.SelStart = Len(TextMessage.Text)
    Next
Else
    TextMessage.Text = TextMessage.Text + Words
    TextMessage.SelStart = Len(TextMessage.Text)
End If


End Sub
Function TimeDelay(Delay As Double)
  Dim PauseTime, Start
  PauseTime = Delay    ' Set duration.
  Start = Timer    ' Set start time.
  Do While Timer < Start + PauseTime
    DoEvents    ' Yield to other processes.
  Loop
End Function


Private Function CheckSerialNumber() As Boolean
Dim Snum As String
Dim x As Integer
Dim Cnum As Byte
Dim ValidSerial As Boolean

    ValidSerial = False
    Snum = TextSerialNumber.Text
    If Len(Snum) = 6 Then
        ValidSerial = True
        For x = 1 To 6
            Cnum = CByte(Asc(Mid(Snum, x, 1)))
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
Dim x As Integer
Dim Cnum As Byte
Dim ValidSerial As Boolean
    sNewSnum = ""
    Snum = TextSerialNumber.Text
    If Len(Snum) = 6 Then
        For x = 1 To 6
            Cnum = CByte(Asc(Mid(Snum, x, 1)))
            If (Cnum > 96) And (Cnum < 123) Then Cnum = Cnum - 32
            sNewSnum = sNewSnum & Chr(Cnum)
        Next
        
    End If
    reformatSerial = sNewSnum

End Function

Private Sub Command1_Click()
Unload Me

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

Private Sub CommandStart_Click()

Dim v As Variant
Dim OkCan

On Error GoTo ErrorHandler
    
    v = fPassThrough(6, 137, 0, 0)  ' find out of we are connected
    Do Until v(1) = 0
        v = fPassThrough(6, 137, 0, 0)  ' find out of we are connected
        If v(1) <> 0 Then OkCan = MsgBox("Switch on and connect the system", vbOKCancel)
        If OkCan = 2 Then Exit Do
    Loop
    If v(1) <> 0 Then Exit Sub
    
    inViaDisconnected = False
    CommandExit.Visible = False
    CommandStart.Visible = False
    Label3.Visible = True
    Textoperator.Visible = True
    Textoperator.SetFocus
    AddtoList "Enter operator ID in the box provided.", True, False, True
    Do While Textoperator.Text = ""
        DoEvents
    Loop
        
    AddtoList "Enter " & SysName & " serial number in the box provided.", False, True, True
    AddtoList "Then click next.", False, True, True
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
        TextSerialNumber.Text = ""
        AddtoList "Invalid serial number.", True, True, True
        AddtoList "Enter " & SysName & " serial number in the box provided.", False, True, True
        AddtoList "Then click next", False, True, True
        GoTo NaughtyGoto
    End If
    TextSerialNumber.Text = reformatSerial(TextSerialNumber.Text)
    TextSerialNumber.Enabled = False
    Textoperator.Enabled = False
    
    dirName = App.Path & "\TestData"
    If (Dir$(dirName & "\nul") = "") Then  ' folder doesn't exist
        MkDir dirName
    End If
    
    dirName = App.Path & "\TestData\" & TextSerialNumber
    If (Dir$(dirName & "\nul") = "") Then  ' folder doesn't exist
        MkDir dirName
    End If
    
    flName = dirName & "\" & SysName & "SystemTest " & TextSerialNumber.Text '& ".htm"
    Dim inc As Integer
    inc = 1
    Do While Dir(flName & "*") <> ""
        flName = dirName & "\" & SysName & "SystemTest " & TextSerialNumber.Text & "_" & Str(inc) '& ".htm"
        inc = inc + 1
    Loop
    flName = flName & ".htm"
    Open flName For Output As 1
    Print #1, "<html><head><TITLE>" & SysName & " electromechanical system test report</TITLE></head><body>"
    Print #1, "<H1>" & SysName & " electromechanical system test report</TITLE></H1>"
    Print #1, "<H2>" & SysName & " serial number: " & TextSerialNumber.Text & "</H2>"
    Print #1, "<P><a href=""#SUMMARY"">Test summary</a>"
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    Print #1, "<P><b>" & flName & "</b><br>"
    Print #1, "<b>Test software version:</b> " & fwVersion & "<br>"
    Print #1, "<b>Operator:</b> ", " " & Textoperator.Text & "<br>"
    Print #1, "<b>Date:</b> ", " " & Date & "<br>"
    Print #1, "<b>Time:</b> ", " " & Time & "</P>"
    TestProgress = 3
    Success = True
    Aborted = False
    Call RunTest

Exit Sub
ErrorHandler:
If Err = 76 Then MkDir (App.Path & "\TestData")
AddtoList "Test data folder created - click start", False, True, True
CommandNext.Visible = False
CommandStart.Visible = True
CommandExit.Visible = True

End Sub
Private Sub RunTest()
Dim slstTest As String
Dim flName2 As String

On Error GoTo ErrorHandler

    Aborted = False
    CommandStart.Visible = False
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    DoEvents
    If inViaScan = 0 Then  ' no hardware found so nothing to test
        AddtoList "No hardware found.  Seek advice from your supervisor.", False, True, True
        Aborted = True
        GoTo Abort
    End If
    
    CommandNext.Visible = True
    CommandStop.Visible = True
    AddtoList "Click NEXT to test the selected item or click ABSENT to remove the selected item from the test. Select an item if necessary.", False, True, True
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
        If KeyResponse = "STOP" Then Exit Do
        If inViaDisconnected = True Then Exit Do   ' disconnect detected

        ListScan.Enabled = False
        
        ListScan.ListIndex = iTestIndex
        ThisTest = NewTestIndex(iTestIndex)
        slstTest = ListScan.List(iTestIndex)
        thisTestPassed = True
        If KeyResponse = "ABSENT" Then
            If TestListPassFail(ThisTest) = "A" Then
                TestListPassFail(ThisTest) = "U"
                AddtoList TestList(ThisTest, 0) & " set to untested", True, True, True
            Else
                TestListPassFail(ThisTest) = "A"
                AddtoList TestList(ThisTest, 0) & " set to absent", True, True, True
            End If
            TimeDelay (1)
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
        Case "RA802 baseboard"
            If TestRA802baseboard(ThisTest) = False Then thisTestPassed = False
        Case "RA802LampsFans"
            If TestRA802LampsAndFans(ThisTest) = False Then thisTestPassed = False
        
        Case Else
            thisTestPassed = False
        End Select
        If thisTestPassed = False Then
            Success = False
            TestListPassFail(ThisTest) = "F" ' for failed
            'ListScan.List(iTestIndex) = slstTest & Chr(9) & "<Failed>"
            Print #1, "<P>" & TestList(ThisTest, 0) & " test failed</P>"
        Else
            TestListPassFail(ThisTest) = "P" ' for passed
'            ListScan.List(iTestIndex) = slstTest & Chr(9) & "<Passed>"
            Print #1, "<P>" & TestList(ThisTest, 0) & " test passed</P>"
        End If
    End If
        slstTest = Mid(slstTest, 2, Len(slstTest) - 1)
        ListScan.List(iTestIndex) = TestListPassFail(ThisTest) & slstTest
        
        iTestIndex = iTestIndex + 1
        'AddtoList "Click STOP to end the test, click NEXT to continue testing or click ABSENT to remove the selected item from the test. Select an item if necessary.", True, True, False
        AddtoList "Click NEXT to test the selected item or click ABSENT to remove the selected item from the test or Click STOP to end the test. Select an item if necessary.", True, True, False
        If iTestIndex = ListScan.ListCount Then iTestIndex = 0
        ListScan.ListIndex = iTestIndex
    Loop
Abort:
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
Dim x As Integer
    Success = False
    For x = 0 To 255    ' first check that something passed otherwise call it a fail
        If TestListPassFail(x) = "P" Then Success = True
    Next
    For x = 0 To 255
        If TestListPassFail(x) = "F" Then Success = False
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

    For x = 0 To 255
        If TestListPassFail(x) = "F" Then Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & TestList(x, 0) & "</TD><TD><font color=#FF0000>Failed</font></TD></TR>"
        If TestListPassFail(x) = "P" Then Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & TestList(x, 0) & "</TD><TD><font color=#008000>Passed</font></TD></TR>"
        If TestListPassFail(x) = "U" Then Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & TestList(x, 0) & "</TD><TD><font color=#FF0000>Untested</font></TD></TR>"
        If TestListPassFail(x) = "A" Then Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & TestList(x, 0) & "</TD><TD>Absent</TD></TR>"
    Next
    Print #1, "</TABLE>"
    
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    Print #1, "<H2>NOTES</H2>"
    Print #1, "<PRE>" & TextNotes.Text & "</PRE>"
    Print #1, "<HR SIZE=4 WIDTH=""100%""></html>"
    Print #1, "<P><B>Signed by operator ........................................</B></P>"
    Close #1
    Name flName As flName2      ' rename file as appropriate
    flName = flName2            ' replace stored file name
    FrameNotes.Visible = False
    CommandNotes.Visible = False
    CommandStop.Visible = False
    CommandStart.Visible = False
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandExit.Visible = True
    CommandReport.Visible = True
    CommandCopy.Visible = True
    CommandCopy.Enabled = False
    Drive1.Visible = True
    
    AddtoList "To view the test report, click on ""Open test report""", False, True, True
    AddtoList "To copy the report folder to a memory stick, insert the memory stick into the USB port, select the correct drive and click on ""Copy to memory stick""", False, True, True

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
Private Function TestRA802LampsAndFans(ThisTest As Integer) As Boolean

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
    TestRA802LampsAndFans = True   ' PASS = TRUE

    sWhatMotor = "Testing lamps and fans"
    AddtoList sWhatMotor, True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    
    v = fPassThrough(45, 151, 8, 4)    ' MIM lamp on
    AddtoList "Is the MIM lamp switched on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "MIM lamp illumination passed.<BR>"
    Else
        TestRA802LampsAndFans = False
        Print #1, "MIM lamp illumination failed.<BR>"
    End If
    v = fPassThrough(45, 151, 8, 0)    ' MIM off
    
    v = fPassThrough(45, 151, 7, 4)    ' High res on
    AddtoList "Is the high res lamp switched on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "High res lamp illumination passed.<BR>"
    Else
        TestRA802LampsAndFans = False
        Print #1, "High res lamp illumination failed.<BR>"
    End If
    v = fPassThrough(45, 151, 7, 0)    ' high res off
    
    v = fPassThrough(45, 151, 3, 1)    ' Neon on
    AddtoList "Is the neon calibration switched on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "   Neon calibration lamp passed.<BR>"
    Else
        TestRA802LampsAndFans = False
        Print #1, "   Neon calibration lamp failed.<BR>"
    End If
    v = fPassThrough(45, 151, 3, 0)    ' Neon off
    
    v = fPassThrough(45, 152, 2, 0)    ' cover fan off
    AddtoList "Is the cover fan off?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "   Cover fan off test passed.<BR>"
    Else
        TestRA802LampsAndFans = False
        Print #1, "   Cover fan off test failed.<BR>"
    End If
    
    v = fPassThrough(45, 152, 2, 1)    ' cover fan on
    AddtoList "Is the cover fan on?  Click YES or NO.", False, True, True
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "YES" Then
        Print #1, "   Cover fan on test passed.<BR>"
    Else
        TestRA802LampsAndFans = False
        Print #1, "   Cover fan on test failed.<BR>"
    End If
    
    
    If TestRA802LampsAndFans = False Then
        AddtoList "Lamps and fans test failed.", True, True, True
    Else
        AddtoList "Lamps and fans test passed.", True, True, True
    End If
    TimeDelay (2)
    
    

End Function

Private Function TestRA802baseboard(ThisTest As Integer) As Boolean


Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim n As Boolean
Dim sMsg As String
Dim temperature(3) As Single
Dim z As Integer

    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandStop.Visible = True
    sWhatMotor = "RA802 base board interlock and temperature tests"
    AddtoList sWhatMotor, True, True, True

    TestRA802baseboard = True   ' PASS = TRUE
    Print #1, "<H3>" & sWhatMotor & "</H3>"

'    GoTo jumphere

    v = fPassThrough(6, 202, 0, 0) ' read interlock errors
    AddtoList "Checking relay and shutter status", True, True, True
    If (v(4) <> 0) Then
        sMsg = "Relay error " & Str(v(4)) & " detected"
        TestRA802baseboard = False
    Else
        sMsg = "Relay test passed"
    End If
    AddtoList sMsg, False, True, True
    Print #1, sMsg & "<BR>"
    If (v(5) <> 0) Then
        sMsg = "Shutter error " & Str(v(5)) & " detected"
        TestRA802baseboard = False
    Else
        sMsg = "Shutter test passed"
    End If
    AddtoList sMsg, False, True, True
    Print #1, sMsg & "<BR>"
    
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "STOP" Then
        TestRA802baseboard = False
        Exit Function
    End If
    
    v = fPassThrough(6, 201, 0, 0) ' read interlock errors
    AddtoList "Checking shutter closed position", True, True, True
    PosVal = v(4) * 256 + v(5)
    sMsg = "Shutter closed position is " & Str(PosVal)
    AddtoList sMsg, False, True, True
    Print #1, sMsg & "<BR>"
    
    If (PosVal <= 7680) Then            ' shutter failed to calibrate
        sMsg = "Shutter failed to calibrate"
        AddtoList sMsg, False, True, True
        Print #1, sMsg & "<BR>"
        TestRA802baseboard = False
    Else                                ' shutter calibrated successfully
        sMsg = "Shutter calibrated successfully"
        AddtoList sMsg, False, True, True
        Print #1, sMsg & "<BR>"
        ' in which case, update the shutter positions in the test array
        xMoves = Int(Val(TestList(7, 4))) - Int(Val(TestList(7, 3)))   ' read and calculate shutter travel from list
        TestList(7, 3) = Str(PosVal)               ' write closed position to test list
        TestList(7, 4) = Str(PosVal + xMoves)      ' write open position to test list
    End If
    
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "STOP" Then
        TestRA802baseboard = False
        Exit Function
    End If
jumphere:

' read temperatures
    CommandYes.Visible = True
    CommandNo.Visible = True
    KeyResponse = ""
    Do While KeyResponse = ""
    
        For z = 0 To 3
            v = fPassThrough(6, 139, z, 0) ' read temperature sensors
            temperature(z) = (v(4) * 256 + v(5)) * 0.0625
        Next
        
        sMsg = "Base unit PCB temperature " & Format(temperature(0), "0.0") & "°C"
        AddtoList sMsg, True, True, True
        sMsg = "Inlet temperature " & Format(temperature(1), "0.0") & "°C"
        AddtoList sMsg, False, True, True
        sMsg = "Spine plate temperature " & Format(temperature(3), "0.0") & "°C"
        AddtoList sMsg, False, True, True
        AddtoList "Are temperatures as expected?", False, True, True
        DoEvents
    Loop
    
    sMsg = "Base unit PCB temperature " & Format(temperature(0), "0.0") & "°C"
    Print #1, sMsg & "<BR>"
    sMsg = "Inlet temperature " & Format(temperature(1), "0.0") & "°C"
    Print #1, sMsg & "<BR>"
    sMsg = "Spine plate temperature " & Format(temperature(3), "0.0") & "°C"
    Print #1, sMsg & "<BR>"
    
    If KeyResponse = "YES" Then
        Print #1, "   Temperatures passed.<BR>"
    ElseIf KeyResponse = "NO" Then
        TestRA802baseboard = False
        Print #1, "   Temperatures failed.<BR>"
    End If

    If KeyResponse = "STOP" Then
        TestRA802baseboard = False
        Exit Function
    End If
    
    
    
    



End Function
    
    



Private Function TestInterlock(ThisTest As Integer) As Boolean
Dim v As Variant
Dim Finished As Boolean
Dim sWhatMotor As String
Dim PosVal As Long
Dim xMoves As Integer
Dim n As Boolean
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandStop.Visible = True
    ' shutter must be tested first
    TestInterlock = True   ' PASS = TRUE
    If TestShutter() = False Then
        TestInterlock = False
        Exit Function
    End If
    CommandNext.Visible = True
    sWhatMotor = "Testing " & TestList(ThisTest, 0)
    AddtoList sWhatMotor & ". The interlock chain will now be tested. Switch the four laser switches to the up position and click next ", True, True, True
    Print #1, "<H3>" & sWhatMotor & "</H3>"
    KeyResponse = ""
    Do While KeyResponse = ""
            DoEvents
    Loop
    If KeyResponse = "STOP" Then
        TestInterlock = False
        Exit Function
    End If
    CommandNext.Visible = False
    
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
    AddtoList "Interlock tests passed.", False, True, True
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
Private Function ShutterCurrent(ClsdPos As Integer) As Boolean
Dim v As Variant
Dim d1 As Long
Dim d2 As Long
Dim Current5V As Single
Dim MaxCurrent5V As Single
Dim TransitCurrent5V(100) As Single
Dim TransitCurrent5Vh(100) As Byte
Dim TransitCurrent5Vl(100) As Byte
Dim TransitTime5V(1000) As Single
Dim OpnPos As Integer
Dim x As Integer
Dim temp As Single
Dim tm As Single
Dim sttm As Single




' move to closed position
    d1 = Int(ClsdPos / 256)
    d2 = Int(ClsdPos - d1 * 256)
    v = fPassThrough(7, 0, CByte(d1), CByte(d2))
    TimeDelay (2)
' erase max current measurement
    v = fPassThrough(6, 138, 0, 5)
' measure current at 5V
    v = fPassThrough(6, 139, 5, 0)
    Current5V = (v(4) And 3) * 256 + v(5)
    Current5V = (Current5V / 1024) * 5 * 2
' measure max current as 5V
    v = fPassThrough(6, 139, 15, 0)
    MaxCurrent5V = (v(4) And 3) * 256 + v(5)
    MaxCurrent5V = (MaxCurrent5V / 1024) * 5 * 2
' set shutter target to closed position - 1500
    OpnPos = ClsdPos - 1500
    d1 = Int(OpnPos / 256)
    d2 = Int(OpnPos - d1 * 256)
    v = fPassThrough(7, 0, CByte(d1), CByte(d2))
' on a loop measure current on 5V for 1 second
    sttm = Timer
    For x = 0 To 100
        v = fPassThrough(6, 139, 5, 0)
        TransitCurrent5Vh(x) = v(4)
        TransitCurrent5Vl(x) = v(5)
'        TransitCurrent5V(x) = (v(4) And 3) * 256 + v(5)
        TransitTime5V(x) = Timer
    Next
    Open "temp.csv" For Output As 99
    For x = 0 To 100
        TransitCurrent5V(x) = (TransitCurrent5Vh(x) And 3) * 256 + TransitCurrent5Vl(x)
        TransitCurrent5V(x) = (TransitCurrent5V(x) / 1024) * 5 * 2
        TransitCurrent5V(x) = TransitCurrent5V(x) - Current5V
        TransitTime5V(x) = TransitTime5V(x) - sttm
        Print #99, Str(TransitTime5V(x)) & "," & Str(TransitCurrent5V(x))
    Next
    Close #99

' measure max 5V current

' close shutter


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
    AddtoList sWhatMotor & ". If the slit assembly fails to operate or exhibits unusual behavior then click STOP to abort the test.", True, True, True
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
            v = fPassThrough(addr, 130, CByte(d2), CByte(d3))  ' send a relative move
        Else
            v = fPassThrough(addr, 131, 0, 0)    ' send abort move
        End If
        v = fPassThrough(addr, 128, 0, 0)        ' check status
        If (v(5) And swMask) <> 0 Then swMotor = True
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
Dim x As Integer
Dim v As Variant
Dim Vers As Single
Dim lstString As String
Dim sVers As String
Dim testNumber As Integer
Dim addressSpan As Integer
    CheckEnableIntWiz.Value = 0
    AddtoList "Scanning " & SysName & " address space.  Please wait...", True, True, True
    AddtoList ".", False, True, False
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    Print #1, "<H3>Detected stage list and firmware version summary</H3>"
    Print #1, "<TABLE border=1><TR><TH>Address</TH><TH>Firmware version</TH><TH>Stage description</TH><TH>Status</TH></TR>"
    testNumber = 0
    addressSpan = Val(strGetINI(gstrINIFile, "address span", "Addspan", "127"))
    
    keys(vbKeyEscape) = False
    Me.KeyPreview = True
    For x = 0 To addressSpan
        TestListPassFail(x) = "N" ' for not to be tested
        AddtoList ".", False, False, False
        v = fPassThrough(CByte(x), 137, 0, 0)
        If (v(2) = x) And (v(3) = 137) Then
            Vers = v(4) + (v(5) / 100)
            sVers = Str(Vers)
            If v(4) = 0 Then sVers = "0" & sVers
            If v(5) = 0 Then sVers = sVers & "."
            If (v(5) - (Int(v(5) / 10) * 10)) = 0 Then sVers = sVers & "0"
            lstString = Str(x) & Chr(9) & Chr(9) & sVers & Chr(9) & Chr(9) & TestList(x, 0)
            If TestList(x, 1) <> "ignore" Then
                TestListPassFail(x) = "U" ' for untested
                ListScan.AddItem TestListPassFail(x) & lstString
                NewTestIndex(testNumber) = x   ' cross reference test number index with table position
                testNumber = testNumber + 1
                If Vers = fwVers(x) Then
                    Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & sVers & "</TD><TD>" & TestList(x, 0) & "</TD><TD>correct version</TD></TR>"
                Else
                    Print #1, "<TR><TD>" & Str(x) & "</TD><TD>" & sVers & "</TD><TD>" & TestList(x, 0) & "</TD><TD>wrong version (" & Str(fwVers(x)) & " expected)</TD></TR>"
                    If MsgBox("Click Ok to continue or Cancel to abort test?", vbOKCancel, "Incorrect firmware version") = vbCancel Then
                        AddtoList "Test aborted due wrong firmware version.", False, True, True
                        TimeDelay (2)
                        testNumber = 0
                        Exit For
                    End If
                End If
            End If
        Else
            TestList(x, 1) = "ignore"    ' clear test from list
        End If
        DoEvents
        If keys(vbKeyEscape) Then Exit For
    Next
    Print #1, "</TABLE>"
    Me.KeyPreview = False
    CheckEnableIntWiz.Value = 1
    
    Print #1, "<HR SIZE=4 WIDTH=""100%"">"
    AddtoList "Scan complete.", True, True, True
    inViaScan = testNumber
   
    
End Function


Private Sub CommandYes_Click()
KeyResponse = "YES"

End Sub

Private Sub Form_Load()
    
    Dim x As Integer
    Dim MinInterval As Long
    Dim sFileNameAddressLUT As String

    inViaDisconnected = False
    FormSystemTest.Top = 0
    FormSystemTest.Left = 0
    CheckEnableIntWiz.Enabled = False
    CheckEnableIntWiz.Value = 0
'    FormPoduleTest.Width = 10890
'    TimerWobbleFutaba.Enabled = False
    CommandStart.Visible = True
    CommandNext.Visible = False
    CommandYes.Visible = False
    CommandNo.Visible = False
    CommandStop.Visible = False
    CommandCopy.Visible = False
    Drive1.Visible = False

    Label2.Visible = False
    CommandReport.Visible = False
    TextSerialNumber.Visible = False
    Textoperator.Visible = False
    Label3.Visible = False
    fwVersion = "0.24  31/05/2024"
    gstrINIFile = App.Path & "\config.ini"                     ' store the location of the INI file
    Timer1.Enabled = False
    fraAnyCommand.Visible = False
    FrameNotes.Visible = False
    FrameNotes.Top = 120
    FrameNotes.Left = 600
    FrameNotes.Width = 11655
    FrameNotes.Height = 8655
    Labelversion.Caption = "Version " & fwVersion

'    Call CommSetup
    USBorSerial = True
    SysName = "RA802"
    sFileNameAddressLUT = "\RA802Addresses.csv"                   ' assume RA802 is target
    Call Open_USB("RA802")
    If USBorSerial = False Then
        sFileNameAddressLUT = "\Addresses.csv"                   ' didn't find an RA802 so target is inVia
        SysName = "inVia"
        USBorSerial = True
        Call Open_USB("SEMSCA")
    End If
    If USBorSerial = False Then
        USBorSerial = True
        Call Open_USB("MSC20")
    End If
    Label1.Caption = SysName & " system test"
    
    If USBorSerial = False Then
        Call CommSetup ' open serial port
        Picture2.Visible = True
        Picture1.Visible = False
    Else
        Picture1.Visible = True
        Picture2.Visible = False
    End If
'    MaxOps = 20
'    TestProgress = 1
'    Call DefineEERPOM
    
    TextMessage.Text = "This software tests the " & SysName & " electromechanical assemblies. First the system will be scanned for occupied addresses.  Ensure that " & SysName & " is switched on and click on start."
    CommandShCurrentTest.Visible = False
    CommandShCurrentTest.Enabled = False
    Call LoadInTestData(sFileNameAddressLUT)
    
End Sub
Private Sub Form_Unload(Cancel As Integer)
Call CleanClose
Close #1
Unload Me

End Sub

Private Sub AnyCommand()
Dim v As Variant

If IsNumeric(itxtAddress.Text) And IsNumeric(itxtCommand.Text) And IsNumeric(itxtData1.Text) And IsNumeric(itxtData2.Text) Then
    v = fPassThrough(CByte(itxtAddress.Text), CByte(itxtCommand.Text), CByte(itxtData1.Text), CByte(itxtData2.Text))
    If v(1) = 4 Then
        txtResultAddress = "ER"
        txtResultCommand = "ER"
        txtResultData1 = "ER"
        txtResultData2 = "ER"
    Else
        txtResultAddress = v(2)
        txtResultCommand = v(3)
        txtResultData1 = v(4)
        txtResultData2 = v(5)
    End If
Else
    MsgBox "Please enter four values", vbOKOnly
End If

End Sub

'**************************************************************************************
'* Comms parts from here down
'**************************************************************************************
    
Public Function fPassThrough(Add, cmd, Dat1, Dat2 As Byte) As Variant
    Dim wbuffer As String * 8
    Dim rbuffer As String * 8
    Dim cksum As Byte
    Dim icksum As Integer
    If USBorSerial = True Then
        icksum = (Add + cmd + Dat1 + Dat2) And 255
        cksum = CByte(icksum)
        wbuffer = Chr$(0) & Chr$(0) & Chr$(Add) & Chr$(cmd) & Chr$(Dat1) & Chr$(Dat2) & Chr$(cksum) & Chr$(0)
        fPassThrough = fUSBTalk(wbuffer, 8, rbuffer)
    Else
        fPassThrough = fSerial(Add, cmd, Dat1, Dat2)
    End If
    
        
End Function
Public Function fgetAllBlackBox(index As Integer) As Variant
    Dim wbuffer As String * 8
    Dim rbuffer As String * 20000
    wbuffer = Chr$(1) & Chr$(3) & Chr$(index) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(0) & Chr$(0)
    fgetAllBlackBox = fUSBTalk(wbuffer, 20000, rbuffer)
End Function

Public Function fSerial(Add, cmd, Dat1, Dat2 As Byte) As Variant
    Dim cksum As Byte
    Dim icksum As Integer
    Dim dataComm As Variant
    Dim data(4) As Byte
    Dim indata(7) As Byte
    Dim lByteCount As Integer
    Dim vardata As Variant
    Dim bytedata As Variant
    Dim x As Integer
    Dim Y As Integer
    Dim sTime As Single
    Dim sTimeOut As Single
    
    icksum = (Add + cmd + Dat1 + Dat2) And 255
    cksum = CByte(icksum)
    data(0) = Add
    data(1) = cmd
    data(2) = Dat1
    data(3) = Dat2
    data(4) = cksum
    dataComm = data
    MSComm485.Output = dataComm
    Comtimeout = False
    For x = 0 To 7
        indata(x) = 0
    Next
    sTimeOut = Timer
    Do Until (MSComm485.InBufferCount = 5 Or Comtimeout = True)
        sTime = Timer
        If sTime < sTimeOut Then Comtimeout = True ' gone passed midnight
        If sTime > (sTimeOut + 0.2) Then Comtimeout = True ' one second has passed
    Loop
    If Comtimeout = False Then
        lByteCount = MSComm485.InBufferCount
        MSComm485.InputLen = lByteCount
        vardata = MSComm485.Input
        ReDim bytedata(lByteCount - 1)
        bytedata = vardata
        indata(2) = bytedata(0)
        indata(3) = bytedata(1)
        indata(4) = bytedata(2)
        indata(5) = bytedata(3)
    Else ' clear buffer
        lByteCount = MSComm485.InBufferCount
        MSComm485.InputLen = lByteCount
        vardata = MSComm485.Input
        
        MsgBox ("Serial comms error - Make sure the podule is connected")
    End If
    fSerial = indata
    
End Function


Public Function fUSBTalk(wbuffer As String, numRead As Long, ByVal rbuffer As String) As Variant
    Dim i As Long, v As Variant
    Dim btReturn As Long
    Dim bSent As Long
    Dim fts As Long: fts = FT_OK
    Dim cbWrote As Long: cbWrote = 0
    Dim cbRead As Long: cbRead = 0
    Dim x As Long
    
    btReturn = 8
    fts = FT_Write(handle, wbuffer, 8, cbWrote)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_Write", "failed to write buffer"
    
    fts = FT_Read(handle, rbuffer, numRead, cbRead)
    If fts <> FT_OK Then Err.Raise vbObjectError + fts, "FT_Read", "failed to read buffer"
    Dim w() As Byte
    x = Len(rbuffer) - 1
    ReDim w(x)
    
    For i = 0 To x
        w(i) = Asc(Mid(rbuffer, (i + 1), 1))
    Next
    v = w
    fUSBTalk = v
    Exit Function
    
ErrorHandler:
    Call DisplayError
    Unload Me


End Function

Public Sub CommSetup()
    'Set MSComm485 = CreateObject("MSCommLib.MSComm")
    Dim sPort As String
    
On Error GoTo ErrorHandler

    sPort = strGetINI(gstrINIFile, "options", "port", "1")
    ' read the data from the INI file
    glngPort = Val(sPort)
    gstrBaud = strGetINI(gstrINIFile, "options", "baud", "115200")
    'gbytAddress = val(strGetINI(gstrINIFile, "options", "address", "1"))

    With MSComm485                                           ' set up the CommControl device
        If .PortOpen = True Then .PortOpen = False
        .Settings = gstrBaud & ",n,8,1"
        .InputMode = comInputModeBinary
        .CommPort = glngPort
        .RTSEnable = True
        .RThreshold = 5
        .PortOpen = True
        LabelPortType.Caption = "Port " & sPort
    End With
Exit Sub
ErrorHandler:
    MsgBox "Error opening serial port"
    End
    frmOptions.Show vbModal

    
End Sub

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
    LabelPortType.Caption = sName

    Exit Sub
    
ErrorHandler:
'    MsgBox "Error: " & err.Description, vbOKOnly
    If handle <> 0 Then FT_Close handle
    USBorSerial = False
End Sub
Private Sub CleanClose()
Dim fts As Long: fts = FT_OK

If USBorSerial = True Then

    On Error GoTo Error_Handler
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





