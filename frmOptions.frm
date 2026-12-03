VERSION 5.00
Object = "{C20B9654-896E-49A2-A0CA-7E4E6D916987}#5.0#0"; "SPDactiveX2.ocx"
Begin VB.Form frmOptions 
   Caption         =   "Options"
   ClientHeight    =   2280
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   2940
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2280
   ScaleWidth      =   2940
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Timer interval"
      Height          =   735
      Left            =   120
      TabIndex        =   7
      Top             =   960
      Width           =   2775
      Begin SPDactiveX.IntegerBox IntegerBoxInterval 
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   360
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   450
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxValue        =   1000
         MinValue        =   0
         Text            =   "50"
      End
      Begin VB.Label Label5 
         Caption         =   "ms"
         Height          =   255
         Left            =   840
         TabIndex        =   9
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Serial Port..."
      Height          =   975
      Left            =   120
      TabIndex        =   4
      Top             =   0
      Width           =   2775
      Begin VB.ComboBox cboBaud 
         Height          =   315
         Left            =   1440
         TabIndex        =   1
         Top             =   480
         Width           =   1200
      End
      Begin VB.ComboBox cboPort 
         Height          =   315
         Left            =   120
         TabIndex        =   0
         Top             =   480
         Width           =   1200
      End
      Begin VB.Label Label2 
         Caption         =   "Baud:"
         Height          =   255
         Left            =   1440
         TabIndex        =   6
         Top             =   240
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Port:"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   1800
      Width           =   1095
   End
End
Attribute VB_Name = "frmOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
On Error GoTo ErrorHandler
    
Dim x As Integer
Dim Scom As String

For x = 1 To 20
    Scom = "COM" & Str(x)
    cboPort.AddItem Scom
Next
    cboPort.AddItem "None"
        
    cboBaud.AddItem "300"
    cboBaud.AddItem "1200"
    cboBaud.AddItem "2400"
    cboBaud.AddItem "4800"
    cboBaud.AddItem "9600"
    cboBaud.AddItem "19200"
    cboBaud.AddItem "38400"
    cboBaud.AddItem "57600"
    cboBaud.AddItem "115200"
    
    IntegerBoxInterval.Text = strGetINI(gstrINIFile, "timer", "interval", "1")
    cboPort.ListIndex = Val(strGetINI(gstrINIFile, "options", "port", "1")) - 1
    cboBaud.Text = strGetINI(gstrINIFile, "options", "baud", "115200")
Exit Sub

ErrorHandler:
    If MsgBox(Err.Description, 1) = 2 Then End

End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrorHandler
    
    writeINI gstrINIFile, "options", "port", cboPort.ListIndex + 1
    writeINI gstrINIFile, "options", "baud", cboBaud.Text
    writeINI gstrINIFile, "timer", "interval", IntegerBoxInterval.Text
    Call FormSystemTest.CommSetup
    Unload Me
    
Exit Sub

ErrorHandler:
    If MsgBox(Err.Description, 1) = 2 Then End

End Sub
Private Sub cmdCancel_Click()
On Error GoTo ErrorHandler
    
    Unload Me
    
Exit Sub

ErrorHandler:
    If MsgBox(Err.Description, 1) = 2 Then End

End Sub

