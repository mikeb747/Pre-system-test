Attribute VB_Name = "FTDI"
'
' VB declarations for the FTDI D2XX API.
'

Public Declare Function FT_Open Lib "FTD2XX.DLL" (ByVal deviceNumber As Long, ByRef handle As Long) As Long
Public Declare Function FT_OpenEx Lib "FTD2XX.DLL" (ByVal arg1 As String, ByVal Flags As Long, ByRef handle As Long) As Long
Public Declare Function FT_Close Lib "FTD2XX.DLL" (ByVal handle As Long) As Long
Public Declare Function FT_Read Lib "FTD2XX.DLL" (ByVal handle As Long, ByVal lpBuffer As String, ByVal cbBuffer As Long, _
    ByRef cbRead As Long) As Long
Public Declare Function FT_Write Lib "FTD2XX.DLL" (ByVal handle As Long, ByVal lpBuffer As String, ByVal cbBuffer As Long, _
    ByRef cbWrote As Long) As Long
Public Declare Function FT_ResetDevice Lib "FTD2XX.DLL" (ByVal handle As Long) As Long
Public Declare Function FT_SetTimeouts Lib "FTD2XX.DLL" (ByVal handle As Long, ByVal ReadTimeout As Long, ByVal WriteTimeout As Long) As Long
Public Declare Function FT_GetStatus Lib "FTD2XX.DLL" (ByVal handle As Long, ByRef rxBytes As Long, ByRef txBytes As Long, ByRef events As Long) As Long
Public Declare Function FT_SetLatencyTimer Lib "FTD2XX.DLL" (ByVal handle As Long, ByVal latency As Byte) As Long
Public Declare Function FT_GetLatencyTimer Lib "FTD2XX.DLL" (ByVal handle As Long, ByRef latency As Byte) As Long

Public Const FT_OK = 0
Public Const FT_INVALID_HANDLE = 1

Public Const FT_OPEN_BY_SERIAL_NUMBER = 1
Public Const FT_OPEN_BY_DESCRIPTION = 2
Public Const FT_OPEN_BY_LOCATION = 4


Public Type FT_DEVICE_LIST_NODE
    Flags As Long
    DeviceType As Long
    ID As Long
    LocId As Long
    SerialNumber As String * 16
    Description As String * 64
    ftHandle As Long
End Type

Public Const FT_FLAGS_OPENED = 1

Public Declare Function FT_CreateDeviceInfoList Lib "FTD2XX.DLL" (ByRef count As Long) As Long
Public Declare Function FT_GetDeviceInfoDetail Lib "FTD2XX.DLL" (ByVal index As Long, ByRef Flags As Long, ByRef DeviceType As Long, _
    ByRef ID As Long, ByRef LocId As Long, ByVal SerialNumber As String, ByVal Description As String, ByRef handle As Long) As Long

'
' Timing - use the NT high performance counters
'
Declare Function QueryPerformanceCounter Lib "Kernel32" (ByRef X As Currency) As Boolean
Declare Function QueryPerformanceFrequency Lib "Kernel32" (ByRef X As Currency) As Boolean

