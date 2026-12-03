Attribute VB_Name = "modPublic"
Option Explicit

Public gstrINIFile As String
Public glngPort As Long
Public gstrBaud As String
Public gbytAddress As Byte

Declare Function GetPrivateProfileString Lib "Kernel32" Alias "GetPrivateProfileStringA" (ByVal strApplicationName As String, ByVal anyKeyName As Any, ByVal strDefault As String, ByVal strReturnedString As String, ByVal lngSize As Long, ByVal strFileName As String) As Long
Declare Function WritePrivateProfileString Lib "Kernel32" Alias "WritePrivateProfileStringA" (ByVal strApplicationName As String, ByVal anyKeyName As Any, ByVal anyString As Any, ByVal strFileName As String) As Long
Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long


Sub Main()
    
    FormSystemTest.Show
    
    
End Sub

Public Function strGetINI(strINIFile As String, strSection As String, strKey As String, strDefault As String) As String
    
    Dim strTemp As String * 256
    Dim intLength As Integer
    
    strTemp = Space$(256)
    intLength = GetPrivateProfileString(strSection, strKey, strDefault, strTemp, 255, strINIFile)
    strGetINI = Left$(strTemp, intLength)
    
End Function

Public Sub writeINI(strINIFile As String, strSection As String, strKey As String, strValue As String)

    Dim intCt As Integer
    Dim strTemp As String
    
    strTemp = strValue
    
    'Replace any CR/LF characters with spaces
    For intCt = 1 To Len(strValue)
        If Mid$(strValue, intCt, 1) = vbCr Or Mid$(strValue, intCt, 1) = vbLf Then Mid$(strValue, intCt) = " "
    Next intCt
    
    intCt = WritePrivateProfileString(strSection, strKey, strTemp, strINIFile)
    
End Sub

