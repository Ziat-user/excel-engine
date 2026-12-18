Option Explicit

' Every Win32 declaration lives here. PtrSafe works in both 32-bit and 64-bit Office.
Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Public Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef value As Currency) As Long
Public Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef value As Currency) As Long
' Negative while the key is down. The lowest bit is unreliable and not used.
Public Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Public Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr

' MSG with C alignment; the trailing Long pads it to the 64-bit size and is unused.
Public Type WinPoint
    X As Long
    Y As Long
End Type
Public Type WinMessage
    hwnd As LongPtr
    message As Long
    wParam As LongPtr
    lParam As LongPtr
    time As Long
    pt As WinPoint
    padding As Long
End Type
' The mouse pointer in screen pixels.
Public Declare PtrSafe Function GetCursorPos Lib "user32" (ByRef point As WinPoint) As Long
Public Declare PtrSafe Function PeekMessage Lib "user32" Alias "PeekMessageW" (ByRef msg As WinMessage, ByVal hwnd As LongPtr, ByVal filterMin As Long, ByVal filterMax As Long, ByVal removeFlags As Long) As Long
Public Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
' Strings go as StrPtr: a ByVal String would be converted to ANSI.
Public Declare PtrSafe Function mciSendStringW Lib "winmm" (ByVal command As LongPtr, ByVal returnText As LongPtr, ByVal returnLength As Long, ByVal callback As LongPtr) As Long

Public Function ClockSeconds() As Double
    Static frequency As Currency
    Dim value As Currency
    If frequency = 0 Then QueryPerformanceFrequency frequency
    QueryPerformanceCounter value
    ClockSeconds = value / frequency
End Function

' The Application.OnKey codes that stop a key from reaching the sheet. Shift and Ctrl alone
' never start editing, so they have none; nor has the mouse button.
Public Function OnKeyCodes(ByVal name As String) As Variant
    Select Case name
        Case "Left": OnKeyCodes = Array("{LEFT}")
        Case "Up": OnKeyCodes = Array("{UP}")
        Case "Right": OnKeyCodes = Array("{RIGHT}")
        Case "Down": OnKeyCodes = Array("{DOWN}")
        Case "Space": OnKeyCodes = Array(" ")
        Case "Enter": OnKeyCodes = Array("~", "{ENTER}")
        Case "Escape": OnKeyCodes = Array("{ESC}")
        Case "Tab": OnKeyCodes = Array("{TAB}")
        Case "Shift", "Ctrl", "MouseLeft": OnKeyCodes = Array()
        Case Else: OnKeyCodes = Array(LCase$(name))
    End Select
End Function

' Key names usable in Input / Bindings, mapped to Windows virtual-key codes. 0 means unknown.
Public Function KeyCode(ByVal name As Variant) As Long
    ' A digit typed into a cell arrives as a number.
    If VarType(name) = vbDouble Then
        If name >= 0 And name <= 9 And name = Fix(name) Then name = CStr(name)
    End If
    If VarType(name) <> vbString Then Exit Function
    Select Case name
        Case "Left": KeyCode = 37
        Case "Up": KeyCode = 38
        Case "Right": KeyCode = 39
        Case "Down": KeyCode = 40
        Case "Space": KeyCode = 32
        Case "Enter": KeyCode = 13
        Case "Shift": KeyCode = 16
        Case "Ctrl": KeyCode = 17
        Case "Escape": KeyCode = 27
        Case "Tab": KeyCode = 9
        Case "MouseLeft": KeyCode = 1
        Case Else
            If Len(name) = 1 Then
                If name Like "[A-Z]" Or name Like "[0-9]" Then KeyCode = AscW(name)
            End If
    End Select
End Function
