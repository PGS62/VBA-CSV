Attribute VB_Name = "Module1"
Option Explicit
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long

Private Declare PtrSafe Function SendInput Lib "user32" (ByVal nInputs As Long, pInputs As Any, ByVal cbSize As Long) As Long

#If Win64 Then
Private Const INPUT_SIZE As Long = 40   ' sizeof(INPUT) on 64-bit
Private Const KI_OFFSET As Long = 8     ' offset of the KEYBDINPUT within INPUT
#Else
Private Const INPUT_SIZE As Long = 28
Private Const KI_OFFSET As Long = 4
#End If

' Types one character, whatever the keyboard layout, via SendInput with KEYEVENTF_UNICODE
' (key down, then key up). For characters Application.SendKeys can't send, such as Greek letters.
Sub SendUnicodeChar(ch As String)
    Dim b() As Byte
    Dim code As Long
    ReDim b(0 To 2 * INPUT_SIZE - 1)
    code = AscW(ch) And &HFFFF&
    b(0) = 1                                   ' INPUT_KEYBOARD
    b(KI_OFFSET + 2) = code And &HFF           ' wScan = the UTF-16 code unit
    b(KI_OFFSET + 3) = code \ 256
    b(KI_OFFSET + 4) = 4                       ' KEYEVENTF_UNICODE
    b(INPUT_SIZE) = 1
    b(INPUT_SIZE + KI_OFFSET + 2) = code And &HFF
    b(INPUT_SIZE + KI_OFFSET + 3) = code \ 256
    b(INPUT_SIZE + KI_OFFSET + 4) = 6          ' KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP
    SendInput 2, b(0), INPUT_SIZE
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : sElapsedTime
' Author    : Philip Swannell
' Date      : 16-Jun-2013
' Purpose   : Retrieves the current value of the performance counter, which is a high resolution (<1us)
'             time stamp that can be used for time-interval measurements.
'
'             See http://msdn.microsoft.com/en-us/library/windows/desktop/ms644904(v=vs.85).aspx
' -----------------------------------------------------------------------------------------------------------------------
Function sElapsedTime() As Double
          Dim a As Currency
          Dim b As Currency
1         On Error GoTo ErrHandler

2         QueryPerformanceCounter a
3         QueryPerformanceFrequency b
4         sElapsedTime = a / b

5         Exit Function
ErrHandler:
6         Err.Raise vbObjectError + 1, , "#sElapsedTime (line " & CStr(Erl) + "): " & Err.Description & "!"
End Function

Function AddCurleys(x As String)
1     Select Case x
      Case "=", "(", ")", "+", "-", "*", "[", "]"
2     AddCurleys = "{" & x & "}"
3     Case Else
4     AddCurleys = x
5     End Select
End Function


Sub MakeGIF()
          Dim Keys As Variant
          Dim Key As String
          Dim i As Long, j As Long
          Dim t1 As Double
          Dim DelayAfter As Double
          Dim DelayBetween As Double
          Dim waitTime As Double
          Dim OtherCommand As String
          Dim shInstructions As Worksheet
          Dim SpeedFactor As Double
          
          SpeedFactor = 1
          On Error Resume Next
          SpeedFactor = ActiveSheet.Range("SpeedFactor").Value
1         On Error GoTo ErrHandler

2         Set shInstructions = ActiveSheet
3         AppActivate shInstructions.Range("WindowToActivate").Value
4         shInstructions.Calculate
5         With shInstructions.Range("keys")
6             Keys = Range(.Offset(0, 0), .Offset(-1, 0).End(xlDown)).Value
7         End With

8         For i = 1 To UBound(Keys, 1)
9             DelayAfter = shInstructions.Range("DelayAfter").Offset(i - 1).Value * SpeedFactor
10            DelayBetween = shInstructions.Range("DelayBetween").Offset(i - 1).Value * SpeedFactor
11            OtherCommand = shInstructions.Range("OtherCommand").Offset(i - 1).Value
12            Key = Keys(i, 1)

13            If InStr(Key, "{") > 0 Then
14                Application.SendKeys Keys(i, 1)
15            Else
16                For j = 1 To Len(Key)

17                    If AscW(Mid$(Key, j, 1)) > 127 Or AscW(Mid$(Key, j, 1)) < 0 Then
18                        SendUnicodeChar Mid$(Key, j, 1)
19                    Else
20                        Application.SendKeys AddCurleys(Mid$(Key, j, 1))
21                    End If
22                    If DelayBetween > 0 Then
23                        t1 = sElapsedTime()
24                        While sElapsedTime() < t1 + DelayBetween
25                            DoEvents
26                        Wend
27                    End If
28                Next j
29            End If
30            If DelayAfter > 0 Then
31                t1 = sElapsedTime()
32                Do
33                    waitTime = DelayAfter - sElapsedTime() + t1
34                    If waitTime <= 0 Then
35                        Application.StatusBar = False
36                        DoEvents
37                        Exit Do
38                    End If

39                    Application.StatusBar = Format(waitTime, "#0")
40                    DoEvents
41                Loop
42            End If
43            DoOtherCommand OtherCommand
44        Next i

45        Exit Sub
ErrHandler:
46        MsgBox "#MakeGIF (line " & CStr(Erl) + "): " & Err.Description & "!"
End Sub

Sub DoOtherCommand(Command As String)
1         On Error GoTo ErrHandler
2         Select Case LCase(Command)

              Case LCase("ReActivateWindow")
                  AppActivate ActiveWindow.Caption
3                 AppActivate ActiveSheet.Range("WindowToActivate").Value
4             Case ""
                  'Do nothing
5             Case Else
6                 Err.Raise vbObjectError + 1, , "Command '" + Command + "' not recognised"
7         End Select

8         Exit Sub
ErrHandler:
9         Err.Raise vbObjectError + 1, , "#DoOtherCommand (line " & CStr(Erl) + "): " & Err.Description & "!"
End Sub

