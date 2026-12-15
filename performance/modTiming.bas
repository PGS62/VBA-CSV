Attribute VB_Name = "modTiming"
' VBA-CSV

' Copyright (C) 2026 - Philip Swannell
' License MIT (https://opensource.org/licenses/MIT)
' Documentation: https://pgs62.github.io/VBA-CSV/

' Times three ways of reading a CSV file into a worksheet, each entered as a formula in cell A1 of
' the first worksheet:
'   VBA        =CSVRead_VBA(File,TRUE)  - modCSVReadWrite's CSVRead, through the wrapper below
'   Add-in     =CSVRead_DNA(File,TRUE)  - the C# add-in's CSVRead (CSVRead_DNA is its hidden alias)
'   IMPORTCSV  =IMPORTCSV(File)         - Excel's own function
' A time runs from just before the formula is entered until the result is in the cells.
'
' IMPORTCSV calculates in the background, showing #BUSY! meanwhile, and it can only finish when no
' macro is running: neither Application.CalculateUntilAsyncQueriesDone nor a loop calling DoEvents
' waits for it. So each step enters a formula and ends; Excel's AfterCalculate event (see class
' clsTimingEvents) notes the time once A1 is no longer #BUSY!, and schedules the next step with
' Application.OnTime. All three functions are timed in the same way.
'
' Run-Timings.ps1 sets this up in a new, hidden Excel; see the comments there.

Option Explicit

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long

Private Type TimingTask
    Method As String
    FileName As String
    Rows As Long
    Cols As Long
    Run As Long
End Type

Private Const ErrBusy As Long = 2051          '#BUSY!
Private Const TimeoutSeconds As Long = 900

Private m_Tasks() As TimingTask
Private m_NumTasks As Long
Private m_Current As Long
Private m_ResultsFile As String
Private m_Events As clsTimingEvents
Private m_Waiting As Boolean
Private m_Start As Double
Private m_Done As Boolean

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CSVRead_VBA
' Purpose    : The VBA module's CSVRead under another name, so that a formula can't call the add-in's CSVRead instead.
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVRead_VBA(FileName As String, Optional ConvertTypes As Variant = False) As Variant
    CSVRead_VBA = modCSVReadWrite.CSVRead(FileName, ConvertTypes)
End Function

Private Function Tick() As Double
    Dim Count As Currency
    Dim Frequency As Currency
    QueryPerformanceCounter Count
    QueryPerformanceFrequency Frequency
    Tick = Count / Frequency
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : StartTimings
' Purpose    : Starts timing and returns at once; TimingsDone says when all is finished.
' Parameters :
'  Files      : The files, separated by "|", each as Rows,Cols,FileName.
'  Runs       : How many times to time each method on each file. Each run times the three methods in turn, in the order
'               VBA, Add-in, IMPORTCSV, then the next run starts, so a slow moment on the PC doesn't fall on one method's
'               runs alone.
'  ResultsFile: A CSV file of results, one line per timing, written as it goes.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub StartTimings(Files As String, Runs As Long, ResultsFile As String)
    Dim FileSpecs() As String
    Dim Parts() As String
    Dim Methods As Variant
    Dim i As Long, r As Long, m As Long
    Dim FileNum As Integer

    Methods = Array("VBA", "Add-in", "IMPORTCSV")
    FileSpecs = Split(Files, "|")
    m_NumTasks = (UBound(FileSpecs) + 1) * Runs * 3
    ReDim m_Tasks(1 To m_NumTasks)
    m_NumTasks = 0
    For i = 0 To UBound(FileSpecs)
        Parts = Split(FileSpecs(i), ",", 3)
        For r = 1 To Runs
            For m = 0 To 2
                m_NumTasks = m_NumTasks + 1
                With m_Tasks(m_NumTasks)
                    .Rows = CLng(Parts(0))
                    .Cols = CLng(Parts(1))
                    .FileName = Parts(2)
                    .Run = r
                    .Method = Methods(m)
                End With
            Next m
        Next r
    Next i

    m_ResultsFile = ResultsFile
    FileNum = FreeFile
    Open m_ResultsFile For Output As #FileNum
    Print #FileNum, "Method,Rows,Cols,Run,Seconds,ResultRows,ResultCols,LastValue"
    Close #FileNum

    Set m_Events = New clsTimingEvents
    Set m_Events.App = Application
    m_Current = 0
    m_Done = False
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!NextTiming"
End Sub

Public Function TimingsDone() As Boolean
    TimingsDone = m_Done
End Function

Public Function TimingsProgress() As String
    TimingsProgress = m_Current & " of " & m_NumTasks
End Function

Private Function Formula(Task As TimingTask) As String
    Select Case Task.Method
        Case "VBA"
            Formula = "=CSVRead_VBA(""" & Task.FileName & """,TRUE)"
        Case "Add-in"
            Formula = "=CSVRead_DNA(""" & Task.FileName & """,TRUE)"
        Case "IMPORTCSV"
            Formula = "=IMPORTCSV(""" & Task.FileName & """)"
    End Select
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : NextTiming
' Purpose    : Clears the sheet, then enters the next task's formula with the clock running, and ends.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub NextTiming()
    Dim Target As Range

    m_Current = m_Current + 1
    If m_Current > m_NumTasks Then
        Set m_Events = Nothing
        m_Done = True
        Exit Sub
    End If

    Set Target = ThisWorkbook.Worksheets(1).Range("A1")
    ThisWorkbook.Worksheets(1).Cells.Clear

    Application.OnTime Now + TimeoutSeconds / 86400#, "'" & ThisWorkbook.Name & "'!'Watchdog " & m_Current & "'"
    m_Waiting = True
    m_Start = Tick
    Target.Formula2 = Formula(m_Tasks(m_Current))
    'For the VBA and the add-in, AfterCalculate has usually fired during the line above.
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AfterCalculate
' Purpose    : Called by clsTimingEvents when Excel finishes a calculation. Once A1 holds the result, notes the time and
'              schedules the next task.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub AfterCalculate()
    Dim Seconds As Double
    Dim Value As Variant

    If Not m_Waiting Then Exit Sub
    Value = ThisWorkbook.Worksheets(1).Range("A1").Value
    If IsError(Value) Then
        If CLng(Value) = ErrBusy Then Exit Sub
    End If
    Seconds = Tick - m_Start
    m_Waiting = False
    Record Seconds
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!NextTiming"
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Watchdog
' Purpose    : Records a task that hasn't finished after TimeoutSeconds as timed out (-1), and moves on.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub Watchdog(TaskNumber As Long)
    If m_Waiting And TaskNumber = m_Current Then
        m_Waiting = False
        Record -1
        Application.OnTime Now, "'" & ThisWorkbook.Name & "'!NextTiming"
    End If
End Sub

' Appends a line to the results file: the time, and the size and last value of the result, as a check that the whole
' file was read.
Private Sub Record(Seconds As Double)
    Dim Anchor As Range
    Dim Spill As Range
    Dim LastValue As String
    Dim ResultRows As Long, ResultCols As Long
    Dim FileNum As Integer

    Set Anchor = ThisWorkbook.Worksheets(1).Range("A1")
    On Error Resume Next
    Set Spill = Anchor.SpillingToRange
    On Error GoTo 0
    If Spill Is Nothing Then
        ResultRows = 1: ResultCols = 1
        LastValue = Anchor.Text
    Else
        ResultRows = Spill.Rows.Count
        ResultCols = Spill.Columns.Count
        LastValue = CStr(Spill.Cells(ResultRows, ResultCols).Value2)
    End If

    With m_Tasks(m_Current)
        FileNum = FreeFile
        Open m_ResultsFile For Append As #FileNum
        Print #FileNum, .Method & "," & .Rows & "," & .Cols & "," & .Run & "," & _
            Replace(Format$(Seconds, "0.000"), ",", ".") & "," & ResultRows & "," & ResultCols & "," & _
            """" & Replace(LastValue, """", """""") & """"
        Close #FileNum
    End With
End Sub
