Attribute VB_Name = "modCompare"
' Compares the C# port of CSVRead (via COM, CSVReadWrite.ComServer) with the VBA original
' (modCSVReadWrite.bas, imported unmodified alongside this module) and times the two.
' Injected into a new, unsaved workbook by Compare-CSVRead.ps1; never saved anywhere.
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
#End If

Private m_Log As String
Private m_NPass As Long
Private m_NFail As Long
Private m_NSkip As Long
Private m_Skips As String

Private Function Csv() As CSVReadWrite.ComServer
    Static o As CSVReadWrite.ComServer
    If o Is Nothing Then Set o = New CSVReadWrite.ComServer
    Set Csv = o
End Function

Private Function Seconds() As Double
    Dim c As Currency, f As Currency
    QueryPerformanceCounter c
    QueryPerformanceFrequency f
    Seconds = c / f
End Function

' Overwrites %TEMP%\CSVReadWrite-compare\trace.txt with s.
Private Sub Trace(s As String)
    Dim FileNum As Integer
    FileNum = FreeFile
    Open Environ$("Temp") & "\CSVReadWrite-compare\trace.txt" For Output As #FileNum
    Print #FileNum, Left$(s, 300)
    Close #FileNum
End Sub

Private Sub LogLine(s As String)
    m_Log = m_Log & s & vbLf
End Sub

' Control characters shown visibly, long strings cut short.
Private Function Show(x As Variant) As String
    Dim s As String
    If IsError(x) Then
        Show = "CVErr: " & CStr(x)
        Exit Function
    ElseIf IsEmpty(x) Then
        Show = "<Empty>"
        Exit Function
    ElseIf IsArray(x) Then
        Show = "<" & TypeName(x) & ">"
        Exit Function
    End If
    s = CStr(x)
    s = Replace(Replace(Replace(s, vbCr, "<CR>"), vbLf, "<LF>"), vbTab, "<TAB>")
    If Len(s) > 120 Then s = Left$(s, 120) & "..."
    Show = TypeName(x) & " '" & s & "'"
End Function

Private Function NumDims(x As Variant) As Long
    Dim i As Long, y As Long
    On Error GoTo Done
    For i = 1 To 60
        y = LBound(x, i)
    Next i
Done:
    NumDims = i - 1
End Function

Private Function SameScalar(a As Variant, b As Variant) As Boolean
    If VarType(a) <> VarType(b) Then Exit Function
    If IsError(a) Then
        SameScalar = (CStr(a) = CStr(b))
    ElseIf IsEmpty(a) Then
        SameScalar = True
    ElseIf VarType(a) = vbString Then
        SameScalar = (StrComp(a, b, vbBinaryCompare) = 0)
    ElseIf IsNull(a) Then
        SameScalar = True
    Else
        SameScalar = (a = b)
    End If
End Function

' "" if a and b are identical (types, bounds, every element), else what differs.
Public Function Diff(a As Variant, b As Variant) As String
    Dim i As Long, j As Long, nd As Long
    If VarType(a) <> VarType(b) Then
        Diff = "types differ: VBA " & TypeName(a) & " " & Show(a) & ", C# " & TypeName(b) & " " & Show(b)
        Exit Function
    End If
    If Not IsArray(a) Then
        If Not SameScalar(a, b) Then Diff = "VBA " & Show(a) & ", C# " & Show(b)
        Exit Function
    End If
    nd = NumDims(a)
    If nd <> NumDims(b) Then
        Diff = "dimensions differ: " & nd & " vs " & NumDims(b)
        Exit Function
    End If
    For i = 1 To nd
        If LBound(a, i) <> LBound(b, i) Or UBound(a, i) <> UBound(b, i) Then
            Diff = "bounds differ in dimension " & i & ": VBA " & LBound(a, i) & " To " & UBound(a, i) & _
                ", C# " & LBound(b, i) & " To " & UBound(b, i)
            Exit Function
        End If
    Next i
    If nd = 2 Then
        For i = LBound(a, 1) To UBound(a, 1)
            For j = LBound(a, 2) To UBound(a, 2)
                If Not SameScalar(a(i, j), b(i, j)) Then
                    Diff = "element (" & i & "," & j & "): VBA " & Show(a(i, j)) & ", C# " & Show(b(i, j))
                    Exit Function
                End If
            Next j
        Next i
    Else
        Diff = "unexpected " & nd & "-dimensional array"
    End If
End Function

' Calls both implementations with the same arguments (as TestCSVRead passes them on) and
' records whether the results, and HeaderRow, are identical.
Public Sub Cmp(Desc As String, FileName As String, Optional ConvertTypes As Variant = False, _
    Optional ByVal Delimiter As Variant, Optional IgnoreRepeated As Boolean, _
    Optional DateFormat As String = "Y-M-D", Optional Comment As String, Optional IgnoreEmptyLines As Boolean, _
    Optional HeaderRowNum As Long, Optional SkipToRow As Long, Optional ByVal SkipToCol As Variant = 1, _
    Optional NumRows As Long, Optional ByVal NumCols As Variant = 0, Optional TrueStrings As Variant, _
    Optional FalseStrings As Variant, Optional MissingStrings As Variant, Optional ShowMissingsAs As Variant, _
    Optional Encoding As Variant, Optional DecimalSeparator As String)

    Dim R1 As Variant, R2 As Variant, H1 As Variant, H2 As Variant, What As String

    ' Which call was running if Excel crashes
    Trace "VBA " & Desc
    R1 = modCSVReadWrite.CSVRead(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, _
        IgnoreEmptyLines, HeaderRowNum, SkipToRow, SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, _
        MissingStrings, ShowMissingsAs, Encoding, DecimalSeparator, H1)
    Trace "C# " & Desc
    R2 = Csv().CSVRead(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, _
        IgnoreEmptyLines, HeaderRowNum, SkipToRow, SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, _
        MissingStrings, ShowMissingsAs, Encoding, DecimalSeparator, H2)

    If VarType(R2) = vbString Then
        If InStr(R2, "NOT YET PORTED") > 0 Then
            m_NSkip = m_NSkip + 1
            If InStr(m_Skips, Desc) = 0 And Len(m_Skips) < 3000 Then m_Skips = m_Skips & "  " & Desc & vbLf
            Exit Sub
        End If
    End If

    What = Diff(R1, R2)
    If What = "" Then
        What = Diff(H1, H2)
        If What <> "" Then What = "HeaderRow: " & What
    End If
    If What = "" Then
        m_NPass = m_NPass + 1
    Else
        m_NFail = m_NFail + 1
        If m_NFail <= 400 Then LogLine "DIFF " & Desc & ": " & What
    End If
End Sub

' Comparisons over every file in Folder, with a range of arguments, then over CSV text.
Public Function RunComparisons(Folder As String, MaxBytesForVariants As Long) As String
    Dim f As String, p As String, Files As New Collection, v As Variant, Size As Long
    m_Log = "": m_NPass = 0: m_NFail = 0: m_NSkip = 0: m_Skips = ""

    f = Dir(Folder & "*.*")
    Do While f <> ""
        Files.Add f
        f = Dir()
    Loop

    For Each v In Files
        p = Folder & v
        Size = FileLen(p)
        Cmp v & " [defaults]", p
        If Size <= MaxBytesForVariants Then
            Cmp v & " [NumRows 3]", p, NumRows:=3
            Cmp v & " [SkipToRow 2, NumRows 4]", p, SkipToRow:=2, NumRows:=4
            Cmp v & " [SkipToRow 3]", p, SkipToRow:=3
            Cmp v & " [HeaderRowNum 1]", p, HeaderRowNum:=1
            Cmp v & " [HeaderRowNum 1, SkipToRow 1, T]", p, "T", HeaderRowNum:=1, SkipToRow:=1
            Cmp v & " [IgnoreEmptyLines, Comment #]", p, IgnoreEmptyLines:=True, Comment:="#"
            Cmp v & " [IgnoreEmptyLines, NumRows 5]", p, IgnoreEmptyLines:=True, NumRows:=5
            Cmp v & " [IgnoreRepeated]", p, IgnoreRepeated:=True
            Cmp v & " [IgnoreRepeated, NumRows 3]", p, IgnoreRepeated:=True, NumRows:=3
            Cmp v & " [Delimiter FALSE]", p, Delimiter:=False
            Cmp v & " [Delimiter FALSE, SkipToRow 2, NumRows 3]", p, Delimiter:=False, SkipToRow:=2, NumRows:=3
            Cmp v & " [SkipToCol 2, NumCols 2, HeaderRowNum 1]", p, HeaderRowNum:=1, SkipToCol:=2, NumCols:=2
            Cmp v & " [NumCols 7, NumRows 400]", p, NumRows:=400, NumCols:=7
            Cmp v & " [SkipToCol 2, NumCols 9, HeaderRowNum 1]", p, HeaderRowNum:=1, SkipToCol:=2, NumCols:=9
            Cmp v & " [K, ShowMissingsAs NA]", p, "K", ShowMissingsAs:="NA"
            Cmp v & " [T, MissingStrings NA,?]", p, "T", MissingStrings:="NA,?", ShowMissingsAs:=""
            Cmp v & " [T, ShowMissingsAs #N/A]", p, "T", ShowMissingsAs:=CVErr(2042)
            Cmp v & " [ShowMissingsAs 0, NumRows 30]", p, NumRows:=30, ShowMissingsAs:=0
            Cmp v & " [Encoding UTF-8]", p, Encoding:="UTF-8"
            Cmp v & " [Encoding ANSI]", p, Encoding:="ANSI"
            Cmp v & " [Encoding ASCII]", p, Encoding:="ASCII"
            Cmp v & " [Encoding UTF-16]", p, Encoding:="UTF-16"
            Cmp v & " [Encoding UTF-16, NumRows 2]", p, Encoding:="UTF-16", NumRows:=2
            Cmp v & " [Encoding UTF-8, NumRows 2]", p, Encoding:="UTF-8", NumRows:=2
            Cmp v & " [Delimiter ;]", p, Delimiter:=";"
            Cmp v & " [CT by column: 1 T, 2 none]", p, Array(Array(1, "T"), Array(2, ""))
            Cmp v & " [CT by column: 0 K, 2 T, 3 none]", p, Array(Array(0, "K"), Array(2, "T"), Array(3, ""))
            Cmp v & " [Delimiter ab, IgnoreRepeated]", p, Delimiter:="ab", IgnoreRepeated:=True
            Cmp v & " [Delimiter ab, IgnoreRepeated, NumRows 4]", p, Delimiter:="ab", IgnoreRepeated:=True, NumRows:=4
        End If
    Next v

    LogLine "Files: " & Files.Count
    RunTextComparisons
    LogLine "PASSED " & m_NPass & ", FAILED " & m_NFail & ", NOT YET PORTED " & m_NSkip
    If m_Skips <> "" Then LogLine "Not yet ported:" & vbLf & m_Skips
    RunComparisons = m_Log
End Function

' Random CSV-like text from a small alphabet, read as text and (through a file) streamed.
Private Sub RunTextComparisons()
    Dim Alphabet As Variant, k As Long, n As Long, i As Long, s As String, Path As String, FileNum As Integer
    Dim Delims As Variant, d As Variant
    Alphabet = Array("a", "b", ",", ",", """", """", vbCr, vbLf, vbCrLf, " ", "|", "||", "#", ";")
    Delims = Array(",", "|", "||", ";")
    Rnd -1
    Randomize 42
    Path = Environ$("Temp") & "\CSVReadWrite-compare.csv"
    For k = 1 To 400
        n = 1 + Int(Rnd() * 40)
        s = ""
        For i = 1 To n
            s = s & Alphabet(Int(Rnd() * (UBound(Alphabet) + 1)))
        Next i
        If InStr(s, vbCr) = 0 And InStr(s, vbLf) = 0 Then s = s & vbLf
        For Each d In Delims
            Cmp "text " & k & " delim " & d & " " & Show(s), s, Delimiter:=d
            Cmp "text " & k & " delim " & d & " IgnoreRepeated " & Show(s), s, Delimiter:=d, IgnoreRepeated:=True
            Cmp "text " & k & " delim " & d & " IgnoreEmptyLines Comment # " & Show(s), s, Delimiter:=d, IgnoreEmptyLines:=True, Comment:="#"
            Cmp "text " & k & " delim " & d & " HeaderRowNum 1 SkipToRow 2 " & Show(s), s, Delimiter:=d, HeaderRowNum:=1, SkipToRow:=2, NumRows:=0
        Next d
        Cmp "text " & k & " inferred " & Show(s), s

        ' Through a file, so that NumRows > 0 reads it in chunks
        FileNum = FreeFile
        If Dir(Path) <> "" Then Kill Path
        Open Path For Binary Access Write As #FileNum
        Put #FileNum, , s
        Close #FileNum
        For Each d In Delims
            Cmp "file " & k & " delim " & d & " NumRows 2 " & Show(s), Path, Delimiter:=d, NumRows:=2
            Cmp "file " & k & " delim " & d & " IgnoreRepeated NumRows 3 " & Show(s), Path, Delimiter:=d, IgnoreRepeated:=True, NumRows:=3
            Cmp "file " & k & " delim " & d & " IgnoreEmptyLines Comment # NumRows 2 " & Show(s), Path, Delimiter:=d, IgnoreEmptyLines:=True, Comment:="#", NumRows:=2
            Cmp "file " & k & " delim " & d & " SkipToRow 2 " & Show(s), Path, Delimiter:=d, SkipToRow:=2
        Next d
        Cmp "file " & k & " Delimiter FALSE NumRows 2 " & Show(s), Path, Delimiter:=False, NumRows:=2
    Next k
End Sub

' Times VBA, COM early-bound and COM late-bound CSVRead on one file, interleaved.
Public Function TimeFile(FileName As String, Reps As Long, Optional ConvertTypes As Variant = False) As String
    Dim r As Long, t As Double, tV As Double, tE As Double, tL As Double, R1 As Variant, R2 As Variant, R3 As Variant
    Dim LateBound As Object, What As String
    Set LateBound = CreateObject("CSVReadWrite.ComServer")
    For r = 1 To Reps
        t = Seconds(): R1 = modCSVReadWrite.CSVRead(FileName, ConvertTypes): tV = tV + Seconds() - t
        t = Seconds(): R2 = Csv().CSVRead(FileName, ConvertTypes): tE = tE + Seconds() - t
        t = Seconds(): R3 = LateBound.CSVRead(FileName, ConvertTypes): tL = tL + Seconds() - t
    Next r
    What = Diff(R1, R2)
    If What = "" Then What = "identical" Else What = "DIFFERENT: " & What
    TimeFile = Mid$(FileName, InStrRev(FileName, "\") + 1) & vbTab & _
        IIf(IsArray(R1), (UBound(R1, 1) - LBound(R1, 1) + 1) & "x" & (UBound(R1, 2) - LBound(R1, 2) + 1), "-") & vbTab & _
        Format$(tV / Reps, "0.0000") & vbTab & Format$(tE / Reps, "0.0000") & vbTab & Format$(tL / Reps, "0.0000") & vbTab & _
        Format$(tV / tE, "0.0") & "x" & vbTab & What
End Function

' Times worksheet formulas: Formula (VBA's CSVRead, or the XLL's under its test alias) entered
' in A1 of a scratch sheet; setting Formula2 returns once the cell has calculated.
Public Function TimeFormula(Formula As String, Reps As Long) As String
    Dim r As Long, t As Double, tot As Double, ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    For r = 1 To Reps
        ws.Cells.ClearContents
        t = Seconds()
        ws.Range("A1").Formula2 = Formula
        tot = tot + Seconds() - t
    Next r
    TimeFormula = Format$(tot / Reps, "0.0000") & vbTab & ws.Range("A1").Text
    ws.Cells.ClearContents
End Function
