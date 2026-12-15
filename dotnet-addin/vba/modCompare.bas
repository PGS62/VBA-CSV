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
Private m_NRounding As Long
Private m_NIntended As Long
Private m_DecSep As String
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

' True if s is a number in the C# port's strict grammar, with m_DecSep as decimal point:
' spaces, optional sign, digits with an optional decimal point, optional e exponent, spaces.
Private Function IsPlainNumber(s As Variant) As Boolean
    Static rx As Object, ForSep As String
    Dim Sep As String
    Sep = m_DecSep
    If rx Is Nothing Or ForSep <> Sep Then
        Set rx = CreateObject("VBScript.RegExp")
        rx.Pattern = "^ *[+-]?([0-9]+(\" & Sep & "[0-9]*)?|\" & Sep & "[0-9]+)([eE][+-]?[0-9]+)? *$"
        ForSep = Sep
    End If
    IsPlainNumber = rx.Test(CStr(s))
End Function

' A deliberate difference of the C# port: VBA's CDbl read as a number text that isn't in the
' strict grammar (thousands separators, D exponent, trailing sign, tabs...), or VBA missed a
' number starting with the decimal separator (its AscSeparator is never set).
Private Function IsIntendedDifference(a As Variant, b As Variant) As Boolean
    If VarType(a) = vbDouble And VarType(b) = vbString Then
        IsIntendedDifference = Not IsPlainNumber(b)
    ElseIf VarType(a) = vbString And VarType(b) = vbDouble Then
        IsIntendedDifference = Left$(a, Len(m_DecSep)) = m_DecSep And IsPlainNumber(a)
    End If
End Function

' Two Doubles within about two units in the last place of each other, or two Dates less than
' a millisecond apart (dates reach VBA from .NET as whole milliseconds).
Private Function IsRoundingDifference(a As Variant, b As Variant) As Boolean
    If VarType(a) = vbDouble And VarType(b) = vbDouble Then
        IsRoundingDifference = Abs(a - b) <= 4.5E-16 * Abs(a)
    ElseIf VarType(a) = vbDate And VarType(b) = vbDate Then
        IsRoundingDifference = Abs(CDbl(a) - CDbl(b)) < 1 / 86400000#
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
        Dim Rounding As String, NRounding As Long, Intended As String, NIntended As Long
        For i = LBound(a, 1) To UBound(a, 1)
            For j = LBound(a, 2) To UBound(a, 2)
                If Not SameScalar(a(i, j), b(i, j)) Then
                    If IsRoundingDifference(a(i, j), b(i, j)) Then
                        ' Doubles a bit or two apart: CDbl's rounding against correct rounding
                        NRounding = NRounding + 1
                        If Rounding = "" Then Rounding = "element (" & i & "," & j & "): VBA " & Show(a(i, j)) & _
                            ", C# " & Show(b(i, j)) & ", difference " & CStr(a(i, j) - b(i, j))
                    ElseIf IsIntendedDifference(a(i, j), b(i, j)) Then
                        NIntended = NIntended + 1
                        If Intended = "" Then Intended = "element (" & i & "," & j & "): VBA " & Show(a(i, j)) & ", C# " & Show(b(i, j))
                    Else
                        Diff = "element (" & i & "," & j & "): VBA " & Show(a(i, j)) & ", C# " & Show(b(i, j))
                        Exit Function
                    End If
                End If
            Next j
        Next i
        If NIntended > 0 Then
            Diff = "INTENDED " & NIntended & " element(s), first " & Intended
        ElseIf NRounding > 0 Then
            Diff = "ROUNDING " & NRounding & " element(s), first " & Rounding
        End If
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

    ' The decimal point for IsPlainNumber (this PC's system separator is ".")
    m_DecSep = IIf(DecimalSeparator = "", ".", DecimalSeparator)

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
    ElseIf Left$(What, 8) = "ROUNDING" Then
        m_NRounding = m_NRounding + 1
        If m_NRounding <= 30 Then LogLine "ROUND " & Desc & ": " & What
    ElseIf Left$(What, 8) = "INTENDED" Then
        m_NIntended = m_NIntended + 1
        If m_NIntended <= 15 Then LogLine "INTENDED " & Desc & ": " & What
    Else
        m_NFail = m_NFail + 1
        If m_NFail <= 400 Then LogLine "DIFF " & Desc & ": " & What
    End If
End Sub

' Comparisons over every file in Folder, with a range of arguments, then over CSV text.
Public Function RunComparisons(Folder As String, MaxBytesForVariants As Long) As String
    Dim f As String, p As String, Files As New Collection, v As Variant, Size As Long
    m_Log = "": m_NPass = 0: m_NFail = 0: m_NSkip = 0: m_Skips = "": m_NRounding = 0: m_NIntended = 0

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
            ' Type conversion
            Cmp v & " [N]", p, "N"
            Cmp v & " [TRUE]", p, True
            Cmp v & " [NDBE]", p, "NDBE"
            Cmp v & " [NDBEQ]", p, "NDBEQ"
            Cmp v & " [NDBET, MissingStrings NA, ShowMissingsAs #N/A]", p, "NDBET", MissingStrings:="NA", ShowMissingsAs:=CVErr(2042)
            Cmp v & " [NDB, HeaderRowNum 1, SkipToRow 1]", p, "NDB", HeaderRowNum:=1, SkipToRow:=1
            Cmp v & " [N, NumRows 5]", p, "N", NumRows:=5
            Cmp v & " [N, DecimalSeparator ,]", p, "N", DecimalSeparator:=","
            Cmp v & " [B, TrueStrings Yes,Y, FalseStrings No,N]", p, "B", TrueStrings:="Yes,Y", FalseStrings:=Array("No", "N")
            Cmp v & " [D, D-M-Y]", p, "D", DateFormat:="D-M-Y"
            Cmp v & " [D, M/D/Y]", p, "D", DateFormat:="M/D/Y"
            Cmp v & " [D, D/M/Y]", p, "D", DateFormat:="D/M/Y"
            Cmp v & " [D, Y M D]", p, "D", DateFormat:="Y M D"
            Cmp v & " [D, ISO]", p, "D", DateFormat:="ISO"
            Cmp v & " [D, ISOZ]", p, "D", DateFormat:="ISOZ"
            Cmp v & " [CT by column: 0 N, 2 D, 3 B]", p, Array(Array(0, "N"), Array(2, "D"), Array(3, "B"))
            Cmp v & " [Delimiter ;]", p, Delimiter:=";"
            Cmp v & " [CT by column: 1 T, 2 none]", p, Array(Array(1, "T"), Array(2, ""))
            Cmp v & " [CT by column: 0 K, 2 T, 3 none]", p, Array(Array(0, "K"), Array(2, "T"), Array(3, ""))
            Cmp v & " [Delimiter ab, IgnoreRepeated]", p, Delimiter:="ab", IgnoreRepeated:=True
            Cmp v & " [Delimiter ab, IgnoreRepeated, NumRows 4]", p, Delimiter:="ab", IgnoreRepeated:=True, NumRows:=4
        End If
    Next v

    LogLine "Files: " & Files.Count
    RunTextComparisons
    LogLine "PASSED " & m_NPass & ", FAILED " & m_NFail & ", ROUNDING ONLY " & m_NRounding & ", INTENDED (strict numbers) " & m_NIntended & ", NOT YET PORTED " & m_NSkip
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
        CmpNumberAndDateText k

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

' Random text of number-like and date-like fields, separated by semi-colons, converted with
' each DateFormat.
Private Sub CmpNumberAndDateText(k As Long)
    Dim Pieces As Variant, s As String, i As Long, j As Long, nFields As Long, nPieces As Long, f As Variant
    Pieces = Array("0", "1", "2", "9", "12", "31", "2021", "99", "1999", ".", ".", "-", "-", "+", "e", "E", "d", " ", ",", _
        ":", ":", "/", "/", "T", "Z", "05:00", "1.5", "1e5", "0.1", "-3", "2023-02-28", "2023-12-31", "2024-02-29", _
        "13:45:10", "9:05", "am", "pm", "Aug", "123456789012345678901", "4.9e-324", "1e309", "0.30000000000000004")
    nFields = 1 + Int(Rnd() * 6)
    For i = 1 To nFields
        If i > 1 Then s = s & ";"
        nPieces = 1 + Int(Rnd() * 4)
        For j = 1 To nPieces
            s = s & Pieces(Int(Rnd() * (UBound(Pieces) + 1)))
        Next j
    Next i
    s = s & vbLf
    For Each f In Array("Y-M-D", "D-M-Y", "M/D/Y", "D/M/Y", "Y M D", "ISO", "ISOZ")
        Cmp "numbers/dates " & k & " " & f & " " & Show(s), s, "NDBE", Delimiter:=";", DateFormat:=CStr(f)
    Next f
    Cmp "numbers/dates " & k & " NDBET " & Show(s), s, "NDBET", Delimiter:=";"
    Cmp "numbers/dates " & k & " N, DecimalSeparator , " & Show(s), s, "N", Delimiter:=";", DecimalSeparator:=","
End Sub

' ===================================================================================================================
' CSVWrite

' Calls both implementations of CSVWrite with the same arguments and compares what they return (the CSV text, the file
' name, or an error string). With FileName given, also compares the files' bytes.
Public Sub CmpWrite(Desc As String, Data As Variant, Optional FileName As String, _
    Optional QuoteAllStrings As Variant = True, Optional DateFormat As String = "YYYY-MM-DD", _
    Optional DateTimeFormat As String = "ISO", Optional Delimiter As String, _
    Optional Encoding As String = "ANSI", Optional EOL As String = vbNullString, _
    Optional TrueString As String = "True", Optional FalseString As String = "False")

    Dim R1 As String, R2 As String, What As String, B1 As String, B2 As String, File2 As String

    File2 = IIf(FileName = "", "", FileName & ".cs")
    Trace "VBA write " & Desc
    R1 = modCSVReadWrite.CSVWrite(Data, FileName, QuoteAllStrings, DateFormat, DateTimeFormat, Delimiter, Encoding, EOL, TrueString, FalseString)
    If FileName <> "" And R1 = FileName Then B1 = FileBytes(FileName)
    Trace "C# write " & Desc
    R2 = Csv().CSVWrite(Data, File2, QuoteAllStrings, DateFormat, DateTimeFormat, Delimiter, Encoding, EOL, TrueString, FalseString)
    If File2 <> "" And R2 = File2 Then
        B2 = FileBytes(File2)
        R2 = FileName 'the C# wrote to a different name
    ElseIf File2 <> "" Then
        R2 = Replace(R2, File2, FileName) 'e.g. in an error message
    End If

    If R1 <> R2 Then
        Dim p As Long
        For p = 1 To Len(R1)
            If Mid$(R1, p, 1) <> Mid$(R2, p, 1) Then Exit For
        Next p
        What = "returned text differs at character " & p & ": VBA " & Show(Mid$(R1, IIf(p > 30, p - 30, 1), 70)) & _
            ", C# " & Show(Mid$(R2, IIf(p > 30, p - 30, 1), 70))
    ElseIf B1 <> B2 Then
        What = "files differ: VBA " & LenB(B1) & " bytes, C# " & LenB(B2) & " bytes, first difference at byte " & FirstDifference(B1, B2)
    End If
    If What = "" Then
        m_NPass = m_NPass + 1
    Else
        m_NFail = m_NFail + 1
        If m_NFail <= 400 Then LogLine "DIFF " & Desc & ": " & What
    End If
End Sub

Private Function FileBytes(FileName As String) As String
    Dim FileNum As Integer, b() As Byte
    FileNum = FreeFile
    Open FileName For Binary Access Read As #FileNum
    If LOF(FileNum) > 0 Then
        ReDim b(0 To LOF(FileNum) - 1)
        Get #FileNum, , b
        FileBytes = b
    End If
    Close #FileNum
End Function

Private Function FirstDifference(a As String, b As String) As Long
    Dim i As Long
    For i = 1 To LenB(a)
        If i > LenB(b) Then Exit For
        If MidB$(a, i, 1) <> MidB$(b, i, 1) Then Exit For
    Next i
    FirstDifference = i
End Function

' A random value of any type CSVWrite handles. Doubles need at most 15 significant digits, so VBA's CStr and the C#'s
' shortest round-trip text agree (doubles needing more are tested by CheckNumberText).
Private Function RandomWriteValue() As Variant
    Dim k As Long, s As String, i As Long
    Select Case Int(Rnd() * 16)
        Case 0, 1
            Dim Pieces As Variant
            Pieces = Array("a", "b", "Z", " ", ",", ";", ":", """", vbCr, vbLf, vbTab, ChrW(233), ChrW(8364), ChrW(946), "x y", "::", _
                ChrW(&HD800), ChrW(&HDC00), ChrW(&HD83D) & ChrW(&HDE00), ChrW(&HFFFF))
            k = Int(Rnd() * 6)
            For i = 1 To k
                s = s & Pieces(Int(Rnd() * (UBound(Pieces) + 1)))
            Next i
            RandomWriteValue = s
        Case 2: RandomWriteValue = CDbl(Int(Rnd() * 2000000) - 1000000)
        Case 3: RandomWriteValue = Round((Rnd() - 0.5) * 10 ^ Int(Rnd() * 7), Int(Rnd() * 6))
        Case 4: RandomWriteValue = CDbl(Array(0, 0.1, 0.5, -2.25, 1E+20, 1E-20, 1.5E+300, 123456789012345#, 1E+15, 1E+16, 0.0001, 0.00001, 1E-07)(Int(Rnd() * 13)))
        Case 5: RandomWriteValue = CLng(Int(Rnd() * 200000) - 100000)
        Case 6: RandomWriteValue = CInt(Int(Rnd() * 2000) - 1000)
        Case 7: RandomWriteValue = CSng(Round((Rnd() - 0.5) * 1000, 2))
        Case 8: RandomWriteValue = CCur(Round((Rnd() - 0.5) * 100000, 4))
        Case 9: RandomWriteValue = (Rnd() < 0.5)
        Case 10: RandomWriteValue = DateSerial(1900 + Int(Rnd() * 200), 1 + Int(Rnd() * 12), 1 + Int(Rnd() * 28))
        Case 11: RandomWriteValue = DateSerial(1950 + Int(Rnd() * 100), 1 + Int(Rnd() * 12), 1 + Int(Rnd() * 28)) + _
            TimeSerial(Int(Rnd() * 24), Int(Rnd() * 60), Int(Rnd() * 60))
        Case 12: RandomWriteValue = CVErr(Array(2000, 2007, 2015, 2023, 2029, 2036, 2042, 2043, 2045, 2050)(Int(Rnd() * 10)))
        Case 13: RandomWriteValue = Empty
        Case 14: RandomWriteValue = Null
        Case 15: RandomWriteValue = ""
    End Select
End Function

Private Function RandomWriteData(NR As Long, NC As Long) As Variant
    Dim i As Long, j As Long, d() As Variant
    ReDim d(1 To NR, 1 To NC)
    For i = 1 To NR
        For j = 1 To NC
            d(i, j) = RandomWriteValue()
        Next j
    Next i
    RandomWriteData = d
End Function

' The C# writes a double as the shortest text that reads back as the same double: check that it does, for doubles that
' need 16 or 17 significant digits (where the VBA, with 15, does not).
Private Sub CheckNumberText(k As Long)
    Dim d As Double, s As String, Back As Double, Digits As Long, c As Long
    d = (Rnd() - 0.5) * 10 ^ (Int(Rnd() * 40) - 20)
    If k Mod 3 = 0 Then d = 0.1 * Int(Rnd() * 100) + 0.2 'e.g. 0.30000000000000004
    s = Csv().CSVWrite(d, , , , , , , vbLf)
    s = Left$(s, Len(s) - 1)
    Back = CDbl(s)
    'Significant digits: those from the first non-zero digit, up to any exponent
    For c = 1 To Len(s)
        If Mid$(s, c, 1) = "E" Then Exit For
        If Mid$(s, c, 1) Like "[1-9]" Or (Digits > 0 And Mid$(s, c, 1) = "0") Then Digits = Digits + 1
    Next c
    If Back = d And Digits <= 17 Then
        m_NPass = m_NPass + 1
    Else
        m_NFail = m_NFail + 1
        If m_NFail <= 400 Then LogLine "DIFF number text " & k & ": C# wrote '" & s & "' for " & CStr(d) & ", which reads back as " & CStr(Back)
    End If
End Sub

' Comparisons of CSVWrite: random data with a range of arguments, returned as text and written to files.
Public Function RunWriteComparisons(Optional NumData As Long = 300) As String
    Dim k As Long, Data As Variant, Folder As String, f As String, Enc As Variant, Q As Variant, d As Variant
    m_Log = "": m_NPass = 0: m_NFail = 0: m_NSkip = 0: m_Skips = "": m_NRounding = 0: m_NIntended = 0
    Rnd -1
    Randomize 7
    Folder = Environ$("Temp") & "\CSVReadWrite-compare\write\"
    If Dir(Folder, vbDirectory) = "" Then MkDir Folder

    For k = 1 To NumData
        Data = RandomWriteData(1 + Int(Rnd() * 6), 1 + Int(Rnd() * 6))
        For Each Q In Array(True, False, "Raw")
            CmpWrite "data " & k & " QuoteAllStrings " & CStr(Q), Data, , Q
        Next Q
        For Each d In Array(";", "::", vbTab, "ab")
            CmpWrite "data " & k & " Delimiter " & Show(d), Data, Delimiter:=CStr(d)
        Next d
        CmpWrite "data " & k & " EOL Windows", Data, EOL:="Windows"
        CmpWrite "data " & k & " EOL CR", Data, EOL:=vbCr
        CmpWrite "data " & k & " dates dd-mmm-yyyy, d/m/yy h:mm AM/PM", Data, DateFormat:="dd-mmm-yyyy", DateTimeFormat:="d/m/yy h:mm AM/PM"
        CmpWrite "data " & k & " dates ISO, ISOZ", Data, DateFormat:="ISO", DateTimeFormat:="ISOZ"
        CmpWrite "data " & k & " TrueString Yes, FalseString No", Data, TrueString:="Yes", FalseString:="No"
        For Each Enc In Array("ANSI", "UTF-8", "UTF-16", "UTF-8NOBOM", "UTF-16NOBOM", "utf8nobom")
            f = Folder & "data" & k & "_" & Enc & ".csv"
            CmpWrite "data " & k & " file " & Enc, Data, f, Encoding:=CStr(Enc)
        Next Enc
        CheckNumberText k
    Next k

    ' Shapes and arguments that are errors
    CmpWrite "scalar", 3.5
    CmpWrite "Empty", Empty
    CmpWrite "1-D", Array(1, "a", True)
    CmpWrite "1-D 1-based", RandomWriteData(1, 1)
    Dim ThreeD(1 To 2, 1 To 2, 1 To 2) As Variant
    CmpWrite "3-D", ThreeD
    CmpWrite "nested array", Array(Array(1, 2), 3)
    CmpWrite "Byte", CByte(5)
    CmpWrite "Delimiter empty", 1, Delimiter:=""
    CmpWrite "Delimiter quote", 1, Delimiter:=""""
    CmpWrite "QuoteAllStrings bad", 1, QuoteAllStrings:="yes"
    CmpWrite "QuoteAllStrings number", 1, QuoteAllStrings:=1
    CmpWrite "EOL bad", 1, EOL:="dos"
    CmpWrite "Encoding bad", 1, Folder & "bad.csv", Encoding:="ASCII"
    CmpWrite "TrueString number", True, TrueString:="1", FalseString:="0"
    CmpWrite "TrueString date", True, TrueString:="2021-01-01", FalseString:="no"
    CmpWrite "TrueString delimiter", True, TrueString:="a,b", FalseString:="no"
    CmpWrite "TrueString equal", True, TrueString:="yes", FalseString:="yes"
    CmpWrite "TrueString false", True, TrueString:="FALSE", FalseString:="no"
    CmpWrite "TrueString quoted", True, TrueString:="""Y""", FalseString:="""N"""
    CmpWrite "TrueString badly quoted", True, TrueString:="Y""", FalseString:="N"
    CmpWrite "TrueString empty", True, TrueString:="", FalseString:="N"
    CmpWrite "not ANSI", ChrW(8364) & ChrW(946), Folder & "notansi.csv"
    CmpWrite "bad folder", 1, "Z:\no such folder\x.csv"

    LogLine "PASSED " & m_NPass & ", FAILED " & m_NFail
    RunWriteComparisons = m_Log
End Function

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

' Times CSVWrite of a NR x NC block of data of the given Kind ("random": Doubles in [0,1) to full
' precision, "round": Doubles with 2 decimals, "text": short strings), written to file: VBA and
' COM given the range, then the array, and the worksheet formulas =CSVWrite (the VBA, entered in this session) /
' =CSVWrite_DNA (the add-in's hidden alias).
' Mean seconds of Reps. (Rnd() is a Single, hence the CDbls.)
Public Function TimeWrite(Kind As String, NR As Long, NC As Long, Reps As Long) As String
    Dim Arr() As Variant, i As Long, j As Long, ws As Worksheet, rng As Range, Folder As String
    Dim r As Long, t As Double, T1 As Double, T2 As Double, T3 As Double, T4 As Double, T5 As Double, T6 As Double
    Dim FV As String, FC As String, FD As String, Same As String, Res As Variant

    Rnd -1: Randomize 1
    ReDim Arr(1 To NR, 1 To NC)
    For i = 1 To NR
        For j = 1 To NC
            Select Case Kind
                Case "random": Arr(i, j) = CDbl(Rnd()) + CDbl(Rnd()) / 16777216#
                Case "round": Arr(i, j) = CDbl(Int(Rnd() * 100000)) / 100#
                Case Else: Arr(i, j) = "abc" & (i * j Mod 1000)
            End Select
        Next j
    Next i
    If ThisWorkbook.Worksheets.Count < 2 Then ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets(1)
    Set ws = ThisWorkbook.Worksheets(2)
    ws.Cells.ClearContents
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(NR, NC))
    rng.Value = Arr

    Folder = Environ$("TEMP") & "\CSVReadWrite-compare\"
    FV = Folder & "w_vba.csv": FC = Folder & "w_com.csv": FD = Folder & "w_dna.csv"
    For r = 1 To Reps
        t = Seconds(): Res = modCSVReadWrite.CSVWrite(rng, FV): T1 = T1 + Seconds() - t
        t = Seconds(): Res = Csv().CSVWrite(rng, FC): T2 = T2 + Seconds() - t
        t = Seconds(): Res = modCSVReadWrite.CSVWrite(Arr, FV): T3 = T3 + Seconds() - t
        t = Seconds(): Res = Csv().CSVWrite(Arr, FC): T4 = T4 + Seconds() - t
        ThisWorkbook.Worksheets(1).Cells.ClearContents
        t = Seconds()
        ThisWorkbook.Worksheets(1).Range("A1").Formula2 = "=CSVWrite(" & ws.Name & "!" & rng.Address & ",""" & FV & """)"
        T5 = T5 + Seconds() - t
        t = Seconds()
        ThisWorkbook.Worksheets(1).Range("A2").Formula2 = "=CSVWrite_DNA(" & ws.Name & "!" & rng.Address & ",""" & FD & """)"
        T6 = T6 + Seconds() - t
    Next r
    Same = IIf(CreateObject("Scripting.FileSystemObject").OpenTextFile(FV).ReadAll = _
        CreateObject("Scripting.FileSystemObject").OpenTextFile(FD).ReadAll, "files identical", "files differ")
    TimeWrite = Kind & " " & NR & "x" & NC & vbTab & "range: VBA " & Format$(T1 / Reps, "0.000") & _
        ", COM " & Format$(T2 / Reps, "0.000") & vbTab & "array: VBA " & Format$(T3 / Reps, "0.000") & _
        ", COM " & Format$(T4 / Reps, "0.000") & vbTab & "formula: VBA " & Format$(T5 / Reps, "0.000") & _
        ", DNA " & Format$(T6 / Reps, "0.000") & vbTab & Same & vbTab & "(" & _
        ThisWorkbook.Worksheets(1).Range("A1").Text & " | " & ThisWorkbook.Worksheets(1).Range("A2").Text & ")"
    ThisWorkbook.Worksheets(1).Cells.ClearContents
    ws.Cells.ClearContents
End Function
