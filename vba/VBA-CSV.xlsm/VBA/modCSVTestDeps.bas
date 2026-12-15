Attribute VB_Name = "modCSVTestDeps"
' VBA-CSV

' Copyright (C) 2021 - Philip Swannell (https://github.com/PGS62/VBA-CSV )
' License MIT (https://opensource.org/licenses/MIT)
' Document: https://github.com/PGS62/VBA-CSV#readme

'This module contains "test dependencies" of CSVReadWrite, i.e. dependencies of the code used to test ModCSVReadWrite, _
 but not dependencies of ModCSVReadWrite itself which is (should be) self-contained.

Option Explicit
Option Private Module

#If VBA7 And Win64 Then
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
#Else
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
#End If

#If VBA7 Then
    Private Declare PtrSafe Function GetLocaleInfoW Lib "kernel32" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As LongPtr, ByVal cchData As Long) As Long
    Private Declare PtrSafe Function SetLocaleInfoW Lib "kernel32" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As LongPtr) As Long
#Else
    Private Declare Function GetLocaleInfoW Lib "kernel32" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As Long, ByVal cchData As Long) As Long
    Private Declare Function SetLocaleInfoW Lib "kernel32" (ByVal Locale As Long, ByVal LCType As Long, ByVal lpLCData As Long) As Long
#End If
Private Const LOCALE_USER_DEFAULT As Long = &H400
Private Const LOCALE_SDECIMAL As Long = &HE
Private Const LOCALE_STHOUSAND As Long = &HF
Private Const LOCALE_STIMEFORMAT As Long = &H1003

Private m_tictime As Double

'Which implementation of CSVRead the tests call: the VBA in modCSVReadWrite, or the C# add-in
'(CSVReadWrite, see dotnet-addin\) through its COM server. Set by RunTests.
Public Enum enmCSVImplementation
    impl_VBA = 0
    impl_COM = 1
End Enum
Public g_Implementation As enmCSVImplementation

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CSVReadImpl
' Purpose    : CSVRead, as implemented by g_Implementation. Same arguments as CSVRead. The C# add-in is called
'              late-bound, so the workbook needs no reference to it.
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVReadImpl(ByVal FileName As String, Optional ByVal ConvertTypes As Variant = False, _
          Optional ByVal Delimiter As Variant, Optional ByVal IgnoreRepeated As Boolean, _
          Optional ByVal DateFormat As String = "Y-M-D", Optional ByVal Comment As String, _
          Optional ByVal IgnoreEmptyLines As Boolean, Optional ByVal HeaderRowNum As Long, _
          Optional ByVal SkipToRow As Long, Optional ByVal SkipToCol As Variant = 1, _
          Optional ByVal NumRows As Long, Optional ByVal NumCols As Variant = 0, _
          Optional ByVal TrueStrings As Variant, Optional ByVal FalseStrings As Variant, _
          Optional ByVal MissingStrings As Variant, Optional ByVal ShowMissingsAs As Variant, _
          Optional ByVal Encoding As Variant, Optional ByVal DecimalSeparator As String, _
          Optional ByRef HeaderRow As Variant) As Variant

          Static ComServer As Object
          Dim Result As Variant

1         If g_Implementation = impl_COM Then
2             If ComServer Is Nothing Then Set ComServer = CreateObject("CSVReadWrite.ComServer")
3             Result = ComServer.CSVRead(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, _
                  IgnoreEmptyLines, HeaderRowNum, SkipToRow, SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, _
                  MissingStrings, ShowMissingsAs, Encoding, DecimalSeparator, HeaderRow)
4         Else
5             Result = CSVRead(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, _
                  IgnoreEmptyLines, HeaderRowNum, SkipToRow, SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, _
                  MissingStrings, ShowMissingsAs, Encoding, DecimalSeparator, HeaderRow)
6         End If
7         CSVReadImpl = Result
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CSVWriteImpl
' Purpose    : CSVWrite, as implemented by g_Implementation. Same arguments as CSVWrite.
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVWriteImpl(ByVal Data As Variant, Optional ByVal FileName As String, _
          Optional ByVal QuoteAllStrings As Variant = True, Optional ByVal DateFormat As String = "YYYY-MM-DD", _
          Optional ByVal DateTimeFormat As String = "ISO", Optional ByVal Delimiter As String, _
          Optional ByVal Encoding As String = "ANSI", Optional ByVal EOL As String = vbNullString, _
          Optional TrueString As String = "True", Optional FalseString As String = "False") As String

          Static ComServer As Object
          Dim Result As String

1         If g_Implementation = impl_COM Then
2             If ComServer Is Nothing Then Set ComServer = CreateObject("CSVReadWrite.ComServer")
3             Result = ComServer.CSVWrite(Data, FileName, QuoteAllStrings, DateFormat, DateTimeFormat, Delimiter, Encoding, _
                  EOL, TrueString, FalseString)
4         Else
5             Result = CSVWrite(Data, FileName, QuoteAllStrings, DateFormat, DateTimeFormat, Delimiter, Encoding, EOL, _
                  TrueString, FalseString)
6         End If
7         CSVWriteImpl = Result
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CSVReadFormulaName
' Purpose    : The worksheet function to use in test formulas. Not plain CSVRead: the add-in registers that name
'              too, and in this workbook (which holds the VBA module) a formula =CSVRead(...) calls the VBA function
'              if entered in this session, but the add-in's once the workbook has been reopened. So test formulas
'              call CSVRead_VBA (in modCSVXLUtils) or the add-in's hidden alias CSVRead_DNA.
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVReadFormulaName() As String
1         CSVReadFormulaName = IIf(g_Implementation = impl_COM, "CSVRead_DNA", "CSVRead_VBA")
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CSVWriteFormulaName
' Purpose    : The worksheet function to use in test formulas: CSVWrite_VBA (in modCSVXLUtils) or the add-in's hidden alias
'              CSVWrite_DNA. See CSVReadFormulaName.
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVWriteFormulaName() As String
1         CSVWriteFormulaName = IIf(g_Implementation = impl_COM, "CSVWrite_DNA", "CSVWrite_VBA")
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : TestCSVRead
' Purpose    : Kernel of the method RunTests, uses sArryasIdentical to check that data read by function CSVRead is
'              identical to Expected. If not, sets WhatDiffers to a description of what went wrong.
' -----------------------------------------------------------------------------------------------------------------------
Function TestCSVRead(TestNo As Long, ByVal TestDescription As String, Expected As Variant, FileName As String, ByRef Observed As Variant, _
    ByRef WhatDiffers As String, Optional AbsTol As Double, Optional RelTol As Double, Optional ConvertTypes As Variant = False, _
    Optional ByVal Delimiter As Variant, Optional IgnoreRepeated As Boolean, _
    Optional DateFormat As String, Optional Comment As String, Optional IgnoreEmptyLines As Boolean = True, Optional ByVal SkipToRow As Long = 0, _
    Optional ByVal SkipToCol As Variant = 1, Optional ByVal NumRows As Long = 0, _
    Optional ByVal NumCols As Variant = 0, Optional HeaderRowNum As Long, Optional TrueStrings As Variant, Optional FalseStrings As Variant, _
    Optional MissingStrings As Variant, Optional ByVal ShowMissingsAs As Variant = vbNullString, _
    Optional ByVal Encoding As Variant, Optional DecimalSeparator As String = vbNullString, _
    Optional NumRowsExpected As Long, Optional NumColsExpected As Long, Optional ByRef HeaderRow As Variant, Optional ExpectedHeaderRow As Variant) As Boolean

    On Error GoTo ErrHandler
    
    Debug.Print "Running test " & CStr(TestNo)
    
    Const PermitBaseDifference As Boolean = True

    WhatDiffers = vbNullString
    TestDescription = "Test " & CStr(TestNo) & " " & TestDescription

    Observed = CSVReadImpl(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, IgnoreEmptyLines, HeaderRowNum, SkipToRow, _
        SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, MissingStrings, ShowMissingsAs, Encoding, DecimalSeparator, HeaderRow)
        
    If Not IsMissing(ExpectedHeaderRow) Then
        If Not ArraysIdentical(ExpectedHeaderRow, HeaderRow, True, PermitBaseDifference, WhatDiffers) Then
            WhatDiffers = TestDescription & " FAILED. HeaderRow failed to match ExpectedHeaderRow: " & WhatDiffers
            GoTo Failed
        End If
    End If

    If NumRowsExpected <> 0 Or NumColsExpected <> 0 Then
        If NRows(Observed) <> NumRowsExpected Or NCols(Observed) <> NumColsExpected Then
            WhatDiffers = TestDescription & " FAILED, expected dimensions: " & CStr(NumRowsExpected) & _
                ", " & CStr(NumColsExpected) & " observed dimensions: " & CStr(NRows(Observed)) & ", " & CStr(NCols(Observed))
            GoTo Failed
        ElseIf IsEmpty(Expected) Then
            'PGS 1-Mar-23 For certain tests we only check that the number of rows and columns is as expected: _
             79, 92, 119, 120, 122, 128, 130, 190, 191, 192
            TestCSVRead = True
            Exit Function
        End If
    End If

    If VarType(Observed) = vbString Then
        If VarType(Expected) = vbString Then
            If Observed = Expected Then
                TestCSVRead = True
                Exit Function
            ElseIf ErrorStringsHaveSameRootCause(CStr(Observed), CStr(Expected)) Then
                Debug.Print "Warning, for test " & CStr(TestNo) & " Observed and Expected differ but are both error strings with the same root cause"
                TestCSVRead = True
                Exit Function
            ElseIf RegExSyntaxValid(CStr(Expected)) Then
                If IsRegMatch(CStr(Expected), CStr(Observed)) Then
                    TestCSVRead = True
                    Exit Function
                Else
                    WhatDiffers = TestDescription & " FAILED, CSVRead returned error: '" & Observed & _
                        "' but expected a different error: '" & Expected & "'"
                    GoTo Failed
                End If
            Else
                WhatDiffers = TestDescription & " FAILED, CSVRead returned error: '" & Observed & _
                    "' but expected a different error: '" & Expected & "'"
                GoTo Failed
            End If
        Else
            WhatDiffers = TestDescription & " FAILED, CSVRead returned error: '" & Observed & "'"
            GoTo Failed
        End If
    End If

    If NumDimensions(Observed) = 2 And NumDimensions(Expected) = 2 Then
        If ArraysIdentical(Observed, Expected, True, PermitBaseDifference, WhatDiffers, AbsTol, RelTol) Then
            TestCSVRead = True
            Exit Function
        Else
            WhatDiffers = TestDescription & " FAILED, observed and expected differed: " & WhatDiffers
            GoTo Failed
        End If
    Else
        TestCSVRead = False
        WhatDiffers = TestDescription & " FAILED, observed has " & CStr(NumDimensions(Observed)) & _
            " dimensions, expected has " & CStr(NumDimensions(Expected)) & " dimensions"
    End If

Failed:
    Debug.Print WhatDiffers
    TestCSVRead = False

    Exit Function
ErrHandler:
    ReThrow "TestCSVRead", Err
End Function

Function NameThatFile(Folder As String, ByVal OS As String, NumRows As Long, _
NumCols As Long, ExtraInfo As String, ByVal Encoding As String, Ragged As Boolean) As String
If Encoding = "False" Then Encoding = "Ascii" 'backward-compatibility hack

    NameThatFile = (Folder & "\" & IIf(ExtraInfo = vbNullString, vbNullString, ExtraInfo & "_") & _
        IIf(OS = vbNullString, vbNullString, OS & "_") & Format$(NumRows, "0000") & "_x_" & Format$(NumCols, "000") & _
        "_" & Encoding & IIf(Ragged, "_Ragged", vbNullString) & ".csv")
End Function

Function ErrorStringsHaveSameRootCause(ErrorA As String, ErrorB As String) As Boolean
    Dim RootCauseA As String
    Dim RootCauseB As String

    On Error GoTo ErrHandler

    If Left(ErrorA, 1) = "#" Then
        If Right(ErrorA, 1) = "!" Then
            If Left(ErrorB, 1) = "#" Then
                If Right(ErrorB, 1) = "!" Then
                    ParseErrorString ErrorA, RootCauseA, ""
                    ParseErrorString ErrorB, RootCauseB, ""
                    ErrorStringsHaveSameRootCause = RootCauseA = RootCauseB
                End If
            End If
        End If
    End If

    Exit Function
ErrHandler:
    ReThrow "ErrorStringsHaveSameRootCause", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseErrorString
' Purpose    : Parses an error string that has been built up by successive calls to ReThrow (as an error unwound).
' Parameters :
'  ErrorWithCallStack: Here is an example:
'                      #CSVRead (line 44): #MakeSentinels (line 18): #AddKeysToDict (line 12): #AddKeyToDict (line 2): TrueStrings must be omitted or provided as string or an array of strings that represent Boolean value True but '1' is of type Double!!!!
'  RootCause         : Set to the inner-most error, i.e. what went wrong at the deepest point in the call stack, In
'                      the example above this would be:
'                      #TrueStrings must be omitted or provided as string or an array of strings that represent Boolean value True but '1' is of type Double!
'  CallStack         : Set to a vbLf delimited string containg the names of the functions in the call stack, each annoted
'                      with line number. In the example above this would be:
'                      CSVRead (line 44)
'                      MakeSentinels (line 18)
'                      AddKeysToDict (line 12)
'                      AddKeyToDict (line 2)
' -----------------------------------------------------------------------------------------------------------------------
Private Function ParseErrorString(ByVal ErrorWithCallStack As String, ByRef RootCause As String, ByRef CallStack As String)
          
          Dim MethodName As String
          Const LDelim As String = "#"
          Const RDelim As String = ":"
          
1         On Error GoTo ErrHandler
2         RootCause = ErrorWithCallStack

3         Do While InStr(InStr(RootCause, LDelim) + 1, RootCause, RDelim) > 0
4             MethodName = StringBetweenStrings(RootCause, LDelim, RDelim) & ")"
5             If Len(CallStack) = 0 Then
6                 CallStack = MethodName
7             Else
8                 CallStack = CallStack & vbLf & MethodName
9             End If
10            RootCause = Trim$(StringBetweenStrings(RootCause, RDelim, vbNullString))
11            If Right$(RootCause, 1) = "!" Then RootCause = Left$(RootCause, Len(RootCause) - 1)
12        Loop
13        If Left$(RootCause, 1) <> LDelim Then
14            RootCause = LDelim & RootCause
15        End If
16        If Right$(RootCause, 1) <> "!" Then
17            RootCause = RootCause & "!"
18        End If

19        Exit Function
ErrHandler:
20        ReThrow "ParseErrorString", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : StringBetweenStrings
' Purpose   : The function returns the substring of the input TheString which lies between LeftString
'             and RightString.
' Arguments
' TheString : The input string to be searched.
' LeftString: The returned string will start immediately after the first occurrence of LeftString in
'             TheString. If LeftString is not found or is the null string or missing, then
'             the return will start at the first character of TheString.
' RightString: The return will stop immediately before the first subsequent occurrence of RightString. If
'             such occurrrence is not found or if RightString is the null string or
'             missing, then the return will stop at the last character of TheString.
' IncludeLeftString: If TRUE, then if LeftString appears in TheString, the return will include LeftString. This
'             argument is optional and defaults to FALSE.
' IncludeRightString: If TRUE, then if RightString appears in TheString (and appears after the first occurance
'             of LeftString) then the return will include RightString. This argument is
'             optional and defaults to FALSE.
' -----------------------------------------------------------------------------------------------------------------------
Function StringBetweenStrings(TheString, LeftString, RightString, Optional IncludeLeftString As Boolean, Optional IncludeRightString As Boolean)
          Dim MatchPoint1 As Long        ' the position of the first character to return
          Dim MatchPoint2 As Long        ' the position of the last character to return
          Dim FoundLeft As Boolean
          Dim FoundRight As Boolean
          
1         On Error GoTo ErrHandler
          
2         If VarType(TheString) <> vbString Or VarType(LeftString) <> vbString Or VarType(RightString) <> vbString Then Throw "Inputs must be strings"
3         If LeftString = vbNullString Then
4             MatchPoint1 = 0
5         Else
6             MatchPoint1 = InStr(1, TheString, LeftString, vbTextCompare)
7         End If

8         If MatchPoint1 = 0 Then
9             FoundLeft = False
10            MatchPoint1 = 1
11        Else
12            FoundLeft = True
13        End If

14        If RightString = vbNullString Then
15            MatchPoint2 = 0
16        ElseIf FoundLeft Then
17            MatchPoint2 = InStr(MatchPoint1 + Len(LeftString), TheString, RightString, vbTextCompare)
18        Else
19            MatchPoint2 = InStr(1, TheString, RightString, vbTextCompare)
20        End If

21        If MatchPoint2 = 0 Then
22            FoundRight = False
23            MatchPoint2 = Len(TheString)
24        Else
25            FoundRight = True
26            MatchPoint2 = MatchPoint2 - 1
27        End If

28        If Not IncludeLeftString Then
29            If FoundLeft Then
30                MatchPoint1 = MatchPoint1 + Len(LeftString)
31            End If
32        End If

33        If IncludeRightString Then
34            If FoundRight Then
35                MatchPoint2 = MatchPoint2 + Len(RightString)
36            End If
37        End If

38        StringBetweenStrings = Mid$(TheString, MatchPoint1, MatchPoint2 - MatchPoint1 + 1)

39        Exit Function
ErrHandler:
40        StringBetweenStrings = ReThrow("StringBetweenStrings", Err, True)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : NCols
' Purpose   : Number of columns in an array. Missing has zero rows, 1-dimensional arrays
'             have one row and the number of columns returned by this function.
' -----------------------------------------------------------------------------------------------------------------------
Function NCols(Optional TheArray As Variant) As Long
    If TypeName(TheArray) = "Range" Then
        NCols = TheArray.Columns.count
    ElseIf IsMissing(TheArray) Then
        NCols = 0
    ElseIf VarType(TheArray) < vbArray Then
        NCols = 1
    Else
        Select Case NumDimensions(TheArray)
            Case 1
                NCols = UBound(TheArray, 1) - LBound(TheArray, 1) + 1
            Case Else
                NCols = UBound(TheArray, 2) - LBound(TheArray, 2) + 1
        End Select
    End If
End Function
' -----------------------------------------------------------------------------------------------------------------------
' Procedure : NRows
' Purpose   : Number of rows in an array. Missing has zero rows, 1-dimensional arrays have one row.
' -----------------------------------------------------------------------------------------------------------------------
Function NRows(Optional TheArray As Variant) As Long
    If TypeName(TheArray) = "Range" Then
        NRows = TheArray.Rows.count
    ElseIf IsMissing(TheArray) Then
        NRows = 0
    ElseIf VarType(TheArray) < vbArray Then
        NRows = 1
    Else
        Select Case NumDimensions(TheArray)
            Case 1
                NRows = 1
            Case Else
                NRows = UBound(TheArray, 1) - LBound(TheArray, 1) + 1
        End Select
    End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CreatePath
' Purpose   : Creates a folder on disk. FolderPath can be passed in as C:\This\That\TheOther even if the
'             folder C:\This does not yet exist. If successful returns the name of the
'             folder. If not successful returns an error string.
' Arguments
' FolderPath: Path of the folder to be created. For example C:\temp\My_New_Folder. It does not matter if
'             this path has a terminating backslash or not.
' -----------------------------------------------------------------------------------------------------------------------
Function CreatePath(ByVal FolderPath As String) As String

    Dim f As Scripting.Folder
    Dim FSO As Scripting.FileSystemObject
    Dim i As Long
    Dim isUNC As Boolean
    Dim ParentFolderName

    On Error GoTo ErrHandler

    If Left$(FolderPath, 2) = "\\" Then
        isUNC = True
    ElseIf Mid$(FolderPath, 2, 2) <> ":\" Or Asc(UCase$(Left$(FolderPath, 1))) < 65 Or Asc(UCase$(Left$(FolderPath, 1))) > 90 Then
        Throw "First three characters of FolderPath must give drive letter followed by "":\"" or else be""\\"" for " & _
            "UNC folder name"
    End If

    FolderPath = Replace(FolderPath, "/", "\")

    If Right$(FolderPath, 1) <> "\" Then
        FolderPath = FolderPath & "\"
    End If

    Set FSO = New FileSystemObject
    If FolderExists(FolderPath) Then
        GoTo EarlyExit
    End If

    'Go back until we find parent folder that does exist
    For i = Len(FolderPath) - 1 To 3 Step -1
        If Mid$(FolderPath, i, 1) = "\" Then
            If FolderExists(Left$(FolderPath, i)) Then
                Set f = FSO.GetFolder(Left$(FolderPath, i))
                ParentFolderName = Left$(FolderPath, i)
                Exit For
            End If
        End If
    Next i

    If f Is Nothing Then Throw "Cannot create folder " & Left$(FolderPath, 3)

    'now add folders one level at a time
    For i = Len(ParentFolderName) + 1 To Len(FolderPath)
        If Mid$(FolderPath, i, 1) = "\" Then
            Dim ThisFolderName As String
            ThisFolderName = Mid$(FolderPath, InStrRev(FolderPath, "\", i - 1) + 1, i - 1 - InStrRev(FolderPath, "\", i - 1))
            f.SubFolders.Add ThisFolderName
            Set f = FSO.GetFolder(Left$(FolderPath, i))
        End If
    Next i

EarlyExit:
    Set f = FSO.GetFolder(FolderPath)
    CreatePath = f.path
    Set f = Nothing: Set FSO = Nothing

    Exit Function
ErrHandler:
    CreatePath = ReThrow("CreatePath", Err, True)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : FolderExists
' Purpose   : Returns True or False. Does not matter if FolderPath has a terminating backslash or not.
' -----------------------------------------------------------------------------------------------------------------------
Private Function FolderExists(ByVal FolderPath As String) As Boolean
    Dim f As Scripting.Folder
    Dim FSO As Scripting.FileSystemObject
    On Error GoTo ErrHandler
    Set FSO = New FileSystemObject
    Set f = FSO.GetFolder(FolderPath)
    FolderExists = True
    Exit Function
ErrHandler:
    FolderExists = False
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ElapsedTime
' Purpose    : Retrieves the current value of the performance counter, which is a high resolution (<1us)
'              time stamp that can be used for time-interval measurements.
'
'              See http://msdn.microsoft.com/en-us/library/windows/desktop/ms644904(v=vs.85).aspx
' -----------------------------------------------------------------------------------------------------------------------
Public Function ElapsedTime() As Double
    Dim a As Currency
    Static b As Currency
    On Error GoTo ErrHandler

    QueryPerformanceCounter a
    If b = 0 Then QueryPerformanceFrequency b
    ElapsedTime = a / b

    Exit Function
ErrHandler:
    ReThrow "ElapsedTime", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedures : tic and toc
' Purpose    : Timer functions inspired by MATLAB functions of the same names.
' -----------------------------------------------------------------------------------------------------------------------
Sub tic()
    m_tictime = ElapsedTime()
End Sub
Sub toc(Optional WhatWasTimed As String)
    Debug.Print (IIf(m_tictime = 0, "Call tic() before calling toc()", IIf(WhatWasTimed = "", "Elapsed time: ", "Elapsed time for " & WhatWasTimed & ": ") & CStr(ElapsedTime() - m_tictime) & " seconds"))
End Sub

'Copy of identical function in modCSVReadWrite
Public Function NumDimensions(x As Variant) As Long
    Dim i As Long
    Dim y As Long
    If Not IsArray(x) Then
        NumDimensions = 0
        Exit Function
    Else
        On Error GoTo ExitPoint
        i = 1
        Do While True
            y = LBound(x, i)
            i = i + 1
        Loop
    End If
ExitPoint:
    NumDimensions = i - 1
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Throw
' Purpose    : Error handling - companion to ReThrow
' Parameters :
'  Description  : Description of what went wrong.
' -----------------------------------------------------------------------------------------------------------------------
Sub Throw(ByVal Description As String)
1         Err.Raise vbObjectError + 1, "Throw", Description
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ReThrow
' Purpose    : Common error handling to be used in the error handler of all methods.
' Parameters :
'  FunctionName: The name of the function from which ReThrow is called, typically in the function's error handler.
'  Error       : Err, the error object.
'  ReturnString: Pass in True if the method is a "top level" method that's exposed to the user and we wish for the
'                function to return an error string (starts with #, ends with !).
'                Pass in False if we want to (re)throw an error, with annotated Description.
' -----------------------------------------------------------------------------------------------------------------------
Function ReThrow(FunctionName As String, Error As ErrObject, Optional ReturnString As Boolean = False)

          Dim ErrorDescription As String
          Dim ErrorNumber As Long
          Dim LineDescription As String
          
1         ErrorDescription = Error.Description
2         ErrorNumber = Err.Number

          'Build up call stack, i.e. annotate error description by prepending #<FunctionName> and appending !
3         If Erl = 0 Then
4             LineDescription = " (line unknown): "
5         Else
6             LineDescription = " (line " & CStr(Erl) & "): "
7         End If
8         ErrorDescription = "#" & FunctionName & LineDescription & ErrorDescription & "!"

9         If ReturnString Then
10            ReThrow = ErrorDescription
11        Else
12            Err.Raise ErrorNumber, , ErrorDescription
13        End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CreateMissing
' Purpose   : Returns a variant of type Missing
' -----------------------------------------------------------------------------------------------------------------------
Function CreateMissing()
    CreateMissing = CM2()
End Function
Function CM2(Optional OptionalArg As Variant)
    CM2 = OptionalArg
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Force2DArray
' Purpose   : In-place amendment of singletons and one-dimensional arrays to two dimensions.
'             singletons and 1-d arrays are returned as 2-d 1-based arrays. Leaves two
'             two dimensional arrays untouched (i.e. a zero-based 2-d array will be left as zero-based).
'             See also Force2DArrayR that also handles Range objects.
' -----------------------------------------------------------------------------------------------------------------------
Sub Force2DArray(ByRef TheArray As Variant, Optional ByRef NR As Long, Optional ByRef NC As Long)
    Dim TwoDArray As Variant

    On Error GoTo ErrHandler

    Select Case NumDimensions(TheArray)
        Case 0
            ReDim TwoDArray(1 To 1, 1 To 1)
            TwoDArray(1, 1) = TheArray
            TheArray = TwoDArray
            NR = 1: NC = 1
        Case 1
            Dim i As Long
            Dim LB As Long
            LB = LBound(TheArray, 1)
            NR = 1: NC = UBound(TheArray, 1) - LB + 1
            ReDim TwoDArray(1 To 1, 1 To NC)
            For i = 1 To UBound(TheArray, 1) - LBound(TheArray) + 1
                TwoDArray(1, i) = TheArray(LB + i - 1)
            Next i
            TheArray = TwoDArray
        Case 2
            NR = UBound(TheArray, 1) - LBound(TheArray, 1) + 1
            NC = UBound(TheArray, 2) - LBound(TheArray, 2) + 1
            'Nothing to do
        Case Else
            Throw "Cannot convert array of dimension greater than two"
    End Select

    Exit Sub
ErrHandler:
    ReThrow "Force2DArray", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Force2DArrayR
' Purpose   : When writing functions to be called from sheets, we often don't want to process
'             the inputs as Range objects, but instead as Arrays. This method converts the
'             input into a 2-dimensional 1-based array (even if it's a single cell or single row of cells)
' -----------------------------------------------------------------------------------------------------------------------
Sub Force2DArrayR(ByRef RangeOrArray As Variant, Optional ByRef NR As Long, Optional ByRef NC As Long)
    If TypeName(RangeOrArray) = "Range" Then RangeOrArray = RangeOrArray.Value2
    Force2DArray RangeOrArray, NR, NC
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : IsNumberOrDate
' Purpose   : Is a singleton a number or date
' -----------------------------------------------------------------------------------------------------------------------
Function IsNumberOrDate(x As Variant) As Boolean
    Select Case VarType(x)
        Case vbDouble, vbInteger, vbSingle, vbLong, vbDate
            IsNumberOrDate = True
    End Select
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : SafeSubtract
' Purpose   : low-level subtraction with error handling
' -----------------------------------------------------------------------------------------------------------------------
Function SafeSubtract(a As Variant, b As Variant)
    On Error GoTo ErrHandler
    If Not IsNumberOrDate(a) Then
        SafeSubtract = "#Non-number found!"
    ElseIf Not IsNumberOrDate(b) Then
        SafeSubtract = "#Non-number found!"
    Else
        SafeSubtract = a - b
    End If
    Exit Function
ErrHandler:
    SafeSubtract = "#" & Err.Description & "!"
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Equals
' Purpose   : Returns TRUE if a is equal to b, FALSE otherwise. a and b may be numbers, strings,
'             Booleans or Excel error values, but not arrays. For testing equality of
'             arrays see ArrayEquals and ArraysIdentical.
'             Examples
'             Equals(1,1) = TRUE
'             Equals(#DIV0!,1) = FALSE
' Arguments
' a         : The first value to compare. Must be a single cell (not an array) but can contain numbers,
'             text, logical value or error values.
' b         : The second value to compare. Must be a single cell (not an array) but can contain numbers,
'             text, logical value or error values.
' CaseSensitive: Determines if comparison of strings is done in a case sensitive manner. If omitted
'             defaults to FALSE (case insensitive matching).
'
'Note:        Avoids VBA booby trap that False = 0 and True = -1
' -----------------------------------------------------------------------------------------------------------------------
Function Equals(a As Variant, b As Variant, Optional CaseSensitive As Boolean = False) As Variant
    On Error GoTo ErrHandler
    Dim VTA As Long
    Dim VTB As Long

    VTA = VarType(a)
    VTB = VarType(b)
    If VTA >= vbArray Or VTB >= vbArray Then
        Equals = "#Equals: Function does not handle arrays. Use sArrayEquals or ArraysIdentical instead!"
        Exit Function
    End If

    If VTA = VTB Then
        If VTA = vbString And Not CaseSensitive Then
            If Len(a) = Len(b) Then
                Equals = UCase$(a) = UCase$(b)
            Else
                Equals = False
            End If
        Else
            Equals = (a = b)
        End If
    Else
        If VTA = vbBoolean Or VTB = vbBoolean Or VTA = vbString Or VTB = vbString Then
            Equals = False
        Else
            Equals = (a = b)
        End If
    End If
    Exit Function
ErrHandler:
    Equals = False
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : IsApprox
'Purpose:    Inexact equality comparison: for numeric x and y, True if
'            Abs(x-y) <= Max(AbsTol, RelTol*max(Abs(x), Abs(y))).
'            Similar to Julia's function of the same name.
' -----------------------------------------------------------------------------------------------------------------------
Function IsApprox(ByVal x As Variant, ByVal y As Variant, Optional CaseSensitive As Boolean = False, _
    Optional AbsTol As Double, Optional RelTol As Double) As Boolean

    Dim CompareTo As Double
    Dim VTA As Long
    Dim VTB As Long

    On Error GoTo ErrHandler

    VTA = VarType(x)
    VTB = VarType(y)
    If VTA >= vbArray Or VTB >= vbArray Then
        IsApprox = "#IsApprox: Function does not handle arrays. Use sArrayNearlyEquals or sArraysNearlyIdentical instead!"
        Exit Function
    End If

    'Both numbers (or dates!)
    If IsNumberOrDate(x) Then
        If IsNumberOrDate(y) Then
            If x = y Then
                IsApprox = True
                Exit Function
            ElseIf AbsTol = 0 Then
                If RelTol = 0 Then
                    IsApprox = False
                    Exit Function
                End If
            End If

            x = CDbl(x): y = CDbl(y)
            CompareTo = Abs(x)
            If Abs(y) > Abs(x) Then
                CompareTo = Abs(y)
            End If
            CompareTo = RelTol * CompareTo
            If AbsTol > CompareTo Then
                CompareTo = AbsTol
            End If
            IsApprox = Abs(x - y) < CompareTo
            Exit Function
        End If
    End If
    'At least one is not x number...
    If VTA = VTB Then
        If VTA = vbString And Not CaseSensitive Then
            If Len(x) = Len(y) Then
                IsApprox = UCase$(x) = UCase$(y)
            Else
                IsApprox = False
            End If
        Else
            IsApprox = (x = y)
        End If
    Else
        If VTA = vbBoolean Or VTB = vbBoolean Or VTA = vbString Or VTB = vbString Or VTA = vbEmpty Or VTB = vbEmpty Then
            IsApprox = False
        Else
            IsApprox = (x = y)
        End If
    End If

    Exit Function
ErrHandler:
    IsApprox = False
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Transpose
' Purpose   : Returns the transpose of an array.
' Arguments
' TheArray  : An array of arbitrary values.
'             also converts 0-based to 1-based arrays
' -----------------------------------------------------------------------------------------------------------------------
Public Function Transpose(ByVal TheArray As Variant)
    Dim Co As Long
    Dim i As Long
    Dim j As Long
    Dim m As Long
    Dim n As Long
    Dim Result As Variant
    Dim Ro As Long
    On Error GoTo ErrHandler
    Force2DArrayR TheArray, n, m
    Ro = LBound(TheArray, 1) - 1
    Co = LBound(TheArray, 2) - 1
    ReDim Result(1 To m, 1 To n)
    For i = 1 To n
        For j = 1 To m
            Result(j, i) = TheArray(i + Ro, j + Co)
        Next j
    Next i
    Transpose = Result
    Exit Function
ErrHandler:
    Transpose = ReThrow("Transpose", Err, True)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : HStack
' Purpose   : Places arrays horizontally side by side. If the arrays are of unequal height then they will be padded
'             underneath with #NA! values.
'  Notes   1) Input arrays to range can have 0,1, or 2 dimensions
'          2) output array has lower bound 1, whatever the lower bounds of the inputs
'          3) input arrays of 1 dimension are treated as if they were columns, different from SAI equivalent fn.
' -----------------------------------------------------------------------------------------------------------------------
Public Function HStack(ParamArray Arrays()) As Variant

    Dim AllC As Long
    Dim AllR As Long
    Dim c As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim R As Long
    Dim ReturnArray() As Variant
    Dim Y0 As Long

    On Error GoTo ErrHandler

    Static NA As Variant
    If IsEmpty(NA) Then NA = CVErr(2042)

    If IsMissing(Arrays) Then
        HStack = CreateMissing()
    Else
        For i = LBound(Arrays) To UBound(Arrays)
            If TypeName(Arrays(i)) = "Range" Then Arrays(i) = Arrays(i).value
            If IsMissing(Arrays(i)) Then
                R = 0: c = 0
            Else
                Select Case NumDimensions(Arrays(i))
                    Case 0
                        R = 1: c = 1
                    Case 1
                        R = UBound(Arrays(i)) - LBound(Arrays(i)) + 1
                        c = 1
                    Case 2
                        R = UBound(Arrays(i), 1) - LBound(Arrays(i), 1) + 1
                        c = UBound(Arrays(i), 2) - LBound(Arrays(i), 2) + 1
                End Select
            End If
            If R > AllR Then AllR = R
            AllC = AllC + c
        Next i

        If AllR = 0 Then
            HStack = CreateMissing()
            Exit Function
        End If

        ReDim ReturnArray(1 To AllR, 1 To AllC)

        Y0 = 1
        For i = LBound(Arrays) To UBound(Arrays)
            If Not IsMissing(Arrays(i)) Then
                Select Case NumDimensions(Arrays(i))
                    Case 0
                        R = 1: c = 1
                        ReturnArray(1, Y0) = Arrays(i)
                    Case 1
                        R = UBound(Arrays(i)) - LBound(Arrays(i)) + 1
                        c = 1
                        For j = 1 To R
                            ReturnArray(j, Y0) = Arrays(i)(j + LBound(Arrays(i)) - 1)
                        Next j
                    Case 2
                        R = UBound(Arrays(i), 1) - LBound(Arrays(i), 1) + 1
                        c = UBound(Arrays(i), 2) - LBound(Arrays(i), 2) + 1

                        For j = 1 To R
                            For k = 1 To c
                                ReturnArray(j, Y0 + k - 1) = Arrays(i)(j + LBound(Arrays(i), 1) - 1, k + LBound(Arrays(i), 2) - 1)
                            Next k
                        Next j

                End Select
                If R < AllR Then        'Pad with #NA! values
                    For j = R + 1 To AllR
                        For k = 1 To c
                            ReturnArray(j, Y0 + k - 1) = NA
                        Next k
                    Next j
                End If

                Y0 = Y0 + c
            End If
        Next i
        HStack = ReturnArray
    End If

    Exit Function
ErrHandler:
    HStack = ReThrow("HStack", Err, True)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Printable
' Purpose    : CStr(x), but with each character of a string that isn't printable ASCII (codes 32 to 126) shown as \u and
'              its code in four hex digits (e.g. Greek beta as \u03B2, a line feed as \u000A), since the VBA Immediate
'              window shows such characters as "?". RunTests applies it to the failure messages it returns (for the
'              Immediate window), but not to those it pastes on sheet TestResults, which can show any character.
' -----------------------------------------------------------------------------------------------------------------------
Public Function Printable(x As Variant) As String
    Dim c As Long
    Dim i As Long
    Dim Res As String
    Dim s As String
    If VarType(x) <> vbString Then
        Printable = CStr(x)
        Exit Function
    End If
    s = x
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= 32 And c <= 126 Then
            Res = Res & Mid$(s, i, 1)
        Else
            Res = Res & "\u" & Right$("000" & Hex$(c), 4)
        End If
    Next i
    Printable = Res
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : ArraysIdentical
' Purpose   : Returns TRUE if the two input arrays are identical. That is, they are the same size and
'             shape and every pair of elements are equal.
'
' Arguments
' Array1    : The first array to compare.
' Array2    : The second array to compare.
' CaseSensitive: TRUE for case sensitive comparison of strings. FALSE or omitted for case insensitive
'             comparison.
' PermitBaseDifference: This argument is not relevant when using the function in an Excel formula and should be
'             omitted. If used from VBA code, then setting it to TRUE allows "zero-based"
'             arrays to be compared with "one-based" arrays.
' WhatDiffers: passed by reference and set to a string describing the differences found.
' AbsTol,RelTol       : Tolerances for inexact equality comparison. See IsApprox.
' -----------------------------------------------------------------------------------------------------------------------
Public Function ArraysIdentical(ByVal Array1 As Variant, ByVal Array2 As Variant, Optional CaseSensitive As Boolean, _
    Optional PermitBaseDifference As Boolean = False, Optional ByRef WhatDiffers As String, _
    Optional AbsTol As Double, Optional RelTol As Double) As Variant
    
    Dim cN As Long
    Dim i As Long
    Dim j As Long
    Dim NumDiff As Long
    Dim NumSame As Long
    Dim rN As Long
    
    On Error GoTo ErrHandler

    'Lazy programming, flips both arrays to 2-d to avoid having to _
     write code for the 1-d case, also handles Range inputs
    Force2DArrayR Array1: Force2DArrayR Array2

    WhatDiffers = vbNullString
    If (UBound(Array1, 1) - LBound(Array1, 1)) <> (UBound(Array2, 1) - LBound(Array2, 1)) Then
        WhatDiffers = "Row count different: " & CStr(1 + (UBound(Array1, 1) - LBound(Array1, 1))) & " vs " _
            + CStr(1 + (UBound(Array2, 1) - LBound(Array2, 1)))
        ArraysIdentical = False
    ElseIf (UBound(Array1, 2) - LBound(Array1, 2)) <> (UBound(Array2, 2) - LBound(Array2, 2)) Then
        WhatDiffers = "Column count different: " & CStr(1 + (UBound(Array1, 2) - LBound(Array1, 2))) & " vs " _
            + CStr(1 + (UBound(Array2, 2) - LBound(Array2, 2)))
        ArraysIdentical = False
    Else
        If Not PermitBaseDifference Then
            If (LBound(Array1, 1) <> LBound(Array2, 1)) Or (LBound(Array1, 2) <> LBound(Array2, 2)) Then
                WhatDiffers = "Lower bounds different"
                ArraysIdentical = False
                Exit Function
            End If
        End If
        rN = LBound(Array2, 1) - LBound(Array1, 1)
        cN = LBound(Array2, 2) - LBound(Array1, 2)
        For i = LBound(Array1, 1) To UBound(Array1, 1)
            For j = LBound(Array1, 2) To UBound(Array1, 2)
                If Not IsApprox(Array1(i, j), Array2(i + rN, j + cN), CaseSensitive, AbsTol, RelTol) Then
                    NumDiff = NumDiff + 1
                    If NumDiff = 1 Then
                        WhatDiffers = "first difference at " & CStr(i) & "," & CStr(j) & ": " & _
                            TypeName(Array1(i, j)) & " '" & CStr(Array1(i, j)) & "' vs " & _
                            TypeName(Array2(i + rN, j + cN)) & " '" & CStr(Array2(i + rN, j + cN)) & "' SafeSubtract = " & SafeSubtract(Array1(i, j), Array2(i + rN, j + cN))
                    End If
                    ArraysIdentical = False
                Else
                    NumSame = NumSame + 1
                End If
            Next j
        Next i
        If NumDiff = 0 Then
            ArraysIdentical = True
        Else
            ArraysIdentical = False
            WhatDiffers = CStr(NumDiff) & " of " & CStr(NumDiff + NumSame) & " elements differ, " & WhatDiffers
        End If

    End If

    Exit Function
ErrHandler:
    ArraysIdentical = ReThrow("ArraysIdentical", Err, True)
End Function

Public Sub FileCopy(SourceFile As String, TargetFile As String)
    Dim f As Scripting.File
    Dim FSO As Scripting.FileSystemObject
    On Error GoTo ErrHandler
    Set FSO = New FileSystemObject
    Set f = FSO.GetFile(SourceFile)
    f.Copy TargetFile, True
    Set FSO = Nothing: Set f = Nothing
    Exit Sub
ErrHandler:
    ReThrow "FileCopy", Err
End Sub

Public Function IsNumber(x As Variant) As Boolean
1         Select Case VarType(x)
              Case vbDouble, vbInteger, vbSingle, vbLong ', vbCurrency, vbDecimal
2                 IsNumber = True
3         End Select
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SetSeparators
' Purpose    : Sets the Windows user settings for the decimal and thousands separators (as Control Panel > Region does),
'              returning the old values for RestoreSeparators. Takes effect at once, in every process: VBA's CDbl and
'              CDate, and the C# add-in, see the new values. For tests of behaviour on PCs whose decimal separator is a
'              comma. A test that calls it must call RestoreSeparators however it ends, including in its error handler;
'              if it doesn't (say Excel crashes, or the code is stopped in the debugger), reset them in Control Panel.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub SetSeparators(DecimalSep As String, ThousandsSep As String, ByRef OldDecimalSep As String, _
    ByRef OldThousandsSep As String)
    OldDecimalSep = GetLocaleString(LOCALE_SDECIMAL)
    OldThousandsSep = GetLocaleString(LOCALE_STHOUSAND)
    SetLocaleString LOCALE_STHOUSAND, ThousandsSep
    SetLocaleString LOCALE_SDECIMAL, DecimalSep
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : RestoreSeparators
' Purpose    : Puts back the decimal and thousands separators that SetSeparators returned.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub RestoreSeparators(OldDecimalSep As String, OldThousandsSep As String)
    SetLocaleString LOCALE_SDECIMAL, OldDecimalSep
    SetLocaleString LOCALE_STHOUSAND, OldThousandsSep
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SetTimeSeparator
' Purpose    : Sets the time separator in the Windows user settings (by replacing ":" in the time format, from which
'              Windows takes it), returning the old time format for RestoreTimeFormat. Takes effect at once, in every
'              process: in VBA's Format$, ":" is then Sep. Must be restored as for SetSeparators.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub SetTimeSeparator(Sep As String, ByRef OldTimeFormat As String)
    OldTimeFormat = GetLocaleString(LOCALE_STIMEFORMAT)
    SetLocaleString LOCALE_STIMEFORMAT, Replace(OldTimeFormat, ":", Sep)
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : RestoreTimeFormat
' Purpose    : Puts back the time format that SetTimeSeparator returned.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub RestoreTimeFormat(OldTimeFormat As String)
    SetLocaleString LOCALE_STIMEFORMAT, OldTimeFormat
End Sub

Private Function GetLocaleString(LCType As Long) As String
    Dim Buffer As String
    Dim n As Long
    Buffer = String(80, vbNullChar)
    n = GetLocaleInfoW(LOCALE_USER_DEFAULT, LCType, StrPtr(Buffer), Len(Buffer))
    If n = 0 Then Err.Raise vbObjectError + 1, "GetLocaleString", "GetLocaleInfo failed for LCType " & CStr(LCType)
    GetLocaleString = Left$(Buffer, n - 1)
End Function

Private Sub SetLocaleString(LCType As Long, value As String)
    If SetLocaleInfoW(LOCALE_USER_DEFAULT, LCType, StrPtr(value)) = 0 Then
        Err.Raise vbObjectError + 1, "SetLocaleString", "SetLocaleInfo failed for LCType " & CStr(LCType)
    End If
End Sub

