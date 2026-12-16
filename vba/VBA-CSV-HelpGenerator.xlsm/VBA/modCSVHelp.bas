Attribute VB_Name = "modCSVHelp"
Option Explicit

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CodeToRegister
' Purpose    : Generate VBA code to register a function.
' -----------------------------------------------------------------------------------------------------------------------
Function CodeToRegister(FunctionName, Description As String, ArgDescs)

    Const DQ = """"
    Dim code As String
    Dim i As Long
    
    If TypeName(ArgDescs) = "Range" Then ArgDescs = ArgDescs.value

    On Error GoTo ErrHandler

    'The Function Wizard shows plain text: drop the backticks that mark code in the source text
    '(MarkdownHelp and HelpForVBE keep them).
    Dim PlainDescription As String
    Dim PlainArgDesc As String
    PlainDescription = Replace(Description, "`", vbNullString)

    If Len(PlainDescription) > 255 Then Throw "Description is of length " & CStr(Len(PlainDescription)) & " but must be of length 255 or less."
    
    code = code & "' " & String(119, "-") & vbLf
    code = code & "' Procedure  : Register" & FunctionName & vbLf
    code = code & "' Purpose    : Register the function " & FunctionName & " with the Excel function wizard, with a link to its documentation as" & vbLf
    code = code & "'              ""Help on this function"". Suggest this function is called from a WorkBook_Open event." & vbLf
    code = code & "' " & String(119, "-") & vbLf

    code = code & "Public Sub Register" & FunctionName & "()" & vbLf
    code = code & "    Const Description As String = " & InsertBreaksInStringLiteral(DQ & Replace(PlainDescription, DQ, DQ & DQ) & DQ, 34) & vbLf
    code = code & "    Dim " & "ArgDescs() As String" & vbLf & vbLf
    code = code & "    On Error GoTo ErrHandler" & vbLf & vbLf
    
    code = code & "    ReDim " & "ArgDescs(" & CStr(LBound(ArgDescs, 1)) & " To " & CStr(UBound(ArgDescs, 1)) & ")" & vbLf

    For i = LBound(ArgDescs, 1) To UBound(ArgDescs, 1)
        PlainArgDesc = Replace(ArgDescs(i, 1), "`", vbNullString)
        If Len(PlainArgDesc) > 255 Then Throw "ArgDescs element " & CStr(i) & " is of length " & CStr(Len(PlainArgDesc)) & " but must be of length 255 or less."
        code = code & "    " & "ArgDescs(" & CStr(i) & ") = " & InsertBreaksInStringLiteral(DQ & Replace(PlainArgDesc, DQ, DQ & DQ) & DQ, IIf(i < 10, 18, 19)) & vbLf
    Next i

    code = code & "    If Application.Name = ""Microsoft Excel"" Then" & vbLf
    code = code & "        Dim o As Object" & vbLf
    code = code & "        Set o = Application" & vbLf
    'HelpContextID 0 and a web address as HelpFile: "Help on this function" opens the function's documentation page
    code = code & "        o.MacroOptions """ & FunctionName & """, Description, , , , , , , 0, ""https://pgs62.github.io/VBA-CSV/stable/" & LCase$(FunctionName) & "/"", ArgDescs" & vbLf
    code = code & "    End If" & vbLf
    
    code = code & "    Exit Sub" & vbLf & vbLf
    
    code = code & "ErrHandler:" & vbLf
    code = code & "    Debug.Print ""Warning: Registration of function " & FunctionName & " failed with error: "" & Err.Description" & vbLf
    code = code & "End Sub"

    CodeToRegister = Application.WorksheetFunction.Transpose(VBA.Split(code, vbLf))

    Exit Function
ErrHandler:
    CodeToRegister = "#CodeToRegister: " & Err.Description & "!"
End Function

Function InsertBreaksInStringLiteral(ByVal TheString As String, Optional FirstRowShorterBy As Long)

    Const FirstTab = 0
    Dim NextTabs As Long
    Const Width = 114
    Dim DoNewLine As Boolean
    Dim i As Long
    Dim LineLength As Long
    Dim Res As String
    Dim Words
    Dim WordsNLB
    
    On Error GoTo ErrHandler
    
    NextTabs = FirstRowShorterBy
    
    If InStr(TheString, " ") = 0 Then
        InsertBreaksInStringLiteral = TheString
        Exit Function
    End If
    
    Res = String(FirstTab, " ")
    LineLength = FirstTab + FirstRowShorterBy

    Words = VBA.Split(TheString, " ")
    WordsNLB = Words

    For i = LBound(Words) To UBound(Words)
        DoNewLine = LineLength + Len(WordsNLB(i)) > Width

        If DoNewLine Then
            Res = Res + " "" & _" + vbLf + String(NextTabs, " ") + """" + WordsNLB(i)
            LineLength = 1 + NextTabs + Len(WordsNLB(i))
        Else
            Res = Res + " " + WordsNLB(i)
            LineLength = LineLength + 1 + Len(WordsNLB(i))
        End If
    Next
    InsertBreaksInStringLiteral = Trim(Res)

    Exit Function
ErrHandler:
    Throw "#InsertBreaksInStringLiteral: " & Err.Description & "!"
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : HelpForVBE
' Purpose    : Generate a header to paste into the VBE. The header generated will be consistent with the registration
'              created by calling CodeToRegister.
' -----------------------------------------------------------------------------------------------------------------------
Function HelpForVBE(FunctionName As String, FunctionDescription As String, ArgNames, ArgDescriptions, _
        Optional ExtraHelp As String, Optional Author As String, Optional DateWritten As Long)

          Dim Hlp As String
          Dim i As Long
          Dim NumArgs As Long
          Dim Spacers As String
          
1         On Error GoTo ErrHandler
          
2         Hlp = Hlp & "' " & String(119, "-") & vbLf
3         Hlp = Hlp & "' Procedure : " & FunctionName & vbLf
4         If Len(Author) > 0 Then
5             Hlp = Hlp & "' Author    : " & Author & "" & vbLf
6         End If
7         If DateWritten <> 0 Then
8             Hlp = Hlp & "' Date      : " & Format$(DateWritten, "dd-mmm-yyyy") & vbLf
9         End If

10        Hlp = Hlp & "' Purpose   :" & InsertBreaks(FunctionDescription, Len("Len(ArgNames(i, 1))")) & vbLf
11        Hlp = Hlp & "' Arguments" & vbLf

12        If TypeName(ArgNames) = "Range" Then ArgNames = ArgNames.value

13        NumArgs = UBound(ArgNames, 1) - LBound(ArgNames, 1) + 1
14        For i = 1 To NumArgs
              '    If InStr(ArgNames(i, 1), "EOL") > 0 Then Stop
15            Hlp = Hlp & "' " & ArgNames(i, 1)
16            If Len(ArgNames(i, 1)) < 10 Then
17                Spacers = String(10 - Len(ArgNames(i, 1)), " ")
18            Else
19                Spacers = ""
20            End If
              
21            Hlp = Hlp & Spacers
22            Hlp = Hlp & ":" & InsertBreaks(ArgDescriptions(i, 1), Len(ArgNames(i, 1)) + Len(Spacers) + 2) + vbLf
23        Next
24        If Len(ExtraHelp) > 0 Then
25            Do While (Left$(ExtraHelp, 1) = vbLf Or Left$(ExtraHelp, 1) = vbCr)
26                ExtraHelp = Right$(ExtraHelp, Len(ExtraHelp) - 1)
27            Loop
28            Hlp = Hlp & ("'" & vbLf)
29            Hlp = Hlp & "' Notes     :"
30            Hlp = Hlp & InsertBreaks(ExtraHelp)
31            Hlp = Hlp & vbLf
32        End If
33        Hlp = Hlp & "' " & String(119, "-")
34        HelpForVBE = Application.WorksheetFunction.Transpose(VBA.Split(Hlp, vbLf))
35        Exit Function
ErrHandler:
36        HelpForVBE = "#HelpVBE: " & Err.Description & "!"
End Function

Function InsertBreaks(ByVal TheString As String, Optional FirstRowShorterBy As Long)

        Const FirstTab = 0
        Const NextTabs = 13
        Const Width = 106
        Dim DoNewLine As Boolean
        Dim i As Long
        Dim LineLength As Long
        Dim Res As String
        Dim Words
        Dim WordsNLB
    
        On Error GoTo ErrHandler
    
        If InStr(TheString, " ") = 0 Then
              InsertBreaks = TheString
              Exit Function
        End If
    
        TheString = Replace(TheString, vbLf, vbLf + " ")
        TheString = Replace(TheString, vbLf + "  ", vbLf + " ")
    
        Res = String(FirstTab, " ")
        LineLength = FirstTab + FirstRowShorterBy

        Words = VBA.Split(TheString, " ")
        WordsNLB = Words
        For i = LBound(Words) To UBound(Words)
              WordsNLB(i) = Replace(WordsNLB(i), vbLf, vbNullString)
        Next

        For i = LBound(Words) To UBound(Words)
              DoNewLine = LineLength + Len(WordsNLB(i)) > Width
              If i > 1 Then
                  If InStr(Words(i - 1), vbLf) > 0 Then
                      DoNewLine = True
                  End If
              End If

              If DoNewLine Then
                  Res = Res + vbLf + "'" + String(NextTabs, " ") + WordsNLB(i)
                  LineLength = 1 + NextTabs + Len(WordsNLB(i))
              Else
                  Res = Res + " " + WordsNLB(i)
                  LineLength = LineLength + 1 + Len(WordsNLB(i))
              End If
        Next
        InsertBreaks = Res

        Exit Function
ErrHandler:
        Throw "#InsertBreaks: " & Err.Description & "!"
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : MarkdownHelp
' Purpose    : The function's documentation page (docs/src/csvread.md or csvwrite.md), as Microsoft documents worksheet
'              functions: the title, the description, the syntax with optional arguments in square brackets, and a table
'              of the arguments. Then the VBA declaration, and links to the VBA and C# source.
'              The add-in's IntelliSense help (IntelliSenseFile.ReadDocumentation) reads these pages: the description is
'              the lines between the title and the first fenced block, so no heading may come between them, and the
'              arguments are the rows of the table.
' -----------------------------------------------------------------------------------------------------------------------
Function MarkdownHelp(SourceFile As String, FunctionName As String, ByVal FunctionDescription As String, _
        ArgNames, ArgDescriptions, Optional Replacements)

          Const RepoUrl As String = "https://github.com/PGS62/VBA-CSV/blob/main/"
          Dim Declaration As String
          Dim Hlp As String
          Dim i As Long
          Dim j As Long
          Dim LeftString As String
          Dim RightString As String
          Dim SourceCode As String
          Dim StringsToEncloseInBackTicks
          Dim ThisArgDescription As String

1         On Error GoTo ErrHandler
2         SourceCode = RawFileContents(SourceFile)
3         SourceCode = Replace(SourceCode, vbCrLf, vbLf)

4         LeftString = "Public Function " & FunctionName & "("

5         If InStr(SourceCode, LeftString) = 0 Then
6             LeftString = "Private Function " & FunctionName & "("
7             If InStr(SourceCode, LeftString) = 0 Then
8                 LeftString = "Function " & FunctionName & "("
9                 If InStr(SourceCode, LeftString) = 0 Then Throw "Cannot find function declaration in SourceFile"
10            End If
11        End If

12        Declaration = StringBetweenStrings(SourceCode, LeftString, ")", True, True)

          'Bodge - get the "As VarType"
          Dim matchPoint As Long
          Dim NextChars As String
13        matchPoint = InStr(SourceCode, Declaration)
14        NextChars = Mid$(SourceCode, matchPoint + Len(Declaration), 100)
15        If Left$(NextChars, 4) = " As " Then
16            NextChars = StringBetweenStrings(NextChars, " As ", vbLf, True, False)
17            NextChars = " " & Trim(NextChars)
18            Declaration = Declaration & NextChars
19        End If

20        Hlp = "# " & FunctionName & vbLf

21        StringsToEncloseInBackTicks = VStack(ArgNames, "CSVRead", "CSVWrite", "#", "!")

22        For j = 1 To sNRows(StringsToEncloseInBackTicks)
23            FunctionDescription = sRegExReplace(FunctionDescription, "\b" & StringsToEncloseInBackTicks(j, 1) & "\b", "`" & StringsToEncloseInBackTicks(j, 1) & "`", True)
24        Next j

25        Hlp = Hlp & FunctionDescription & vbLf & vbLf

26        Hlp = Hlp & "```" & vbLf & _
              SyntaxLine(FunctionName, Declaration) & vbLf & _
              "```" & vbLf & vbLf & _
              "|Argument|Description|" & vbLf & _
              "|:-------|:----------|"
          
27        For i = 1 To sNRows(ArgNames)
28            ThisArgDescription = ArgDescriptions(i, 1)
29            For j = 1 To sNRows(StringsToEncloseInBackTicks)
30                ThisArgDescription = sRegExReplace(ThisArgDescription, "\b" & StringsToEncloseInBackTicks(j, 1) & "\b", "`" & StringsToEncloseInBackTicks(j, 1) & "`", True)
31            Next j
32            ThisArgDescription = Replace(ThisArgDescription, vbCrLf, vbLf)
33            ThisArgDescription = Replace(ThisArgDescription, vbCr, vbLf)
34            ThisArgDescription = Replace(ThisArgDescription, vbLf, "<br/>")
35            Hlp = Hlp & vbLf & "|`" & ArgNames(i, 1) & "`|" & ThisArgDescription & "|"
36        Next i

          'The VBA declaration, then the source links. ChrW(183) is a middle dot.
          Hlp = Hlp & vbLf & vbLf & "## Declaration in VBA" & vbLf & vbLf & _
              "```vba" & vbLf & _
              Declaration & vbLf & _
              "```" & vbLf & vbLf & _
              "Source: [VBA](" & RepoUrl & "vba/VBA-CSV.xlsm/VBA/modCSVReadWrite.bas) " & ChrW(183) & _
              " [C#](" & RepoUrl & "dotnet-addin/CSVReadWrite.AddIn/src/Core/Csv" & Mid$(FunctionName, 4) & ".cs)"

37        If Not IsMissing(Replacements) Then
38            If TypeName(Replacements) = "Range" Then
39                Replacements = Replacements.value
40            End If
41            For i = 1 To sNRows(Replacements)
42                Hlp = Replace(Hlp, Replacements(i, 1), Replacements(i, 2))
43            Next i
44        End If

45        MarkdownHelp = Application.Transpose(VBA.Split(Hlp, vbLf))

46        Exit Function
ErrHandler:
47        MarkdownHelp = "#MarkdownHelp (line " & CStr(Erl) + "): " & Err.Description & "!"
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SyntaxLine
' Purpose    : The function's syntax in the style of Microsoft's documentation of worksheet functions, such as
'              CSVRead(FileName, [ConvertTypes], [Delimiter], ...), with optional arguments in square brackets, taken
'              from its VBA declaration. Lines are broken after a comma once they pass Width characters.
' -----------------------------------------------------------------------------------------------------------------------
Private Function SyntaxLine(FunctionName As String, Declaration As String) As String
    Const Width As Long = 100
    Dim Args As String
    Dim Arg As String
    Dim Words() As String
    Dim Pieces() As String
    Dim Res As String
    Dim LineLength As Long
    Dim i As Long
    Dim k As Long
    Dim Indent As String

    'The text between the first "(" and the ")" that closes it. Defaults in the declaration have no parentheses.
    Args = Replace(Declaration, " _" & vbLf, " ")
    Args = Mid$(Args, InStr(Args, "(") + 1)
    Args = Left$(Args, InStr(Args, ")") - 1)
    Pieces = VBA.Split(Args, ",")

    Indent = String(Len(FunctionName) + 1, " ")
    Res = FunctionName & "("
    LineLength = Len(Res)
    For i = LBound(Pieces) To UBound(Pieces)
        Words = VBA.Split(Application.WorksheetFunction.Trim(Pieces(i)), " ")
        k = LBound(Words)
        Do While k < UBound(Words)
            Select Case Words(k)
                Case "Optional", "ByVal", "ByRef", "ParamArray"
                    k = k + 1
                Case Else
                    Exit Do
            End Select
        Loop
        Arg = Words(k)
        If Words(LBound(Words)) = "Optional" Then Arg = "[" & Arg & "]"
        If i < UBound(Pieces) Then Arg = Arg & ","
        If i > LBound(Pieces) Then
            If LineLength + 1 + Len(Arg) > Width Then
                Res = Res & vbLf & Indent & Arg
                LineLength = Len(Indent) + Len(Arg)
            Else
                Res = Res & " " & Arg
                LineLength = LineLength + 1 + Len(Arg)
            End If
        Else
            Res = Res & Arg
            LineLength = LineLength + Len(Arg)
        End If
    Next i
    SyntaxLine = Res & ")"
End Function

Function RawFileContents(FileName As String)
    Dim F As Scripting.File
    Dim FSO As New FileSystemObject
    Dim T As Scripting.TextStream
    On Error GoTo ErrHandler
    Set F = FSO.GetFile(FileName)
    Set T = F.OpenAsTextStream()
    RawFileContents = T.ReadAll
    T.Close

    Exit Function
ErrHandler:
    Throw "#RawFileContents (line " & CStr(Erl) + "): " & Err.Description & "!"
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CSharp
' Purpose    : Generate the C# method signature of an Excel-DNA worksheet function, as in
'              dotnet-addin\CSVReadWrite.AddIn\src\WorksheetFunctions.cs: one [ExcelArgument] attribute per argument,
'              carrying that argument's Function Wizard help. Returns a column of lines, from "public static object
'              FunctionName(" to the last argument, which ends with ")".
' Parameters :
'  FunctionName    : The method name, such as CSVRead (also the worksheet function's name).
'  ArgNames        : The argument names, a one-column range or array.
'  ArgDescriptions : The argument descriptions, same shape as ArgNames, each 255 characters at most.
'  AllowReference  : Optional. Comma-separated names of arguments to declare with AllowReference = true, so that
'                    Excel passes a range reference rather than its values (CSVWrite's Data needs this).
' -----------------------------------------------------------------------------------------------------------------------
Function CSharp(FunctionName As String, ArgNames, ArgDescriptions, Optional AllowReference As String)

    Const DQ = """"
    Dim Escaped As String
    Dim i As Long
    Dim Lines() As String
    Dim NumArgs As Long
    Dim Ref As String
    Dim Result() As String

    On Error GoTo ErrHandler

    If TypeName(ArgNames) = "Range" Then ArgNames = ArgNames.value
    If TypeName(ArgDescriptions) = "Range" Then ArgDescriptions = ArgDescriptions.value

    NumArgs = UBound(ArgNames, 1) - LBound(ArgNames, 1) + 1
    If UBound(ArgDescriptions, 1) - LBound(ArgDescriptions, 1) + 1 <> NumArgs Then
        Throw "ArgNames has " & CStr(NumArgs) & " rows but ArgDescriptions has " & _
            CStr(UBound(ArgDescriptions, 1) - LBound(ArgDescriptions, 1) + 1)
    End If

    ReDim Lines(0 To NumArgs)
    Lines(0) = "        public static object " & FunctionName & "("

    For i = 1 To NumArgs
        If Len(ArgNames(LBound(ArgNames, 1) + i - 1, LBound(ArgNames, 2))) = 0 Then Throw "ArgNames element " & CStr(i) & " is empty"
        'Plain text for the Function Wizard: no Markdown backticks
        Escaped = Replace(ArgDescriptions(LBound(ArgDescriptions, 1) + i - 1, LBound(ArgDescriptions, 2)), "`", vbNullString)
        If Len(Escaped) > 255 Then
            Throw "ArgDescriptions element " & CStr(i) & " is of length " & CStr(Len(Escaped)) & _
                " but must be of length 255 or less."
        End If
        'As a C# string literal: backslash first, then the characters it introduces
        Escaped = Replace(Escaped, "\", "\\")
        Escaped = Replace(Escaped, DQ, "\" & DQ)
        Escaped = Replace(Escaped, vbCr, "\r")
        Escaped = Replace(Escaped, vbLf, "\n")
        Escaped = Replace(Escaped, vbTab, "\t")

        If InStr("," & Replace(AllowReference, " ", "") & ",", "," & ArgNames(LBound(ArgNames, 1) + i - 1, LBound(ArgNames, 2)) & ",") > 0 Then
            Ref = ", AllowReference = true"
        Else
            Ref = ""
        End If

        Lines(i) = "            [ExcelArgument(Name = " & DQ & ArgNames(LBound(ArgNames, 1) + i - 1, LBound(ArgNames, 2)) & DQ & _
            ", Description = " & DQ & Escaped & DQ & Ref & ")] object " & _
            ArgNames(LBound(ArgNames, 1) + i - 1, LBound(ArgNames, 2)) & IIf(i < NumArgs, ",", ")")
    Next i

    'A column of lines, built directly: WorksheetFunction.Transpose fails on strings longer than 255 characters
    ReDim Result(1 To NumArgs + 1, 1 To 1)
    For i = 0 To NumArgs
        Result(i + 1, 1) = Lines(i)
    Next i
    CSharp = Result

    Exit Function
ErrHandler:
    CSharp = "#CSharp: " & Err.Description & "!"
End Function
