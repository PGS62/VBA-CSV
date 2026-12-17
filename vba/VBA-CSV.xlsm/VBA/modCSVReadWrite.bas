Attribute VB_Name = "modCSVReadWrite"
' CSVReadWrite (formerly VBA-CSV)

' Copyright (C) 2025 - Philip Swannell
' License MIT (https://opensource.org/licenses/MIT)
' Documentation: https://pgs62.github.io/VBA-CSV/
' This version at: https://github.com/PGS62/VBA-CSV/releases/tag/v1.0.3

'Installation:
'1) Import this module into your project (Open VBA Editor, Alt + F11; File > Import File).

'2) Add three references (In VBA Editor Tools > References)
'   Microsoft Scripting Runtime
'   Microsoft VBScript Regular Expressions 5.5 (or a later version if available)
'   Microsoft Active X Data Objects 6.1 Library (or later version if available)

'3) If you would prefer the arrays returned by CSVRead to be zero-based rather than one-based
'   then change constant m_LBound to 0.

'4) If the host application is Excel and you plan to call the functions from worksheet formulas
'   then you might like to tell Excel's Function Wizard about them by adding calls to RegisterCSVRead
'   and RegisterCSVWrite to the project's Workbook_Open event, which lives in the ThisWorkbook class
'   module.

'        Private Sub Workbook_Open()
'            RegisterCSVRead
'            RegisterCSVWrite
'        End Sub

'5) An alternative (or additional) approach to providing help on CSVRead and CSVWrite is:
'   a) Install Excel-DNA Intellisense. See https://github.com/Excel-DNA/IntelliSense#getting-started
'   b) Copy the worksheet _Intellisense_ from
'      https://github.com/PGS62/VBA-CSV/releases/download/v1.0.3/VBA-CSV-Intellisense.xlsx
'      into the workbook that contains this VBA code.

'6) If you envisage calling CSVRead and CSVWrite only from VBA code and not from worksheet formulas
'   then consider changing constant m_ErrorStyle to be es_RaiseError.
'   https://pgs62.github.io/VBA-CSV/stable/errors/

Option Explicit

Private Enum enmErrorStyle
    es_ReturnString = 0
    es_RaiseError = 1
End Enum

Private Const m_ErrorStyle As Long = es_ReturnString

Private Const m_LBound As Long = 1

'This module's version, which CSVRead() and CSVWrite() return when called with no arguments (see VersionLine).
'Update it at each release, with the version in the header above.
Private Const m_Version As String = "1.0.3"
Private Const m_DocumentationURL As String = "https://pgs62.github.io/VBA-CSV/stable/"

'Set to True when debugging for more informative error description (i.e. with call stack).
Private Const m_ErrorStringsEmbedCallStack As Boolean = False

Private m_FSO As Scripting.FileSystemObject
'When streaming, the number of characters of line ending (0, 1 or 2) that GetMoreFromStream added at the end
'of the text, so not part of the file.
Private m_TerminatorLen As Long
Private Const DQ = """"
Private Const DQ2 = """"""

'The two constants below set the range of years to which date strings with two-digit years are converted.
Private Const m_2DigitYearIsFrom As Long = 1930
Private Const m_2DigitYearIsTo As Long = 2029

#If VBA7 And Win64 Then
'for 64-bit Excel
Private Declare PtrSafe Function URLDownloadToFile Lib "urlmon" Alias "URLDownloadToFileA" (ByVal pCaller As LongPtr, ByVal szURL As String, ByVal szFileName As String, ByVal dwReserved As LongPtr, ByVal lpfnCB As LongPtr) As Long
#Else
'for 32-bit Excel
Private Declare Function URLDownloadToFile Lib "urlmon" Alias "URLDownloadToFileA" (ByVal pCaller As Long, ByVal szURL As String, ByVal szFileName As String, ByVal dwReserved As Long, ByVal lpfnCB As Long) As Long
#End If

Private Enum enmSourceType
    st_File = 0
    st_URL = 1
    st_String = 2
End Enum

' Experimental branch: bundles the ~22 settings that ConvertField previously received as separate
' parameters but which are invariant across an entire CSVRead call (or, in the ColByColFormatting
' path, across a single column) - only Field, FieldLength and quoteCount genuinely vary field-by-
' field. Passed ByRef as a single parameter instead, since a micro-benchmark (modParamCountBenchmark,
' also on this branch) showed VBA's per-call overhead scales with parameter count even when every
' parameter is passed ByRef, and that reading a handful of fields back out of a UDT costs very little
' by comparison.
Private Type TConvertSettings
    AnyConversion As Boolean
    TrimFields As Boolean
    QuoteChar As String
    ConvertQuoted As Boolean
    KeepQuotes As Boolean
    ShowNumbersAsNumbers As Boolean
    SepStandard As Boolean
    DecimalSeparator As String
    SysDecimalSeparator As String
    ShowDatesAsDates As Boolean
    ISO8601 As Boolean
    AcceptWithoutTimeZone As Boolean
    AcceptWithTimeZone As Boolean
    DateOrder As Long
    DateSeparator As String
    SysDateSeparator As String
    AnySentinels As Boolean
    Sentinels As Scripting.Dictionary
    MaxSentinelLength As Long
    ShowMissingsAs As Variant
    AscSeparator As Long
    TryNumberFirst As Boolean
End Type

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CSVRead
' Purpose   : Returns the contents of a CSV file, a file at a URL, or a string of CSV text, as an
'             array.
' Arguments
' FileName  : The full name of the file, including the path; or the URL of a file (`http://` or `https://`);
'             or a string of CSV text. Call CSVRead with no arguments to see which version you have (the
'             add-in or the VBA module, and its version number) and the address of this documentation.
' ConvertTypes: Which fields to convert from strings to numbers, dates, Booleans or errors. Give a string of
'             letters from `NDBETQK`, in any order:
'             1) `N` numbers, returned as Doubles.
'             2) `D` dates that match DateFormat, returned as Dates.
'             3) `B` fields that match TrueStrings or FalseStrings, returned as Booleans.
'             4) `E` Excel errors, such as `#N/A` and `#VALUE!`, returned as error values.
'             5) `T` leading and trailing spaces trimmed (spaces inside quotes are kept).
'             6) `Q` quoted fields converted too (otherwise only unquoted fields are). Needs at least one
'             of `NDBE`.
'             7) `K` quoted fields returned with their quotes. Cannot be combined with `Q`.
'
'             `TRUE` means `NDB`; `FALSE` (the default) means no conversion.
'
'             To convert columns differently, give an array or range with two columns (or two rows):
'             columns on the left (or top) and letters on the right (or bottom). Identify each column by
'             number, by header (this needs HeaderRowNum), or as 0 for all other columns. From VBA, an
'             array of pairs also works: `Array(Array(0,"N"),Array(3,""),Array("Phone",""))` converts
'             numbers in every column except column 3 and the column headed "Phone".
' Delimiter : The string that separates fields. It may have several characters, but cannot start with a
'             double quote, line feed or carriage return.
'
'             If omitted, the delimiter is the first comma, tab, semicolon, colon or pipe found outside
'             quotes in the first 10,000 characters, skipping the DecimalSeparator and any colons in a
'             date-with-time first field. If there is none, it is comma, or semicolon if DecimalSeparator
'             is a comma.
'
'             Enter `FALSE` to read the file as plain text, as a text editor shows it: one line per
'             element, split at every line break, inside quotes or not.
' IgnoreRepeated: If `TRUE`, delimiters at the start or end of a line, or straight after another delimiter,
'             are ignored. Useful for fixed-width files padded with delimiters. Defaults to `FALSE`.
' DateFormat: The format of dates in the file, used by ConvertTypes `D`: `Y-M-D` (the default), `D-M-Y` or
'             `M-D-Y`, with `-`, `/` or a space between the parts (letters may be repeated, as in
'             `DD/MM/YYYY`). Dates may include a time.
'
'             Alternatively, `ISO` converts ISO 8601 dates-with-time without a time zone, such as
'             `2021-08-26T09:11:30`, and `ISOZ` those with one, such as `2021-08-26T13:11:30+05:00`,
'             returned in UTC.
' Comment   : Lines that start with this string are skipped.
' IgnoreEmptyLines: If `TRUE`, empty lines are skipped. If `FALSE` (the default), each empty line gives a
'             row of ShowMissingsAs values.
' HeaderRowNum: The row that contains headers, or 0 (the default) if there are none. Header fields are
'             trimmed but never type-converted.
'
'             By default SkipToRow is the row after HeaderRowNum, so the header row is not returned; from
'             VBA, it is available through HeaderRow. If SkipToRow equals HeaderRowNum, the header row is
'             the first row of the return.
'
'             ConvertTypes can identify columns by header only if HeaderRowNum is set.
' SkipToRow : The first row of the file to return. Defaults to HeaderRowNum + 1, which is row 1 if there is
'             no header row. Rows are counted after skipping lines removed by Comment or IgnoreEmptyLines;
'             HeaderRowNum is counted the same way.
' SkipToCol : The first column to return: a number, or a string matching a header (in row HeaderRowNum, or
'             row 1 if HeaderRowNum is 0). Defaults to 1.
' NumRows   : The number of rows to return. If omitted or 0, all rows from SkipToRow to the end of the file
'             are returned. If the file has fewer rows, the return is padded with ShowMissingsAs.
' NumCols   : The number of columns to return, or a string matching a header (as for SkipToCol) to return
'             columns up to that one. If omitted or 0, all columns from SkipToCol are returned. If the file
'             has fewer columns, the return is padded with ShowMissingsAs.
' TrueStrings: The strings that represent `TRUE` in the file: a string, an array or a range. A string with
'             commas, such as `"Yes,Y"`, gives several. Defaults to `TRUE`, `True` and `true`. Allowed only
'             when ConvertTypes includes `B`.
' FalseStrings: The strings that represent `FALSE` in the file: a string, an array or a range. A string with
'             commas, such as `"No,N"`, gives several. Defaults to `FALSE`, `False` and `false`. Allowed
'             only when ConvertTypes includes `B`.
' MissingStrings: The strings that represent missing values in the file, given as for TrueStrings. Fields
'             that match them are returned as ShowMissingsAs, as are empty fields.
' ShowMissingsAs: The value returned for missing fields: empty fields, fields that match MissingStrings, and
'             the padding added for short lines or when NumRows or NumCols exceed the file's size. In a
'             worksheet formula it defaults to the empty string; from VBA it defaults to Empty. `#N/A` is a
'             common alternative.
' Encoding  : `ASCII`, `ANSI`, `UTF-8` or `UTF-16`. `ANSI` means the Windows ANSI code page, which CSVWrite
'             also uses: `Windows-1252` on Western-locale PCs. Usually best omitted: CSVRead recognises
'             UTF-8 and UTF-16 files by their byte order mark and otherwise assumes ANSI. Give `UTF-8` or
'             `UTF-16` for a file in that encoding that has no byte order mark.
' DecimalSeparator: The character used as the decimal point in the file's numbers, such as a comma in
'             `3,14`. Defaults to the Windows regional setting. When it is a comma, comma is not considered
'             when detecting the Delimiter.
' HeaderRow : For use from VBA only: a variable passed by reference that receives the header row (row
'             HeaderRowNum), trimmed and unquoted but not type-converted. Set to Empty if HeaderRowNum is
'             0.
'
' Notes     : See also companion function CSVWrite.
'
'             The function handles all csv files that conform to the standards described in RFC4180
'             https://www.rfc-editor.org/rfc/rfc4180.txt including files with quoted fields.
'
'             In addition the function handles files which break some of those standards:
'             * Not all lines of the file need have the same number of fields. The function "pads" with
'             ShowMissingsAs values.
'             * Fields which start with a double quote but do not end with a double quote are handled by
'             being returned unchanged. Necessarily such fields have an even number of double quotes, or
'             otherwise the field will be treated as the last field in the file.
'             * The standard states that csv files should have Windows-style line endings, but the function
'             supports files with Windows, Unix and (old) Mac line endings. Files may also have mixed line
'             endings.
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVRead(Optional ByVal FileName As Variant, Optional ByVal ConvertTypes As Variant = False, _
          Optional ByVal Delimiter As Variant, Optional ByVal IgnoreRepeated As Variant = False, _
          Optional ByVal DateFormat As Variant = "Y-M-D", Optional ByVal Comment As Variant = "", _
          Optional ByVal IgnoreEmptyLines As Variant = False, Optional ByVal HeaderRowNum As Variant = 0, _
          Optional ByVal SkipToRow As Variant = 0, Optional ByVal SkipToCol As Variant = 1, _
          Optional ByVal NumRows As Variant = 0, Optional ByVal NumCols As Variant = 0, _
          Optional ByVal TrueStrings As Variant, Optional ByVal FalseStrings As Variant, _
          Optional ByVal MissingStrings As Variant, Optional ByVal ShowMissingsAs As Variant, _
          Optional ByVal Encoding As Variant, Optional ByVal DecimalSeparator As Variant = "", _
          Optional ByRef HeaderRow As Variant) As Variant
Attribute CSVRead.VB_Description = "Returns the contents of a CSV file, a file at a URL, or a string of CSV text, as an array."
Attribute CSVRead.VB_ProcData.VB_Invoke_Func = " \n14"

          'The arguments that must be a string, a Boolean or a whole number are declared as Variant and checked here,
          'so that one of the wrong type gives an error that names it. Declared with those types, Excel would refuse
          'the call and show #VALUE!, without saying which argument was wrong, and VBA would convert, say, 2.5 to 2.
          'See ArgToString, ArgToBoolean and ArgToLong.
          Dim strFileName As String
          Dim blnIgnoreRepeated As Boolean
          Dim strDateFormat As String
          Dim strComment As String
          Dim blnIgnoreEmptyLines As Boolean
          Dim lngHeaderRowNum As Long
          Dim lngSkipToRow As Long
          Dim lngNumRows As Long
          Dim strDecimalSeparator As String

          'CSVRead() says which version this is. Only an omitted FileName: a blank cell gives "".
          If IsOmitted(FileName) Then
              CSVRead = VersionLine()
              Exit Function
          End If

1         On Error GoTo ErrHandler
2         strFileName = ArgToString(FileName, "FileName")
3         blnIgnoreRepeated = ArgToBoolean(IgnoreRepeated, "IgnoreRepeated")
4         strDateFormat = ArgToString(DateFormat, "DateFormat")
5         strComment = ArgToString(Comment, "Comment")
6         blnIgnoreEmptyLines = ArgToBoolean(IgnoreEmptyLines, "IgnoreEmptyLines")
7         lngHeaderRowNum = ArgToLong(HeaderRowNum, "HeaderRowNum")
8         lngSkipToRow = ArgToLong(SkipToRow, "SkipToRow")
9         lngNumRows = ArgToLong(NumRows, "NumRows")
10        strDecimalSeparator = ArgToString(DecimalSeparator, "DecimalSeparator")

11        CSVRead = CSVReadCore(strFileName, ConvertTypes, Delimiter, blnIgnoreRepeated, strDateFormat, strComment, _
              blnIgnoreEmptyLines, lngHeaderRowNum, lngSkipToRow, SkipToCol, lngNumRows, NumCols, TrueStrings, _
              FalseStrings, MissingStrings, ShowMissingsAs, Encoding, strDecimalSeparator, HeaderRow)

12        Exit Function
ErrHandler:
13        CSVRead = ReThrow("CSVRead", Err, m_ErrorStyle = es_ReturnString)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CSVReadCore
' Purpose   : The body of CSVRead, which has converted the arguments that have a type of their own.
' -----------------------------------------------------------------------------------------------------------------------
Private Function CSVReadCore(ByVal FileName As String, ByVal ConvertTypes As Variant, _
          ByVal Delimiter As Variant, ByVal IgnoreRepeated As Boolean, _
          ByVal DateFormat As String, ByVal Comment As String, _
          ByVal IgnoreEmptyLines As Boolean, ByVal HeaderRowNum As Long, _
          ByVal SkipToRow As Long, ByVal SkipToCol As Variant, _
          ByVal NumRows As Long, ByVal NumCols As Variant, _
          ByVal TrueStrings As Variant, ByVal FalseStrings As Variant, _
          ByVal MissingStrings As Variant, ByVal ShowMissingsAs As Variant, _
          ByVal Encoding As Variant, ByVal DecimalSeparator As String, _
          ByRef HeaderRow As Variant) As Variant

          Const Err_Delimiter As String = "Delimiter must be a string, FALSE (to read the file as plain text) or " & _
              "omitted (to detect it from the file)"
          Const Err_Delimiter2 As String = "Delimiter must have at least one character and cannot start with a double " & _
              "quote, line feed or carriage return"
          Const Err_FileEmpty As String = "File is empty"
          Const Err_FunctionWizard  As String = "Disabled in Function Wizard"
          Const Err_NumRows As String = "NumRows must be positive to read a given number of rows, or zero or omitted to " & _
              "read all rows from SkipToRow to the end of the file"
          Const Err_Seps1 As String = "DecimalSeparator must be a single character"
          Const Err_Seps2 As String = "DecimalSeparator must not be equal to the first character of Delimiter or to a " & _
              "line-feed or carriage-return"
          Const Err_SkipToRow As String = "SkipToRow must be at least 1"
          Const Err_Comment As String = "Comment must not contain double-quote, line feed or carriage return"
          Const Err_HeaderRowNum As String = "HeaderRowNum must be greater than or equal to zero and less than or equal to SkipToRow"
          
          Dim AcceptWithoutTimeZone As Boolean
          Dim AcceptWithTimeZone As Boolean
          Dim Adj As Long
          Dim AnyConversion As Boolean
          Dim AnySentinels As Boolean
          Dim AscSeparator As Long
          Dim CallingFromWorksheet As Boolean
          Dim CharSet As String
          Dim ColByColFormatting As Boolean
          Dim ColIndexes() As Long
          Dim ConvertQuoted As Boolean
          Dim CSVContents As String
          Dim CTDict As Scripting.Dictionary
          Dim DateOrder As Long
          Dim DateSeparator As String
          Dim Err_StringTooLong As String
          Dim EstNumChars As Long
          Dim FileSize As Long
          Dim i As Long
          Dim ISO8601 As Boolean
          Dim j As Long
          Dim k As Long
          Dim KeepQuotes As Boolean
          Dim Lengths() As Long
          Dim MaxSentinelLength As Long
          Dim MSLIA As Long
          Dim NotDelimited As Boolean
          Dim NumColsFound As Long
          Dim NumColsInReturn As Long
          Dim NumColsPopulated As Long
          Dim NumFields As Long
          Dim NumRowsFound As Long
          Dim NumRowsInReturn As Long
          Dim NumRowsPopulated As Long
          Dim QuoteCounts() As Long
          Dim Ragged As Boolean
          Dim ReturnArray() As Variant
          Dim RowIndexes() As Long
          Dim Sentinels As Scripting.Dictionary
          Dim SepStandard As Boolean
          Dim Settings As TConvertSettings
          Dim ShowBooleansAsBooleans As Boolean
          Dim ShowDatesAsDates As Boolean
          Dim ShowErrorsAsErrors As Boolean
          Dim ShowMissingsAsEmpty As Boolean
          Dim ShowNumbersAsNumbers As Boolean
          Dim SourceType As enmSourceType
          Dim Starts() As Long
          Dim strDelimiter As String
          Dim Stream As ADODB.Stream
          Dim SysDateSeparator As String
          Dim SysDecimalSeparator As String
          Dim T0 As Double 'Diagnostic timers (Experimental branch), Parse = T1-T0, Convert = T2-T1
          Dim t1 As Double
          Dim t2 As Double
          Dim TempFile As String
          Dim TrimFields As Boolean
          Dim TryNumberFirst As Boolean
          
1         On Error GoTo ErrHandler

2         SourceType = InferSourceType(FileName)

          'Download file from internet to local temp folder
3         If SourceType = st_URL Then
4             TempFile = Environ$("Temp") & "\VBA-CSV\Downloads\DownloadedFile.csv"
5             FileName = Download(FileName, TempFile)
6             SourceType = st_File
7         End If

          'Parse and validate inputs...
8         If SourceType <> st_String Then
9             FileSize = GetFileSize(FileName)
10            If FileSize = 0 Then Throw Err_FileEmpty
11            ParseEncoding FileName, Encoding, CharSet
12            EstNumChars = EstimateNumChars(FileSize, CStr(Encoding))
13        End If

          'DecimalSeparator defaults to the system's before the delimiter is inferred, since InferDelimiter skips it
          '(so that where it is a comma, comma is not taken as the delimiter).
14        SysDecimalSeparator = SystemDecimalSeparator()
15        If DecimalSeparator = vbNullString Then DecimalSeparator = SysDecimalSeparator

16        If VarType(Delimiter) = vbBoolean Then
17            If Not Delimiter Then
18                NotDelimited = True
19            Else
20                Throw Err_Delimiter & ", but is " & DescribeArg(Delimiter)
21            End If
22        ElseIf VarType(Delimiter) = vbString Then
23            If Len(Delimiter) = 0 Then
24                strDelimiter = InferDelimiter(SourceType, FileName, DecimalSeparator, CharSet)
25            ElseIf Left$(Delimiter, 1) = DQ Or Left$(Delimiter, 1) = vbLf Or Left$(Delimiter, 1) = vbCr Then
26                Throw Err_Delimiter2
27            Else
28                strDelimiter = Delimiter
29            End If
30        ElseIf IsEmpty(Delimiter) Or IsMissing(Delimiter) Then
31            strDelimiter = InferDelimiter(SourceType, FileName, DecimalSeparator, CharSet)
32        Else
33            Throw Err_Delimiter & ", but is " & DescribeArg(Delimiter)
34        End If

35        AscSeparator = Asc(DecimalSeparator)

36        If DecimalSeparator = SysDecimalSeparator Then
37            SepStandard = True
38        ElseIf Len(DecimalSeparator) <> 1 Then
39            Throw Err_Seps1
40        End If
          'Whether or not DecimalSeparator is the system's: numbers in the file could not be told from delimiters
41        If DecimalSeparator = Left$(strDelimiter, 1) Or DecimalSeparator = vbLf Or DecimalSeparator = vbCr Then
42            Throw Err_Seps2
43        End If

44        Set CTDict = New Scripting.Dictionary

45        ParseConvertTypes ConvertTypes, ShowNumbersAsNumbers, _
              ShowDatesAsDates, ShowBooleansAsBooleans, ShowErrorsAsErrors, _
              ConvertQuoted, KeepQuotes, TrimFields, ColByColFormatting, HeaderRowNum, CTDict

46        Set Sentinels = New Scripting.Dictionary
47        MakeSentinels Sentinels, ConvertQuoted, strDelimiter, MaxSentinelLength, AnySentinels, ShowBooleansAsBooleans, _
              ShowErrorsAsErrors, ShowMissingsAs, TrueStrings, FalseStrings, MissingStrings: TryNumberFirst = ShowNumbersAsNumbers _
              And (Not AnySentinels Or SentinelsAreNumericSafe(Sentinels, SepStandard, DecimalSeparator, AscSeparator, SysDecimalSeparator))

48        If ShowDatesAsDates Then
49            ParseDateFormat DateFormat, DateOrder, DateSeparator, ISO8601, AcceptWithoutTimeZone, AcceptWithTimeZone
50            SysDateSeparator = SystemDateSeparator()
51        End If

52        If HeaderRowNum < 0 Then Throw Err_HeaderRowNum
53        If SkipToRow = 0 Then SkipToRow = HeaderRowNum + 1
54        If HeaderRowNum > SkipToRow Then Throw Err_HeaderRowNum

55        If Not IsOneAndZero(SkipToCol, NumCols) Then
56            AmendSkipToColAndNumCols FileName, SkipToCol, NumCols, Delimiter, IgnoreRepeated, Comment, IgnoreEmptyLines, _
                  HeaderRowNum, Encoding
57        End If

58        If SkipToCol = 0 Then SkipToCol = 1
59        If SkipToRow < 1 Then Throw Err_SkipToRow
60        If NumRows < 0 Then Throw Err_NumRows

61        If HeaderRowNum > SkipToRow Then Throw Err_HeaderRowNum
             
62        If InStr(Comment, DQ) > 0 Or InStr(Comment, vbLf) > 0 Or InStr(Comment, vbCr) > 0 Then Throw Err_Comment
          'End of input validation
          
63        CallingFromWorksheet = IsWorksheetCall()
          'From a worksheet, ShowMissingsAs defaults to "", not Empty: a spilled Empty shows as 0, and AVERAGE etc. of
          'the spilled cells count it. A blank cell counts as omitted. Calls from VBA keep Empty.
          If CallingFromWorksheet Then
              If IsMissing(ShowMissingsAs) Then
                  ShowMissingsAs = ""
              ElseIf IsObject(ShowMissingsAs) Then
                  If TypeOf ShowMissingsAs Is Range Then
                      If ShowMissingsAs.Cells.CountLarge = 1 Then
                          If IsEmpty(ShowMissingsAs.Value2) Then ShowMissingsAs = ""
                      End If
                  End If
              ElseIf IsEmpty(ShowMissingsAs) Then
                  ShowMissingsAs = ""
              End If
          End If
          
64        If CallingFromWorksheet Then
65            If FunctionWizardActive() Then
66                CSVReadCore = "#" & Err_FunctionWizard & "!"
67                Exit Function
68            End If
69        End If
          
70        If NotDelimited Then
71            HeaderRow = Empty
72            CSVReadCore = ParseTextFile(FileName, SourceType <> st_String, CharSet, SkipToRow, NumRows, CallingFromWorksheet)
73            Exit Function
74        End If
          'T0 = Timer 'Diagnostic timer (Experimental branch) - commented out, see Dim T0 above
                
75        If SourceType = st_String Then
76            CSVContents = FileName
77            ParseCSVContents CSVContents, Nothing, DQ, strDelimiter, Comment, IgnoreEmptyLines, _
                  IgnoreRepeated, SkipToRow, HeaderRowNum, NumRows, NumRowsFound, NumColsFound, _
                  NumFields, Ragged, Starts, Lengths, RowIndexes, ColIndexes, QuoteCounts, HeaderRow, EstNumChars
78        Else
79            If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
                  
80            Set Stream = New ADODB.Stream
81            Stream.CharSet = CharSet
82            Stream.Open
83            Stream.LoadFromFile FileName
84            If Stream.EOS Then Throw Err_FileEmpty

85            If SkipToRow = 1 And NumRows = 0 Then
86                ReadAllFromStream Stream, CSVContents, EstNumChars
87                Stream.Close
88                ParseCSVContents CSVContents, Nothing, DQ, strDelimiter, Comment, IgnoreEmptyLines, _
                      IgnoreRepeated, SkipToRow, HeaderRowNum, NumRows, NumRowsFound, NumColsFound, NumFields, _
                      Ragged, Starts, Lengths, RowIndexes, ColIndexes, QuoteCounts, HeaderRow, EstNumChars
89            Else
90                ParseCSVContents CSVContents, Stream, DQ, strDelimiter, Comment, IgnoreEmptyLines, _
                      IgnoreRepeated, SkipToRow, HeaderRowNum, NumRows, NumRowsFound, NumColsFound, NumFields, _
                      Ragged, Starts, Lengths, RowIndexes, ColIndexes, QuoteCounts, HeaderRow, EstNumChars
91                Stream.Close
92            End If
93        End If
          't1 = Timer 'Diagnostic timer (Experimental branch) - commented out

94        If NumCols = 0 Then
95            NumColsInReturn = NumColsFound - SkipToCol + 1
96            If NumColsInReturn <= 0 Then
97                Throw "SkipToCol (" & CStr(SkipToCol) & _
                      ") exceeds the number of columns in the file (" & CStr(NumColsFound) & ")"
98            End If
99        Else
100           NumColsInReturn = NumCols
101       End If
102       If NumRows = 0 Then
103           NumRowsInReturn = NumRowsFound
104       Else
105           NumRowsInReturn = NumRows
106       End If
              
107       AnyConversion = ShowNumbersAsNumbers Or ShowDatesAsDates Or _
              ShowBooleansAsBooleans Or ShowErrorsAsErrors Or TrimFields: _
          Settings.AnyConversion = AnyConversion: Settings.TrimFields = TrimFields: Settings.QuoteChar = DQ: _
          Settings.ConvertQuoted = ConvertQuoted: Settings.KeepQuotes = KeepQuotes: Settings.ShowNumbersAsNumbers = ShowNumbersAsNumbers: _
          Settings.SepStandard = SepStandard: Settings.DecimalSeparator = DecimalSeparator: _
          Settings.SysDecimalSeparator = SysDecimalSeparator: Settings.ShowDatesAsDates = ShowDatesAsDates: _
          Settings.ISO8601 = ISO8601: Settings.AcceptWithoutTimeZone = AcceptWithoutTimeZone: _
          Settings.AcceptWithTimeZone = AcceptWithTimeZone: Settings.DateOrder = DateOrder: _
          Settings.DateSeparator = DateSeparator: Settings.SysDateSeparator = SysDateSeparator: _
          Settings.AnySentinels = AnySentinels: Settings.MaxSentinelLength = MaxSentinelLength: _
          Settings.ShowMissingsAs = ShowMissingsAs: Settings.AscSeparator = AscSeparator: _
          Settings.TryNumberFirst = TryNumberFirst: Set Settings.Sentinels = Sentinels

108       Adj = m_LBound - 1
109       ReDim ReturnArray(1 + Adj To NumRowsInReturn + Adj, 1 + Adj To NumColsInReturn + Adj)
110       MSLIA = MaxStringLengthInArray()
111       ShowMissingsAsEmpty = IsEmpty(ShowMissingsAs)
              
112       For k = 1 To NumFields
113           i = RowIndexes(k)
114           j = ColIndexes(k) - SkipToCol + 1
115           If j >= 1 And j <= NumColsInReturn Then
116               If CallingFromWorksheet Then
117                   If Lengths(k) > MSLIA Then
                          Dim UnquotedLength As Long
118                       UnquotedLength = Len(Unquote(Mid$(CSVContents, Starts(k), Lengths(k)), DQ, 4, KeepQuotes))
119                       If UnquotedLength > MSLIA Then
120                           Err_StringTooLong = "The file has a field (row " & CStr(i + SkipToRow - 1) & _
                                  ", column " & CStr(j + SkipToCol - 1) & ") of length " & Format$(UnquotedLength, "###,###")
121                           If MSLIA >= 32767 Then
122                               Err_StringTooLong = Err_StringTooLong & ". Excel cells cannot contain strings longer than " & Format$(MSLIA, "####,####")
123                           Else 'Excel 2013 and earlier
124                               Err_StringTooLong = Err_StringTooLong & _
                                      ". An array containing a string longer than " & Format$(MSLIA, "###,###") & _
                                      " cannot be returned from VBA to an Excel worksheet"
125                           End If
126                           Throw Err_StringTooLong
127                       End If
128                   End If
129               End If
              
130               If ColByColFormatting Then
131                   ReturnArray(i + Adj, j + Adj) = Mid$(CSVContents, Starts(k), Lengths(k))
132               Else
133                   ReturnArray(i + Adj, j + Adj) = ConvertField(Mid$(CSVContents, Starts(k), Lengths(k)), _
                          Lengths(k), QuoteCounts(k), Settings)
134               End If
135           End If
136       Next k
          't2 = Timer 'Diagnostic timer (Experimental branch) - commented out

137       NumRowsPopulated = NumRowsFound
138       NumColsPopulated = NumColsFound - SkipToCol + 1
          
139       If NCols(ReturnArray) <> NumColsInReturn Then
140           Throw "Assertion failed"
141       End If
          
          'With ConvertTypes an array, the padding is done after the column-by-column conversion below, so that it isn't
          'converted itself.
142       If Ragged Then
143           If Not ShowMissingsAsEmpty And Not ColByColFormatting Then
144               For i = 1 + Adj To NumRowsInReturn + Adj
145                   For j = 1 + Adj To NumColsInReturn + Adj
146                       If IsEmpty(ReturnArray(i, j)) Then
147                           ReturnArray(i, j) = ShowMissingsAs
148                       End If
149                   Next j
150               Next i
151           End If
152           If Not IsEmpty(HeaderRow) Then
153               If NCols(HeaderRow) < NumColsInReturn + SkipToCol - 1 Then
154                   ReDim Preserve HeaderRow(1 To 1, 1 To NumColsInReturn + SkipToCol - 1)
155               End If
156           End If
157       End If

158       If Not Ragged Then
159           If Not ShowMissingsAsEmpty And Not ColByColFormatting Then
160               If NumColsInReturn > NumColsPopulated Then
161                   For i = 1 + Adj To NumRowsInReturn + Adj
162                       For j = NumColsPopulated + 1 + Adj To NumColsInReturn + Adj
163                           ReturnArray(i, j) = ShowMissingsAs
164                       Next j
165                   Next i
166               End If
167               If NumRowsInReturn > NumRowsPopulated Then
168                   For i = NumRowsPopulated + 1 + Adj To NumRowsInReturn + Adj
169                       For j = 1 + Adj To NumColsInReturn + Adj
170                           If IsEmpty(ReturnArray(i, j)) Then
171                               ReturnArray(i, j) = ShowMissingsAs
172                           End If
173                       Next j
174                   Next i
175               End If
176           End If
177       End If

178       If SkipToCol > 1 Then
179           If Not IsEmpty(HeaderRow) Then
                  Dim HeaderRowTruncated() As String
180               ReDim HeaderRowTruncated(1 To 1, 1 To NumColsInReturn)
181               For i = 1 To NumColsInReturn
182                   If i + SkipToCol - 1 <= NCols(HeaderRow) Then HeaderRowTruncated(1, i) = HeaderRow(1, i + SkipToCol - 1)
183               Next i
184               HeaderRow = HeaderRowTruncated
185           End If
186       End If
          
          'In this case no type conversion should be applied to the top row of the return (nor should
          'header fields matching MissingStrings become ShowMissingsAs). With ConvertTypes an array the
          'top row holds the raw fields, still quoted, so it is always replaced, and the column-by-column
          'conversion below skips it.
          'HeaderRow is Empty if the header row is beyond the end of the file: the top row is then padding, like the rest.
187       If HeaderRowNum = SkipToRow And Not IsEmpty(HeaderRow) Then
188           If AnyConversion Or AnySentinels Or ColByColFormatting Then
189               For i = 1 To MinLngs(NCols(HeaderRow), NumColsInReturn)
190                   ReturnArray(1 + Adj, i + Adj) = HeaderRow(1, i)
191               Next
192           End If
193       End If

194       If ColByColFormatting Then
              Dim CT As Variant
              Dim Field As String
              Dim NC As Long
              Dim NCH As Long
              Dim NR As Long
              Dim QC As Long
              Dim UnQuotedHeader As String
195           NR = NRows(ReturnArray)
196           NC = NCols(ReturnArray)
197           If IsEmpty(HeaderRow) Then
198               NCH = 0
199           Else
200               NCH = NCols(HeaderRow) 'possible that headers has fewer than expected columns if file is ragged
201           End If

202           For j = 1 To NC
203               If j <= NCH Then
204                   UnQuotedHeader = HeaderRow(1, j)
205               Else
206                   UnQuotedHeader = -1 'Guaranteed not to be a key of the Dictionary
207               End If
208               If CTDict.Exists(j + SkipToCol - 1) Then
209                   CT = CTDict.item(j + SkipToCol - 1)
210               ElseIf CTDict.Exists(UnQuotedHeader) Then
211                   CT = CTDict.item(UnQuotedHeader)
212               ElseIf CTDict.Exists(0) Then
213                   CT = CTDict.item(0)
214               Else
215                   CT = vbNullString
216               End If
                  
217               If VarType(CT) = vbBoolean Then CT = StandardiseCT(CT)
                  
218               ParseCTString CT, ShowNumbersAsNumbers, ShowDatesAsDates, ShowBooleansAsBooleans, _
                      ShowErrorsAsErrors, ConvertQuoted, KeepQuotes, TrimFields
                  
219               AnyConversion = ShowNumbersAsNumbers Or ShowDatesAsDates Or _
                      ShowBooleansAsBooleans Or ShowErrorsAsErrors
                      
220               Set Sentinels = New Scripting.Dictionary
                  
221               MakeSentinels Sentinels, ConvertQuoted, strDelimiter, MaxSentinelLength, AnySentinels, ShowBooleansAsBooleans, _
                      ShowErrorsAsErrors, ShowMissingsAs, TrueStrings, FalseStrings, MissingStrings: TryNumberFirst = ShowNumbersAsNumbers _
                      And (Not AnySentinels Or SentinelsAreNumericSafe(Sentinels, SepStandard, DecimalSeparator, AscSeparator, SysDecimalSeparator)): _
                  Settings.AnyConversion = AnyConversion: Settings.TrimFields = TrimFields: Settings.QuoteChar = DQ: _
                  Settings.ConvertQuoted = ConvertQuoted: Settings.KeepQuotes = KeepQuotes: Settings.ShowNumbersAsNumbers = ShowNumbersAsNumbers: _
                  Settings.SepStandard = SepStandard: Settings.DecimalSeparator = DecimalSeparator: _
                  Settings.SysDecimalSeparator = SysDecimalSeparator: Settings.ShowDatesAsDates = ShowDatesAsDates: _
                  Settings.ISO8601 = ISO8601: Settings.AcceptWithoutTimeZone = AcceptWithoutTimeZone: _
                  Settings.AcceptWithTimeZone = AcceptWithTimeZone: Settings.DateOrder = DateOrder: _
                  Settings.DateSeparator = DateSeparator: Settings.SysDateSeparator = SysDateSeparator: _
                  Settings.AnySentinels = AnySentinels: Settings.MaxSentinelLength = MaxSentinelLength: _
                  Settings.ShowMissingsAs = ShowMissingsAs: Settings.AscSeparator = AscSeparator: _
                  Settings.TryNumberFirst = TryNumberFirst: Set Settings.Sentinels = Sentinels

222               For i = IIf(HeaderRowNum = SkipToRow, 2, 1) To NR
223                   If Not IsEmpty(ReturnArray(i + Adj, j + Adj)) Then
224                       Field = CStr(ReturnArray(i + Adj, j + Adj))
225                       QC = CountQuotes(Field, DQ)
226                       ReturnArray(i + Adj, j + Adj) = ConvertField(Field, _
                              Len(ReturnArray(i + Adj, j + Adj)), QC, Settings)
227                   End If
228               Next i
229           Next j
              'The padding, deferred from above: the cells not populated from the file are still Empty.
230           If Not ShowMissingsAsEmpty Then
231               For i = 1 + Adj To NumRowsInReturn + Adj
232                   For j = 1 + Adj To NumColsInReturn + Adj
233                       If IsEmpty(ReturnArray(i, j)) Then ReturnArray(i, j) = ShowMissingsAs
234                   Next j
235               Next i
236           End If
237       End If

          'Debug.Print "CSVRead: Parse=" & Format$(t1 - T0, "0.000") & "s  Convert=" & Format$(t2 - t1, "0.000") & "s  Total=" & Format$(Timer - T0, "0.000") & "s" 'Diagnostic - commented out
238       CSVReadCore = ReturnArray

239       Exit Function

ErrHandler:
240       CSVReadCore = ReThrow("CSVRead", Err, m_ErrorStyle = es_ReturnString)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : InferSourceType
' Purpose    : Guess whether FileName is in fact a file, a URL or a string in CSV format
' -----------------------------------------------------------------------------------------------------------------------
Private Function InferSourceType(FileName As String) As enmSourceType

1         On Error GoTo ErrHandler
2         If InStr(FileName, vbLf) > 0 Then 'vbLf and vbCr are not permitted characters in file names or urls
3             InferSourceType = st_String
4         ElseIf InStr(FileName, vbCr) > 0 Then
5             InferSourceType = st_String
6         ElseIf Mid$(FileName, 2, 2) = ":\" Then
7             InferSourceType = st_File
8         ElseIf Left$(FileName, 2) = "\\" Then
9             InferSourceType = st_File
10        ElseIf LCase$(Left$(FileName, 8)) = "https://" Then 'A URL's scheme is case-insensitive
11            InferSourceType = st_URL
12        ElseIf LCase$(Left$(FileName, 7)) = "http://" Then
13            InferSourceType = st_URL
14        Else
              'Doesn't look like either file with path, url or string in CSV format
15            InferSourceType = st_String
16            If Len(FileName) < 1000 Then
17                If FileExists(FileName) Then 'file exists in current working directory
18                    InferSourceType = st_File
19                End If
20            End If
21        End If

22        Exit Function
ErrHandler:
23        ReThrow "InferSourceType", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : VersionLine
' Purpose    : What CSVRead() and CSVWrite() return when called with no arguments: which version this is and where
'              its documentation is. The C# add-in returns the same, with "(C# add-in)".
' -----------------------------------------------------------------------------------------------------------------------
Private Function VersionLine() As String
1         VersionLine = "CSVReadWrite " & m_Version & " (VBA module). Documentation: " & m_DocumentationURL
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : IsOmitted
' Purpose    : Whether an optional Variant argument was omitted. IsMissing alone is not enough: it is also True for an
'              empty array, such as Array(), which CSVWrite writes as "".
' -----------------------------------------------------------------------------------------------------------------------
Private Function IsOmitted(Arg As Variant) As Boolean
1         If IsMissing(Arg) Then IsOmitted = Not IsArray(Arg)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : IsWorksheetCall
' Author     : Philip Swannell
' Date       : 26-Jun-2024
' Purpose    : Is the running function being called from an Excel worksheet, compiles correctly on VBA hosted in Word,
'              Powerpoint etc.
' -----------------------------------------------------------------------------------------------------------------------
Private Function IsWorksheetCall() As Boolean
          Dim o As Object
1         If Application.Name = "Microsoft Excel" Then
2             Set o = Application
3             IsWorksheetCall = (TypeOf o.Caller Is Range)
4         End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ReadAllFromStream
' Purpose    : Read an entire Stream into a string. Replaces use of ADODB.ReadText(-1) since that has _very_ poor
'              performance for large files. The solution is to read the stream in chunks. See Microsoft Knowledge Base
'              280067 at https://mskb.pkisolutions.com/kb/280067. The article suggests a chunk size of 131072 (2^17),
'              but my tests (on a 134Mb file) suggested 32768 (2^15). A further optimisation is to know the number of
'              characters in the stream, to avoid string concatenation inside the loop, hence the EstNumChars argument.
'              The text is written into the caller's variable Contents rather than returned, since returning a string
'              copies it, and for a large file that's hundreds of megabytes.
' Parameters :
'  Stream     : An ADODB.Stream
'  Contents   : Set to the contents of the stream.
'  EstNumChars: An estimate of the number of characters in the stream. Performance is improved if this estimate is
'               accurate.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ReadAllFromStream(Stream As ADODB.Stream, ByRef Contents As String, Optional ByVal EstNumChars As Long)

          Const ChunkSize As Long = 32768
          Dim Chunk As String
          Dim i As Long

1         If EstNumChars <= 0 Then EstNumChars = 10000

2         On Error GoTo ErrHandler
3         Contents = String(EstNumChars, " ")
4         i = 1
5         Do While Not Stream.EOS
6             Chunk = Stream.ReadText(ChunkSize)
7             If i - 1 + Len(Chunk) > Len(Contents) Then
                  'Increase length of Contents by a factor (at least) 2
8                 Contents = Contents & String(i - 1 + Len(Chunk), " ")
9             End If

10            Mid$(Contents, i, Len(Chunk)) = Chunk
11            i = i + Len(Chunk)
12        Loop

13        If (i - 1) < Len(Contents) Then
14            Contents = Left$(Contents, i - 1)
15        End If

16        Exit Sub
ErrHandler:
17        ReThrow "ReadAllFromStream", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseEncoding
' Purpose    : Set by-ref arguments
' Parameters :
'  FileName:
'  Encoding: Optional argument passed in to CSVRead. If not passed, we delegate to DetectEncoding.
'            NB the encoding argument (which may be user input) is "standardised" by this method to one of
'            "ASCII", "ANSI", "UTF-8", "UTF-16"
'  CharSet : Set by reference.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ParseEncoding(FileName As String, ByRef Encoding As Variant, ByRef CharSet As String)
          
          Const Err_Encoding As String = "Encoding argument can usually be omitted, but otherwise Encoding must be " & _
              "either ""ASCII"", ""ANSI"", ""UTF-8"", ""UTF-16"", ""UTF-8NOBOM"" or ""UTF-16NOBOM"""
          
1         On Error GoTo ErrHandler
2         If IsEmpty(Encoding) Or IsMissing(Encoding) Then
3             Encoding = DetectEncoding(FileName)
4         End If
              
5         If VarType(Encoding) = vbString Then
6             Select Case UCase$(Replace$(Replace$(Encoding, "-", vbNullString), " ", vbNullString))
                  Case "ASCII"
7                     Encoding = "ASCII"
8                     CharSet = "us-ascii"
9                 Case "ANSI"
                      '"ANSI" means the Windows ANSI code page, as CSVWrite writes it (and as Notepad and Excel's CSV
                      'export mean by it): Windows-1252 on Western-locale PCs. See
                      'https://stackoverflow.com/questions/701882/what-is-ansi-format
10                    Encoding = "ANSI"
11                    CharSet = AnsiCharSet()
12                Case "UTF8", "UTF8NOBOM"
13                    Encoding = "UTF-8"
14                    CharSet = "utf-8"
15                Case "UTF16", "UTF16NOBOM"
16                    Encoding = "UTF-16"
17                    CharSet = "utf-16"
18                Case Else
19                    Throw Err_Encoding
20            End Select
21        Else
22            Throw Err_Encoding
23        End If

24        Exit Sub
ErrHandler:
25        ReThrow "ParseEncoding", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : IsCTValid
' Purpose    : Is a "Convert Types string" (which can in fact be either a string or a Boolean) valid?
' -----------------------------------------------------------------------------------------------------------------------
Private Function IsCTValid(CT As Variant) As Boolean

          Static rx As VBScript_RegExp_55.RegExp

1         On Error GoTo ErrHandler
2         If rx Is Nothing Then
3             Set rx = New RegExp
4             With rx
5                 .IgnoreCase = True
6                 .Pattern = "^[NDBETQK]*$"
7                 .Global = False        'Find first match only
8             End With
9         End If

10        If VarType(CT) = vbBoolean Then
11            IsCTValid = True
12        ElseIf VarType(CT) = vbString Then
13            IsCTValid = rx.Test(CT)
14        Else
15            IsCTValid = False
16        End If

17        Exit Function
ErrHandler:
18        ReThrow "IsCTValid", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CTsEqual
' Purpose    : Test if two CT strings (strings to define type conversion) are equal, i.e. will have the same effect
' -----------------------------------------------------------------------------------------------------------------------
Private Function CTsEqual(CT1 As Variant, CT2 As Variant) As Boolean
1         On Error GoTo ErrHandler
2         If VarType(CT1) = VarType(CT2) Then
3             If CT1 = CT2 Then
4                 CTsEqual = True
5                 Exit Function
6             End If
7         End If
8         CTsEqual = StandardiseCT(CT1) = StandardiseCT(CT2)
9         Exit Function
ErrHandler:
10        ReThrow "CTsEqual", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : StandardiseCT
' Purpose    : Put a CT string into standard form so that two such can be compared.
' -----------------------------------------------------------------------------------------------------------------------
Private Function StandardiseCT(CT As Variant) As String
1         On Error GoTo ErrHandler
2         If VarType(CT) = vbBoolean Then
3             If CT Then
4                 StandardiseCT = "BDN"
5             Else
6                 StandardiseCT = vbNullString
7             End If
8             Exit Function
9         ElseIf VarType(CT) = vbString Then
10            StandardiseCT = IIf(InStr(1, CT, "B", vbTextCompare), "B", vbNullString) & _
                  IIf(InStr(1, CT, "D", vbTextCompare), "D", vbNullString) & _
                  IIf(InStr(1, CT, "E", vbTextCompare), "E", vbNullString) & _
                  IIf(InStr(1, CT, "N", vbTextCompare), "N", vbNullString) & _
                  IIf(InStr(1, CT, "Q", vbTextCompare), "Q", vbNullString) & _
                  IIf(InStr(1, CT, "T", vbTextCompare), "T", vbNullString) & _
                  IIf(InStr(1, CT, "K", vbTextCompare), "K", vbNullString)
11        End If
12        Exit Function
ErrHandler:
13        ReThrow "StandardiseCT", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseConvertTypes
' Purpose    : There is flexibility in how the ConvertTypes argument is provided to CSVRead:
'              a) As a string or Boolean for the same type conversion rules for every field in the file; or
'              b) An array to define different type conversion rules by column, in which case ConvertTypes can be passed
'                 as a two-column or two-row array (convenient from Excel) or as an array of two-element arrays
'                 (convenient from VBA).
'              If an array, then the left col(or top row or first element) can contain either column numbers or strings
'              that match the elements of the SkipToRow row of the file
'
' Parameters :
'  ConvertTypes          :
'  ShowNumbersAsNumbers  : Set only if ConvertTypes is not an array
'  ShowDatesAsDates      : Set only if ConvertTypes is not an array
'  ShowBooleansAsBooleans: Set only if ConvertTypes is not an array
'  ShowErrorsAsErrors    : Set only if ConvertTypes is not an array
'  ConvertQuoted         : Set only if ConvertTypes is not an array
'  KeepQuotes            : Set only if ConvertTypes is not an array
'  TrimFields            : Set only if ConvertTypes is not an array
'  ColByColFormatting    : Set to True if ConvertTypes is an array
'  HeaderRowNum          : As passed to CSVRead, used to throw an error if HeaderRowNum has not been specified when
'                          it needs to have been.
'  CTDict                : Set to a dictionary keyed on the elements of the left column (or top row) of ConvertTypes,
'                          each element containing the corresponding right (or bottom) element.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ParseConvertTypes(ByVal ConvertTypes As Variant, ByRef ShowNumbersAsNumbers As Boolean, _
          ByRef ShowDatesAsDates As Boolean, ByRef ShowBooleansAsBooleans As Boolean, _
          ByRef ShowErrorsAsErrors As Boolean, ByRef ConvertQuoted As Boolean, ByRef KeepQuotes As Boolean, ByRef TrimFields As Boolean, _
          ByRef ColByColFormatting As Boolean, HeaderRowNum As Long, ByRef CTDict As Scripting.Dictionary)
          
          Const Err_2D As String = "If ConvertTypes is given as a two dimensional array then the " & _
              " lower bounds in each dimension must be 1"
          Const Err_Ambiguous As String = "ConvertTypes is ambiguous, it can be interpreted as two rows, or as two columns"
          Const Err_BadColumnIdentifier As String = "Column identifiers in the left column (or top row) of " & _
              "ConvertTypes must be strings or non-negative whole numbers"
          Const Err_BadCT As String = "Type Conversion given in bottom row (or right column) of ConvertTypes must be " & _
              "Booleans or strings containing letters NDBETQK"
          Const Err_ConvertTypes As String = "ConvertTypes must be a Boolean, a string with allowed letters ""NDBETQK"" or an array"
          Const Err_HeaderRowNum As String = "ConvertTypes specifies columns by their header (instead of by number), " & _
              "but HeaderRowNum has not been specified"
          
          Dim ColIdentifier As Variant
          Dim CT As Variant
          Dim i As Long
          Dim LCN As Long 'Left column number
          Dim NC As Long 'Number of columns
          Dim ND As Long 'Number of dimensions
          Dim NR As Long 'Number of rows
          Dim RCN As Long 'Right Column Number
          Dim Transposed As Boolean
          
1         On Error GoTo ErrHandler
2         If VarType(ConvertTypes) = vbBoolean Then ConvertTypes = StandardiseCT(ConvertTypes)

3         If VarType(ConvertTypes) = vbString Or IsEmpty(ConvertTypes) Then
4             ParseCTString CStr(ConvertTypes), ShowNumbersAsNumbers, ShowDatesAsDates, ShowBooleansAsBooleans, _
                  ShowErrorsAsErrors, ConvertQuoted, KeepQuotes, TrimFields
5             ColByColFormatting = False
6             Exit Sub
7         End If

8         If (TypeOf ConvertTypes Is Range) Then ConvertTypes = ConvertTypes.Value2
9         ND = NumDimensions(ConvertTypes)
10        If ND = 1 Then
11            ConvertTypes = OneDArrayToTwoDArray(ConvertTypes)
12        ElseIf ND = 2 Then
13            If LBound(ConvertTypes, 1) <> 1 Or LBound(ConvertTypes, 2) <> 1 Then
14                Throw Err_2D
15            End If
16        End If

17        NR = NRows(ConvertTypes)
18        NC = NCols(ConvertTypes)
19        If NR = 2 And NC = 2 Then
              'Tricky - have we been given two rows or two columns?
20            If Not IsCTValid(ConvertTypes(2, 2)) Then Throw Err_ConvertTypes
21            If IsCTValid(ConvertTypes(1, 2)) And IsCTValid(ConvertTypes(2, 1)) Then
22                If StandardiseCT(ConvertTypes(1, 2)) <> StandardiseCT(ConvertTypes(2, 1)) Then
23                    Throw Err_Ambiguous
24                End If
25            End If
26            If IsCTValid(ConvertTypes(2, 1)) Then
27                ConvertTypes = Transpose(ConvertTypes)
28                Transposed = True
29            End If
30        ElseIf NR = 2 Then
31            ConvertTypes = Transpose(ConvertTypes)
32            Transposed = True
33            NR = NC
34        ElseIf NC <> 2 Then
35            Throw Err_ConvertTypes
36        End If
37        LCN = LBound(ConvertTypes, 2)
38        RCN = LCN + 1
39        For i = LBound(ConvertTypes, 1) To UBound(ConvertTypes, 1)
40            ColIdentifier = ConvertTypes(i, LCN)
41            CT = ConvertTypes(i, RCN)
42            If IsNumber(ColIdentifier) Then
43                If ColIdentifier <> CLng(ColIdentifier) Then
44                    Throw Err_BadColumnIdentifier & _
                          " but ConvertTypes(" & IIf(Transposed, "1," & CStr(i), CStr(i) & ",1") & _
                          ") is " & CStr(ColIdentifier)
45                ElseIf ColIdentifier < 0 Then
46                    Throw Err_BadColumnIdentifier & " but ConvertTypes(" & _
                          IIf(Transposed, "1," & CStr(i), CStr(i) & ",1") & ") is " & CStr(ColIdentifier)
47                End If
48            ElseIf VarType(ColIdentifier) <> vbString Then
49                Throw Err_BadColumnIdentifier & " but ConvertTypes(" & IIf(Transposed, "1," & CStr(i), CStr(i) & ",1") & _
                      ") is of type " & TypeName(ColIdentifier)
50            End If
51            If Not IsCTValid(CT) Then
52                If VarType(CT) = vbString Then
53                    Throw Err_BadCT & " but ConvertTypes(" & IIf(Transposed, "2," & CStr(i), CStr(i) & ",2") & _
                          ") is string """ & CStr(CT) & """"
54                Else
55                    Throw Err_BadCT & " but ConvertTypes(" & IIf(Transposed, "2," & CStr(i), CStr(i) & ",2") & _
                          ") is of type " & TypeName(CT)
56                End If
57            End If
58            If CTDict.Exists(ColIdentifier) Then
59                If Not CTsEqual(CTDict.item(ColIdentifier), CT) Then
60                    Throw "ConvertTypes is contradictory. Column " & CStr(ColIdentifier) & _
                          " is specified to be converted using two different conversion rules: " & CStr(CT) & _
                          " and " & CStr(CTDict.item(ColIdentifier))
61                End If
62            Else
63                CT = StandardiseCT(CT)
                  'Need this line to ensure that we parse the DateFormat provided when doing Col-by-col type conversion
64                If InStr(CT, "D") > 0 Then ShowDatesAsDates = True
                  'And these so that TrueStrings and FalseStrings are allowed (and checked) when any column converts
                  'Booleans, and the Excel errors' strings are checked against MissingStrings when any converts errors.
65                If InStr(CT, "B") > 0 Then ShowBooleansAsBooleans = True
66                If InStr(CT, "E") > 0 Then ShowErrorsAsErrors = True
67                If VarType(ColIdentifier) = vbString Then
68                    If HeaderRowNum = 0 Then
69                        Throw Err_HeaderRowNum
70                    End If
71                End If
72                CTDict.Add ColIdentifier, CT
73            End If
74        Next i
75        ColByColFormatting = True
76        Exit Sub
ErrHandler:
77        ReThrow "ParseConvertTypes", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseCTString
' Purpose    : Parse the input ConvertTypes to set seven Boolean flags which are passed by reference.
' Parameters :
'  ConvertTypes          : The argument to CSVRead
'  ShowNumbersAsNumbers  : Should fields in the file that look like numbers be returned as Numbers? (Doubles)
'  ShowDatesAsDates      : Should fields in the file that look like dates with the specified DateFormat be returned as
'                          Dates?
'  ShowBooleansAsBooleans: Should fields in the file that match one of the TrueStrings or FalseStrings be returned as
'                          Booleans?
'  ShowErrorsAsErrors    : Should fields in the file that look like Excel errors (#N/A #REF! etc) be returned as errors?
'  ConvertQuoted         : Should the four conversion rules above apply even to quoted fields?
'  KeepQuotes            : Should quotes be kept? If True then quotes fields are returned to Excel with their leading and trailing quotes..
'  TrimFields            : Should leading and trailing spaces be trimmed from fields?
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ParseCTString(ByVal ConvertTypes As String, ByRef ShowNumbersAsNumbers As Boolean, _
          ByRef ShowDatesAsDates As Boolean, ByRef ShowBooleansAsBooleans As Boolean, _
          ByRef ShowErrorsAsErrors As Boolean, ByRef ConvertQuoted As Boolean, ByRef KeepQuotes As Boolean, ByRef TrimFields As Boolean)

          Const Err_ConvertTypes As String = "ConvertTypes must be Boolean or string with allowed letters NDBETQK. " & _
              """N"" show numbers as numbers, ""D"" show dates as dates, ""B"" show Booleans " & _
              "as Booleans, ""E"" show Excel errors as errors, ""T"" to trim leading and trailing " & _
              "spaces from fields, ""Q"" rules NDBE apply even to quoted fields, ""K"" keep quotes on quoted fields, TRUE = ""NDB"" " & _
              "(convert unquoted numbers, dates and Booleans), FALSE = no conversion"
          Const Err_Quoted As String = "ConvertTypes is incorrect, ""Q"" indicates that conversion should apply even to " & _
              "quoted fields, but none of ""N"", ""D"", ""B"" or ""E"" are present to indicate which type conversion to apply"
          Const Err_KQ As String = "ConvertTypes is incorrect, since it contains both ""Q"" and ""K"" which specify incompatible treatment of quoted fields"
          Dim i As Long

1         On Error GoTo ErrHandler

2         ShowNumbersAsNumbers = False
3         ShowDatesAsDates = False
4         ShowBooleansAsBooleans = False
5         ShowErrorsAsErrors = False
6         ConvertQuoted = False
7         KeepQuotes = False
8         TrimFields = False
9         For i = 1 To Len(ConvertTypes)
              'Adding another letter? Also change methods IsCTValid and StandardiseCT.
10            Select Case UCase$(Mid$(ConvertTypes, i, 1))
                  Case "N"
11                    ShowNumbersAsNumbers = True
12                Case "D"
13                    ShowDatesAsDates = True
14                Case "B"
15                    ShowBooleansAsBooleans = True
16                Case "E"
17                    ShowErrorsAsErrors = True
18                Case "Q"
19                    ConvertQuoted = True
20                Case "T"
21                    TrimFields = True
22                Case "K"
23                    KeepQuotes = True
24                Case Else
25                    Throw Err_ConvertTypes & " Found unrecognised character '" _
                          & Mid$(ConvertTypes, i, 1) & "'"
26            End Select
27        Next i
          
28        If ConvertQuoted And KeepQuotes Then
29            Throw Err_KQ
30        End If
          
31        If ConvertQuoted And Not (ShowNumbersAsNumbers Or ShowDatesAsDates Or _
              ShowBooleansAsBooleans Or ShowErrorsAsErrors) Then
32            Throw Err_Quoted
33        End If

34        Exit Sub
ErrHandler:
35        ReThrow "ParseCTString", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Min4
' Purpose    : Returns the minimum of four inputs and an indicator of which of the four was the minimum
' -----------------------------------------------------------------------------------------------------------------------
Private Function Min4(N1 As Long, N2 As Long, N3 As Long, _
          N4 As Long, ByRef Which As Long) As Long

1         If N1 < N2 Then
2             Min4 = N1
3             Which = 1
4         Else
5             Min4 = N2
6             Which = 2
7         End If

8         If N3 < Min4 Then
9             Min4 = N3
10            Which = 3
11        End If

12        If N4 < Min4 Then
13            Min4 = N4
14            Which = 4
15        End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : DetectEncoding
' Purpose    : Attempt to detect the file's encoding by looking for a byte order mark
' -----------------------------------------------------------------------------------------------------------------------
Private Function DetectEncoding(FilePath As String)

          Dim intAsc1Chr As Long
          Dim intAsc2Chr As Long
          Dim intAsc3Chr As Long
          Dim t As Scripting.TextStream

1         On Error GoTo ErrHandler
          
2         If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
          
3         Set t = m_FSO.OpenTextFile(FilePath, 1, False, 0)
4         If t.AtEndOfStream Then
5             DetectEncoding = "ANSI"
6             GoTo EarlyExit
7         End If
          
8         intAsc1Chr = Asc(t.Read(1))
9         If t.AtEndOfStream Then
10            DetectEncoding = "ANSI"
11            GoTo EarlyExit
12        End If
          
13        intAsc2Chr = Asc(t.Read(1))
14        If (intAsc1Chr = 255) And (intAsc2Chr = 254) Then
              'File is probably encoded UTF-16 LE BOM (little endian, with Byte Order Mark)
15            DetectEncoding = "UTF-16"
16        ElseIf (intAsc1Chr = 254) And (intAsc2Chr = 255) Then
              'File is probably encoded UTF-16 BE BOM (big endian, with Byte Order Mark)
17            DetectEncoding = "UTF-16"
18        Else
19            If t.AtEndOfStream Then
20                DetectEncoding = "ANSI"
21                GoTo EarlyExit
22            End If
23            intAsc3Chr = Asc(t.Read(1))
24            If (intAsc1Chr = 239) And (intAsc2Chr = 187) And (intAsc3Chr = 191) Then
                  'File is probably encoded UTF-8 with BOM
25                DetectEncoding = "UTF-8"
26            Else
                  'We don't know, assume ANSI but that may be incorrect.
27                DetectEncoding = "ANSI"
28            End If
29        End If

EarlyExit:
30        t.Close: Set t = Nothing
31        Exit Function

ErrHandler:
32        If Not t Is Nothing Then t.Close
33        ReThrow "DetectEncoding", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : EstimateNumChars
' Purpose    : Estimate the number of characters in a file. For Ansii files and UTF files with BOM and containing only
'              ansi characters the estimate will be exact, otherwise when UTF files contain high codepoint characters
'              the return will be an overestimate
' -----------------------------------------------------------------------------------------------------------------------
Private Function EstimateNumChars(FileSize As Long, Encoding As String)
1         Select Case Encoding
              Case "ANSI", "ASCII"
                  'will be exact
2                 EstimateNumChars = FileSize
3             Case "UTF-16"
                  'Will be exact if the file has a BOM (2 bytes) and contains only
                  'ansi characters (2 bytes each). When file contains non-ansi characters
                  'this will overestimate the character count.
4                 EstimateNumChars = (FileSize - 2) / 2
5             Case "UTF-8"
                  'Will be exact if the file has a BOM (3 bytes) and contains only ansi characters (1 byte each).
6                 EstimateNumChars = (FileSize - 3)
7             Case Else
8                 Throw "Unrecognised encoding '" & Encoding & "'"
9         End Select

End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AmendDelimiterIfFirstFieldIsDateTime
' Purpose    : Subroutine of InferDelimiter. When the first field in a file is a date-with-time this method allows us to
'              avoid interpreting the colons inside that first field as the file delimiter.
' Parameters :
'  FirstChunk: Beginning part of the file.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub AmendDelimiterIfFirstFieldIsDateTime(FirstChunk As String, ByRef Delimiter As String)

          Dim Converted As Boolean
          Dim DateOrder As Long
          Dim DateSeparator As Variant
          Dim DelimAt As Long
          Dim DtOut As Date
          Dim FirstField As String
          Dim SysDateSeparator As String
          Dim TrialDelim As Variant
          
1         On Error GoTo ErrHandler
2         For Each TrialDelim In Array(",", vbTab, "|", ";", vbCr, vbLf)
3             DelimAt = InStr(FirstChunk, CStr(TrialDelim))
4             If DelimAt > 0 Then
5                 FirstField = Left$(FirstChunk, DelimAt - 1)
6                 If InStr(FirstField, "-") > 0 Or InStr(FirstField, "/") > 0 Or InStr(FirstField, " ") > 0 Then

7                     SysDateSeparator = SystemDateSeparator()

8                     For Each DateSeparator In Array("/", "-", " ")
9                         For DateOrder = 0 To 2
10                            Converted = False
11                            CastToDate FirstField, DtOut, DateOrder, CStr(DateSeparator), SysDateSeparator, Converted
12                            If Not Converted Then
13                                CastISO8601 FirstField, DtOut, Converted, True, True
14                            End If
15                            If Converted Then
16                                Select Case TrialDelim
                                      Case vbCr, vbLf
17                                        Delimiter = ","
18                                    Case Else
19                                        Delimiter = TrialDelim
20                                End Select
21                                Exit Sub
22                            End If
23                        Next DateOrder
24                    Next
25                End If
26            End If
27        Next TrialDelim
          
28        Exit Sub
ErrHandler:
29        ReThrow "AmendDelimiterIfFirstFieldIsDateTime", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : InferDelimiter
' Purpose    : Infer the delimiter in a file by looking for first occurrence outside quoted regions of comma, tab,
'              semi-colon, colon or pipe (|). Only look in the first 10,000 characters, Would prefer to look at the first
'              10 lines, but that presents a problem for files with Mac line endings as T.ReadLine doesn't work for them.
'              But see also sub-routine AmendDelimiterIfFirstFieldIsDateTime.
' -----------------------------------------------------------------------------------------------------------------------
Private Function InferDelimiter(st As enmSourceType, FileNameOrContents As String, _
          DecimalSeparator As String, CharSet As String) As String
          
          Const CHUNK_SIZE As Long = 1000
          Const Err_SourceType As String = "Cannot infer delimiter directly from URL"
          Const MAX_CHUNKS As Long = 10
          Dim Contents As String
          Dim EvenQuotes As Boolean
          Dim f As Scripting.File
          Dim i As Long
          Dim j As Long
          Dim MaxChars As Long
          Dim Stream As ADODB.Stream
          Const Err_FileEmpty As String = "File is empty"

1         On Error GoTo ErrHandler

2         EvenQuotes = True
3         If st = st_File Then

4             Set Stream = New ADODB.Stream
5             Stream.CharSet = CharSet
6             Stream.Open
7             Stream.LoadFromFile FileNameOrContents
8             If Stream.EOS Then Throw Err_FileEmpty

9             Do While Not Stream.EOS And j <= MAX_CHUNKS
10                j = j + 1
11                Contents = Stream.ReadText(CHUNK_SIZE)
12                For i = 1 To Len(Contents)
13                    Select Case Mid$(Contents, i, 1)
                          Case DQ
14                            EvenQuotes = Not EvenQuotes
15                        Case ",", vbTab, "|", ";", ":"
16                            If EvenQuotes Then
17                                If Mid$(Contents, i, 1) <> DecimalSeparator Then
18                                    InferDelimiter = Mid$(Contents, i, 1)
19                                    If InferDelimiter = ":" Then
20                                        If j = 1 Then
21                                            AmendDelimiterIfFirstFieldIsDateTime Contents, InferDelimiter
22                                        End If
23                                    End If
24                                    Stream.Close: Set Stream = Nothing: Set f = Nothing
25                                    Exit Function
26                                End If
27                            End If
28                    End Select
29                Next i
30            Loop
31            Stream.Close: Set Stream = Nothing: Set f = Nothing
32        ElseIf st = st_String Then
33            Contents = FileNameOrContents
34            MaxChars = MAX_CHUNKS * CHUNK_SIZE
35            If MaxChars > Len(Contents) Then MaxChars = Len(Contents)

36            For i = 1 To MaxChars
37                Select Case Mid$(Contents, i, 1)
                      Case DQ
38                        EvenQuotes = Not EvenQuotes
39                    Case ",", vbTab, "|", ";", ":"
40                        If EvenQuotes Then
41                            If Mid$(Contents, i, 1) <> DecimalSeparator Then
42                                InferDelimiter = Mid$(Contents, i, 1)
43                                If InferDelimiter = ":" Then
44                                    If i < 100 Then
45                                        AmendDelimiterIfFirstFieldIsDateTime Contents, InferDelimiter
46                                    End If
47                                End If
48                                Exit Function
49                            End If
50                        End If
51                End Select
52            Next i
53        Else
54            Throw Err_SourceType
55        End If

          'No commonly-used delimiter found in the file outside quoted regions
          'and in the first MAX_CHUNKS * CHUNK_SIZE characters. Assume comma
          'unless that's the decimal separator.
          
56        If DecimalSeparator = "," Then
57            InferDelimiter = ";"
58        Else
59            InferDelimiter = ","
60        End If

61        Exit Function
ErrHandler:
62        If Not Stream Is Nothing Then
63            Stream.Close
64            Set Stream = Nothing: Set f = Nothing
65        End If
66        ReThrow "InferDelimiter", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseDateFormat
' Purpose    : Populate DateOrder and DateSeparator by parsing DateFormat.
' Parameters :
'  DateFormat   : String such as "D/M/Y" or "Y-M-D" or "M D Y"
'  DateOrder    : ByRef argument is set to DateFormat using same convention as Application.International(xlDateOrder)
'                 (0 = MDY, 1 = DMY, 2 = YMD)
'  DateSeparator: ByRef argument is set to the DateSeparator, typically "-" or "/", but can also be space character.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ParseDateFormat(ByVal DateFormat As String, ByRef DateOrder As Long, ByRef DateSeparator As String, _
          ByRef ISO8601 As Boolean, ByRef AcceptWithoutTimeZone As Boolean, ByRef AcceptWithTimeZone As Boolean)

          Dim Err_DateFormat As String

1         On Error GoTo ErrHandler
          
2         If UCase$(DateFormat) = "ISO" Then
3             ISO8601 = True
4             AcceptWithoutTimeZone = True
5             AcceptWithTimeZone = False
6             Exit Sub
7         ElseIf UCase$(DateFormat) = "ISOZ" Then
8             ISO8601 = True
9             AcceptWithoutTimeZone = False
10            AcceptWithTimeZone = True
11            Exit Sub
12        End If
          
13        ISO8601 = False
          
14        Err_DateFormat = "DateFormat not valid should be one of 'ISO', 'ISOZ', 'M-D-Y', 'D-M-Y', 'Y-M-D', " & _
              "'M/D/Y', 'D/M/Y', 'Y/M/D', 'M D Y', 'D M Y' or 'Y M D'" & ". Omit to use the default date format of 'Y-M-D'"
              
15        DateFormat = UCase$(DateFormat)
          'Replace repeated D's with a single D, etc since CastToDate only needs
          'to know the order in which the three parts of the date appear.
16        If Len(DateFormat) > 5 Then
17            ReplaceRepeats DateFormat, "D"
18            ReplaceRepeats DateFormat, "M"
19            ReplaceRepeats DateFormat, "Y"
20        End If
             
21        If Len(DateFormat) = 0 Then 'use "Y-M-D"
22            DateOrder = 2
23            DateSeparator = "-"
24        ElseIf Len(DateFormat) <> 5 Then
25            Throw Err_DateFormat
26        ElseIf Mid$(DateFormat, 2, 1) <> Mid$(DateFormat, 4, 1) Then
27            Throw Err_DateFormat
28        Else
29            DateSeparator = Mid$(DateFormat, 2, 1)
30            If DateSeparator <> "/" And DateSeparator <> "-" And DateSeparator <> " " Then Throw Err_DateFormat
31            Select Case UCase$(Left$(DateFormat, 1) & Mid$(DateFormat, 3, 1) & Right$(DateFormat, 1))
                  Case "MDY"
32                    DateOrder = 0
33                Case "DMY"
34                    DateOrder = 1
35                Case "YMD"
36                    DateOrder = 2
37                Case Else
38                    Throw Err_DateFormat
39            End Select
40        End If

41        Exit Sub
ErrHandler:
42        ReThrow "ParseDateFormat", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ReplaceRepeats
' Purpose    : Replace repeated instances of a character in a string with a single instance.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ReplaceRepeats(ByRef TheString As String, TheChar As String)
          Dim ChCh As String
1         ChCh = TheChar & TheChar
2         Do While InStr(TheString, ChCh) > 0
3             TheString = Replace$(TheString, ChCh, TheChar)
4         Loop
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseCSVContents
' Purpose    : Parse the contents of a CSV file. Sets Buffer, together with arrays which assist splitting Buffer into a
'              two-dimensional array.
' Parameters :
'  Buffer          : The contents of the CSV file, if Stream is Nothing. Otherwise set (from Stream) to what is read.
'                    Passed ByRef, and never copied, since for a large file it's hundreds of megabytes. A line ending
'                    is appended if the contents don't end with one.
'  Stream          : Nothing, or an ADODB.Stream from which to read the contents.
'  QuoteChar       : The quote character, usually ascii 34 ("), which allow fields to contain characters that would
'                    otherwise be significant to parsing, such as delimiters or new line characters.
'  Delimiter       : The string that separates fields within each line. Typically a single character, but needn't be.
'  Comment         : Lines in the file that start with these characters will be ignored, handled by method SkipLines.
'  SkipToRow       : Rows in the file prior to SkipToRow are ignored.
'  IgnoreEmptyLines: If True, lines in the file with no characters will be ignored, handled by method SkipLines.
'  IgnoreRepeated  : If True then parsing ignores delimiters at the start of lines, consecutive delimiters and delimiters
'                    at the end of lines.
'  SkipToRow       : The first line of the file to appear in the return from CSVRead. However, we need to parse earlier
'                    lines to identify where SkipToRow starts in the file - see variable HaveReachedSkipToRow.
'  HeaderRowNum    : The row number of the headers in the file, must be less than or equal to SkipToRow.
'  NumRows         : The number of rows to parse. 0 for all rows from SkipToRow to the end of the file.
'  NumRowsFound    : Set to the number of rows in the file that are on or after SkipToRow.
'  NumColsFound    : Set to the number of columns in the file, i.e. the maximum number of fields in any single line.
'  NumFields       : Set to the number of fields in the file that are on or after SkipToRow.  May be less than
'                    NumRowsFound times NumColsFound if not all lines have the same number of fields.
'  Ragged          : Set to True if not all rows of the file have the same number of fields.
'  Starts          : Set to an array of size at least NumFields. Element k gives the point in Buffer at which the
'                    kth field starts.
'  Lengths         : Set to an array of size at least NumFields. Element k gives the length of the kth field.
'  RowIndexes      : Set to an array of size at least NumFields. Element k gives the row at which the kth field should
'                    appear in the return from CSVRead.
'  ColIndexes      : Set to an array of size at least NumFields. Element k gives the column at which the kth field would
'                    appear in the return from CSVRead under the assumption that argument SkipToCol is 1.
'  QuoteCounts     : Set to an array of size at least NumFields. Element k gives the number of QuoteChars that appear in
'                    the kth field.
'  HeaderRow       : Set equal to the contents of the header row in the file, no type conversion, but quoted fields are
'                    unquoted and leading and trailing spaces are removed.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ParseCSVContents(ByRef Buffer As String, ByVal Stream As Object, QuoteChar As String, _
          Delimiter As String, Comment As String, IgnoreEmptyLines As Boolean, _
          IgnoreRepeated As Boolean, SkipToRow As Long, HeaderRowNum As Long, NumRows As Long, _
          ByRef NumRowsFound As Long, ByRef NumColsFound As Long, ByRef NumFields As Long, ByRef Ragged As Boolean, _
          ByRef Starts() As Long, ByRef Lengths() As Long, ByRef RowIndexes() As Long, ByRef ColIndexes() As Long, _
          ByRef QuoteCounts() As Long, ByRef HeaderRow As Variant, EstNumChars As Long)

          Const Err_Delimiter As String = "Delimiter must not be the null string"
          Dim BufferUpdatedTo As Long
          Dim ColNum As Long
          Dim DoSkipping As Boolean
          Dim DroppedField As Boolean
          Dim EstColsPerRow As Long
          Dim EstFieldCount As Long
          Dim EstRows As Long
          Dim EvenQuotes As Boolean
          Dim FirstLineEnd As Long
          Dim HaveReachedSkipToRow As Boolean
          Dim i As Long 'Index to read from Buffer
          Dim InitialSize As Long
          Dim j As Long 'Index to write to Starts, Lengths, RowIndexes and ColIndexes
          Dim LComment As Long
          Dim LDlm As Long
          Dim NumRowsInFile As Long
          Dim OrigLen As Long
          Dim PosCR As Long
          Dim PosDL As Long
          Dim PosLF As Long
          Dim PosQC As Long
          Dim QuoteArray() As String
          Dim quoteCount As Long
          Dim RowNum As Long
          Dim SearchFor() As String
          Dim Streaming As Boolean
          Dim Tmp As Long
          Dim TotalCharsForEstimate As Long
          Dim Which As Long

1         On Error GoTo ErrHandler
2         HeaderRow = Empty

3         If Stream Is Nothing Then
              'Buffer already holds the contents
4             Streaming = False
5         Else
6             If NumRows = 0 Then
7                 ReadAllFromStream Stream, Buffer
8                 Streaming = False
9             Else
10                GetMoreFromStream Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo
11                Streaming = True
12            End If
13        End If

14        LComment = Len(Comment)
15        If LComment > 0 Or IgnoreEmptyLines Then
16            DoSkipping = True
17        End If

18        If Streaming Then
19            ReDim SearchFor(1 To 4)
20            SearchFor(1) = Delimiter
21            SearchFor(2) = vbLf
22            SearchFor(3) = vbCr
23            SearchFor(4) = QuoteChar
24            ReDim QuoteArray(1 To 1)
25            QuoteArray(1) = QuoteChar
26        End If

          ' Estimate how many fields we'll actually collect, to reduce the number of ReDim Preserve
          ' reallocations in the loop below - only an estimate (a poor one just costs a few extra
          ' doublings, not correctness): count delimiters in the first line for columns-per-row, and
          ' use NumRows directly for rows when the caller only wants a bounded read (e.g. NumRows:=1
          ' to read just a header line) - critical so a small, bounded read never over-allocates on a
          ' huge file. When NumRows=0 (read to EOF), estimate rows from total-chars/first-line-length
          ' instead. Either way, capped at TotalCharsForEstimate - can't plausibly need more field
          ' slots than there are characters in the (known or estimated) file, which also protects
          ' against the opposite mistake: a huge/unrealistic NumRows requested against a small file.
27        FirstLineEnd = InStr(1, Buffer, vbLf)
28        If FirstLineEnd = 0 Then FirstLineEnd = InStr(1, Buffer, vbCr)
29        If FirstLineEnd = 0 Or FirstLineEnd > Len(Buffer) Then FirstLineEnd = Len(Buffer)
30        If FirstLineEnd < 1 Then FirstLineEnd = 1
31        EstColsPerRow = (FirstLineEnd - Len(Replace$(Left$(Buffer, FirstLineEnd), Delimiter, vbNullString))) \ Len(Delimiter) + 1
32        If Streaming Then
33            TotalCharsForEstimate = EstNumChars
34        Else
35            TotalCharsForEstimate = Len(Buffer)
36        End If
37        If TotalCharsForEstimate <= 0 Then TotalCharsForEstimate = 10000
38        If NumRows > 0 Then
39            EstRows = NumRows
40        Else
41            EstRows = TotalCharsForEstimate \ FirstLineEnd
42        End If
43        If EstRows < 1 Then EstRows = 1
          'Columns x rows, capped at the number of characters: compared in Double, since it can exceed the largest Long
          '(a wide first line and a large NumRows).
44        If CDbl(EstColsPerRow) * EstRows > TotalCharsForEstimate Then
45            EstFieldCount = TotalCharsForEstimate
46        Else
47            EstFieldCount = EstColsPerRow * EstRows
48        End If
49        If EstFieldCount < 8 Then EstFieldCount = 8
50        If SkipToRow = 1 Then
51            InitialSize = EstFieldCount
52        Else
53            InitialSize = 8
54        End If

55        ReDim Starts(1 To InitialSize): ReDim Lengths(1 To InitialSize): ReDim RowIndexes(1 To InitialSize)
56        ReDim ColIndexes(1 To InitialSize): ReDim QuoteCounts(1 To InitialSize)
          
57        LDlm = Len(Delimiter)
58        If LDlm = 0 Then Throw Err_Delimiter 'Avoid infinite loop!
59        OrigLen = Len(Buffer)
60        If Not Streaming Then
              'Ensure Buffer terminates with vbCrLf
61            If Right$(Buffer, 1) <> vbCr And Right$(Buffer, 1) <> vbLf Then
62                Buffer = Buffer & vbCrLf
63            ElseIf Right$(Buffer, 1) = vbCr Then
64                Buffer = Buffer & vbLf
65            End If
66            BufferUpdatedTo = Len(Buffer)
67        End If
          
68        i = 0: j = 1
          
69        If DoSkipping Then
70            SkipLines Streaming, Comment, LComment, IgnoreEmptyLines, _
                  Stream, Delimiter, Buffer, i, QuoteChar, PosLF, PosCR, BufferUpdatedTo
71        End If
          
72        If IgnoreRepeated Then
              'IgnoreRepeated: Handle repeated delimiters at the start of the first line
73            Do While DelimiterAt(i + 1, Streaming, Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo)
74                i = i + LDlm
75            Loop
76        End If
          
77        ColNum = 1: RowNum = 1
78        EvenQuotes = True
79        Starts(1) = i + 1
80        If SkipToRow = 1 Then HaveReachedSkipToRow = True

81        Do
82            If EvenQuotes Then
83                If Not Streaming Then
84                    If PosDL <= i Then PosDL = InStr(i + 1, Buffer, Delimiter): If PosDL = 0 Then PosDL = BufferUpdatedTo + 1
85                    If PosLF <= i Then PosLF = InStr(i + 1, Buffer, vbLf): If PosLF = 0 Then PosLF = BufferUpdatedTo + 1
86                    If PosCR <= i Then PosCR = InStr(i + 1, Buffer, vbCr): If PosCR = 0 Then PosCR = BufferUpdatedTo + 1
87                    If PosQC <= i Then PosQC = InStr(i + 1, Buffer, QuoteChar): If PosQC = 0 Then PosQC = BufferUpdatedTo + 1
88                    i = Min4(PosDL, PosLF, PosCR, PosQC, Which)
89                Else
90                    i = SearchInBuffer(SearchFor, i + 1, Stream, Delimiter, QuoteChar, Which, Buffer, BufferUpdatedTo)
91                End If

92                If i >= BufferUpdatedTo + 1 Then
93                    Exit Do
94                End If

95                If j + 1 > UBound(Starts) Then
96                    ReDim Preserve Starts(1 To UBound(Starts) * 2)
97                    ReDim Preserve Lengths(1 To UBound(Lengths) * 2)
98                    ReDim Preserve RowIndexes(1 To UBound(RowIndexes) * 2)
99                    ReDim Preserve ColIndexes(1 To UBound(ColIndexes) * 2)
100                   ReDim Preserve QuoteCounts(1 To UBound(QuoteCounts) * 2)
101               End If

102               Select Case Which
                      Case 1
                          'Found Delimiter
103                       Lengths(j) = i - Starts(j)
104                       If IgnoreRepeated Then
105                           Do While DelimiterAt(i + LDlm, Streaming, Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo)
106                               i = i + LDlm
107                           Loop
108                       End If
                          
109                       Starts(j + 1) = i + LDlm
110                       ColIndexes(j) = ColNum: RowIndexes(j) = RowNum
111                       ColNum = ColNum + 1
112                       QuoteCounts(j) = quoteCount: quoteCount = 0
113                       j = j + 1
114                       NumFields = NumFields + 1
115                       i = i + LDlm - 1
116                   Case 2, 3
                          'Found line ending
117                       Lengths(j) = i - Starts(j)
118                       If Which = 3 Then 'Found a vbCr
119                           If Mid$(Buffer, i + 1, 1) = vbLf Then
                                  'Ending is Windows rather than Mac or Unix.
120                               i = i + 1
121                           End If
122                       End If
                          
123                       If DoSkipping Then
124                           SkipLines Streaming, Comment, LComment, IgnoreEmptyLines, Stream, _
                                  Delimiter, Buffer, i, QuoteChar, PosLF, PosCR, BufferUpdatedTo
125                       End If
                          
126                       DroppedField = False
127                       If IgnoreRepeated Then
                              'IgnoreRepeated: Handle repeated delimiters at the end of the line, _
                               all but one will have already been handled.
128                           If Lengths(j) = 0 Then
129                               If ColNum > 1 Then
130                                   j = j - 1
131                                   ColNum = ColNum - 1
132                                   NumFields = NumFields - 1
133                                   DroppedField = True
134                               End If
135                           End If
                              'IgnoreRepeated: handle delimiters at the start of the next line to be parsed
136                           Do While DelimiterAt(i + 1, Streaming, Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo)
137                               i = i + LDlm
138                           Loop
139                       End If
140                       Starts(j + 1) = i + 1

141                       If ColNum > NumColsFound Then
142                           If NumColsFound > 0 Then
143                               Ragged = True
144                           End If
145                           NumColsFound = ColNum
146                       ElseIf ColNum < NumColsFound Then
147                           Ragged = True
148                       End If
                          
149                       ColIndexes(j) = ColNum: RowIndexes(j) = RowNum
                          'If the empty last field was dropped, field j is the one before it, whose quote count was
                          'stored at its delimiter; the dropped field's (zero) must not replace it.
150                       If Not DroppedField Then QuoteCounts(j) = quoteCount
151                       quoteCount = 0
                          
152                       If HaveReachedSkipToRow Then
153                           If RowNum + SkipToRow - 1 = HeaderRowNum Then
154                               HeaderRow = GetLastParsedRow(Buffer, Starts, Lengths, _
                                      ColIndexes, QuoteCounts, j, False) 'TODO need to consider whether passing KeepQuotes as false is correct behaviour in this case
155                           End If
156                       Else
157                           If RowNum = HeaderRowNum Then
158                               HeaderRow = GetLastParsedRow(Buffer, Starts, Lengths, _
                                      ColIndexes, QuoteCounts, j, False) 'TODO need to consider whether passing KeepQuotes as false is correct behaviour in this case
159                           End If
160                       End If
                          
161                       ColNum = 1: RowNum = RowNum + 1
                          
162                       j = j + 1
163                       NumFields = NumFields + 1
                          
164                       If HaveReachedSkipToRow Then
165                           If RowNum = NumRows + 1 Then
166                               Exit Do
167                           End If
168                       Else
169                           If RowNum = SkipToRow Then
170                               HaveReachedSkipToRow = True
171                               Tmp = Starts(j)
172                               ReDim Starts(1 To 8): ReDim Lengths(1 To 8): ReDim RowIndexes(1 To 8)
173                               ReDim ColIndexes(1 To 8): ReDim QuoteCounts(1 To 8)
174                               RowNum = 1: j = 1: NumFields = 0
175                               Starts(1) = Tmp
176                           End If
177                       End If
178                   Case 4
                          'Found QuoteChar
179                       EvenQuotes = False
180                       quoteCount = quoteCount + 1
181               End Select
182           Else
183               If Not Streaming Then
184                   PosQC = InStr(i + 1, Buffer, QuoteChar)
185               Else
186                   If PosQC <= i Then PosQC = SearchInBuffer(QuoteArray, i + 1, Stream, _
                          Delimiter, QuoteChar, 0, Buffer, BufferUpdatedTo)
                      'SearchInBuffer gives BufferUpdatedTo + 1, not 0, for none before the end of the text
187                   If PosQC > BufferUpdatedTo Then PosQC = 0
188               End If
                  
189               If PosQC = 0 Then
                      'Malformed Buffer (not RFC4180 compliant). There should always be an even number of double quotes.
                      'If there are an odd number then the field with the unmatched quote runs to the end of the file,
                      'and is the last field in the last line. When streaming, the file's text ends before the line
                      'ending that GetMoreFromStream added (OrigLen is the length of the first chunk read).
190                   Lengths(j) = IIf(Streaming, BufferUpdatedTo - m_TerminatorLen, OrigLen) - Starts(j) + 1
191                   ColIndexes(j) = ColNum: RowIndexes(j) = RowNum
                      
192                   RowNum = RowNum + 1
193                   If ColNum > NumColsFound Then
                          'As at the end of any other line: so that short rows are padded with ShowMissingsAs
194                       If NumColsFound > 0 Then Ragged = True
195                       NumColsFound = ColNum
196                   ElseIf ColNum < NumColsFound Then
197                       Ragged = True
198                   End If
199                   NumFields = NumFields + 1
200                   Exit Do
201               Else
202                   i = PosQC
203                   EvenQuotes = True
204                   quoteCount = quoteCount + 1
205               End If
206           End If
207       Loop

208       NumRowsFound = RowNum - 1
          
209       If HaveReachedSkipToRow Then
210           NumRowsInFile = SkipToRow - 1 + RowNum - 1
211       Else
212           NumRowsInFile = RowNum - 1
213       End If
          
214       If SkipToRow > NumRowsInFile Then
215           If NumRows = 0 Then 'Attempting to read from SkipToRow to the end of the file, but that would be zero or
                  'a negative number of rows. So throw an error.
                  Dim RowDescription As String
216               If IgnoreEmptyLines And Len(Comment) > 0 Then
217                   RowDescription = "not commented, not empty "
218               ElseIf IgnoreEmptyLines Then
219                   RowDescription = "not empty "
220               ElseIf Len(Comment) > 0 Then
221                   RowDescription = "not commented "
222               End If
                                   
223               Throw "SkipToRow (" & CStr(SkipToRow) & ") exceeds the number of " & RowDescription & _
                      "rows in the file (" & CStr(NumRowsInFile) & ")"
224           Else
                  'Attempting to read a set number of rows, function CSVRead will return an array of Empty values.
225               NumFields = 0
226               NumRowsFound = 0
227           End If
228       End If

229       Exit Sub
ErrHandler:
230       ReThrow "ParseCSVContents", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : GetLastParsedRow
' Purpose    : For use during parsing (fn ParseCSVContents) to grab the header row (which may or may not be part of the
'              function return). The argument j should point into the Starts, Lengths etc arrays, pointing to the last
'              field in the header row
' -----------------------------------------------------------------------------------------------------------------------
Private Function GetLastParsedRow(Buffer As String, Starts() As Long, Lengths() As Long, _
          ColIndexes() As Long, QuoteCounts() As Long, j As Long, KeepQuotes As Boolean) As Variant
          Dim NC As Long

          Dim Field As String
          Dim i As Long
          Dim Res() As String

1         On Error GoTo ErrHandler
2         NC = ColIndexes(j)

3         ReDim Res(1 To 1, 1 To NC)
4         For i = j To j - NC + 1 Step -1
5             Field = Mid$(Buffer, Starts(i), Lengths(i))
6             Res(1, NC + i - j) = Unquote(Trim$(Field), DQ, QuoteCounts(i), KeepQuotes)
7         Next i
8         GetLastParsedRow = Res

9         Exit Function
ErrHandler:
10        ReThrow "GetLastParsedRow", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SkipLines
' Purpose    : Sub-routine of ParseCSVContents. Skip a commented or empty row by incrementing i to the position of
'              the line feed just before the next not-commented line.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub SkipLines(Streaming As Boolean, Comment As String, _
          LComment As Long, IgnoreEmptyLines As Boolean, Stream As Object, ByVal Delimiter As String, _
          ByRef Buffer As String, ByRef i As Long, QuoteChar As String, ByVal PosLF As Long, ByVal PosCR As Long, _
          ByRef BufferUpdatedTo As Long)
          
          Dim AtEndOfStream As Boolean
          Dim LineEnds(1 To 2) As String
          Dim LookAheadBy As Long
          Dim SkipThisLine As Boolean
          Dim Which As Long

1         On Error GoTo ErrHandler
2         LineEnds(1) = vbLf: LineEnds(2) = vbCr
3         Do
4             If Streaming Then
5                 LookAheadBy = MaxLngs(LComment, 2)
6                 If i + LookAheadBy > BufferUpdatedTo Then

7                     AtEndOfStream = Stream.EOS
8                     If Not AtEndOfStream Then
9                         GetMoreFromStream Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo
10                    End If
11                End If
                  'At the end of the text, what follows is the vbCrLf written by GetMoreFromStream, not an empty line.
12                If i >= BufferUpdatedTo Then Exit Do
13            End If

14            SkipThisLine = False
15            If LComment > 0 Then
16                If Mid$(Buffer, i + 1, LComment) = Comment Then
17                    SkipThisLine = True
18                End If
19            End If
20            If IgnoreEmptyLines Then
21                Select Case Mid$(Buffer, i + 1, 1)
                      Case vbLf, vbCr
22                        SkipThisLine = True
23                End Select
24            End If

25            If SkipThisLine Then
26                If Streaming Then
                      'The line may go on beyond BufferUpdatedTo, in which case InStr would find the vbCrLf written
                      'after the buffered text, and i would land where the next read puts text. So read on as far as
                      'the line's real end. GetMoreFromStream never splits a vbCrLf between reads.
27                    Which = 0: i = SearchInBuffer(LineEnds, i + 1, Stream, Delimiter, QuoteChar, Which, Buffer, BufferUpdatedTo)
28                    If Which = 2 Then
29                        If Mid$(Buffer, i + 1, 1) = vbLf Then i = i + 1
30                    End If
31                Else
32                    If PosLF <= i Then PosLF = InStr(i + 1, Buffer, vbLf): If PosLF = 0 Then PosLF = BufferUpdatedTo + 1
33                    If PosCR <= i Then PosCR = InStr(i + 1, Buffer, vbCr): If PosCR = 0 Then PosCR = BufferUpdatedTo + 1
34                    If PosLF < PosCR Then
35                        i = PosLF
36                    ElseIf PosLF = PosCR + 1 Then
37                        i = PosLF
38                    Else
39                        i = PosCR
40                    End If
41                End If
42            Else
43                Exit Do
44            End If
45        Loop

46        Exit Sub
ErrHandler:
47        ReThrow "SkipLines", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : DelimiterAt
' Purpose    : Sub-routine of ParseCSVContents, for IgnoreRepeated. Returns True if Delimiter starts at position Pos of
'              the buffer. When streaming, first reads more from the stream if the delimiter could go on beyond
'              BufferUpdatedTo, rather than comparing with the characters written after the buffered text, which would
'              miss a repeated delimiter split between reads.
' -----------------------------------------------------------------------------------------------------------------------
Private Function DelimiterAt(pos As Long, Streaming As Boolean, Stream As Object, Delimiter As String, _
          QuoteChar As String, ByRef Buffer As String, ByRef BufferUpdatedTo As Long) As Boolean

1         On Error GoTo ErrHandler
2         If Streaming Then
3             Do While pos + Len(Delimiter) - 1 > BufferUpdatedTo
4                 If Stream.EOS Then
5                     DelimiterAt = False
6                     Exit Function
7                 End If
8                 GetMoreFromStream Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo
9             Loop
10        End If
11        DelimiterAt = Mid$(Buffer, pos, Len(Delimiter)) = Delimiter

12        Exit Function
ErrHandler:
13        ReThrow "DelimiterAt", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SearchInBuffer
' Purpose    : Sub-routine of ParseCSVContents. Returns the location in the buffer of the first-encountered string
'              amongst the elements of SearchFor, starting the search at point SearchFrom and finishing the search at
'              point BufferUpdatedTo. If none found in that region returns BufferUpdatedTo + 1. Otherwise returns the
'              location of the first found and sets the by-reference argument Which to indicate which element of
'              SearchFor was the first to be found.
' -----------------------------------------------------------------------------------------------------------------------
Private Function SearchInBuffer(SearchFor() As String, StartingAt As Long, Stream As Object, _
          Delimiter As String, QuoteChar As String, ByRef Which As Long, _
          ByRef Buffer As String, ByRef BufferUpdatedTo As Long) As Long

          Dim i As Long
          Dim InstrRes As Long
          Dim MaxLen As Long
          Dim PrevBufferUpdatedTo As Long

1         On Error GoTo ErrHandler

          'in this call only search as far as BufferUpdatedTo
2         InstrRes = InStrMulti(SearchFor, Buffer, StartingAt, BufferUpdatedTo, Which)
3         If (InstrRes > 0 And InstrRes <= BufferUpdatedTo) Then
4             SearchInBuffer = InstrRes
5             Exit Function
6         Else

7             If Stream.EOS Then
8                 SearchInBuffer = BufferUpdatedTo + 1
9                 Exit Function
10            End If
11        End If

          'After reading more from the stream, the search restarts MaxLen - 1 characters before the old end of the
          'buffer, since a multi-character delimiter can start before that point and end after it. Before the read, the
          'characters there were followed by those GetMoreFromStream writes beyond BufferUpdatedTo, not by the rest of
          'the delimiter. GetMoreFromStream avoids stopping part-way through a delimiter, but for one that overlaps
          'itself (such as "::" in ":::") it cannot tell where the delimiters fall.
12        MaxLen = 1
13        For i = LBound(SearchFor) To UBound(SearchFor)
14            If Len(SearchFor(i)) > MaxLen Then MaxLen = Len(SearchFor(i))
15        Next i

16        Do
17            PrevBufferUpdatedTo = BufferUpdatedTo
18            GetMoreFromStream Stream, Delimiter, QuoteChar, Buffer, BufferUpdatedTo
19            InstrRes = InStrMulti(SearchFor, Buffer, MaxLngs(StartingAt, PrevBufferUpdatedTo + 2 - MaxLen), BufferUpdatedTo, Which)
20            If (InstrRes > 0 And InstrRes <= BufferUpdatedTo) Then
21                SearchInBuffer = InstrRes
22                Exit Function
23            ElseIf Stream.EOS Then
24                SearchInBuffer = BufferUpdatedTo + 1
25                Exit Function
26            End If
27        Loop

28        Exit Function
ErrHandler:
29        ReThrow "SearchInBuffer", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : InStrMulti
' Purpose    : Sub-routine of ParseCSVContents. Returns the first point in SearchWithin at which one of the elements of
'              SearchFor is found, search is restricted to region [StartingAt, EndingAt] and Which is updated with the
'              index identifying which was the first of the strings to be found.
' -----------------------------------------------------------------------------------------------------------------------
Private Function InStrMulti(SearchFor() As String, SearchWithin As String, StartingAt As Long, _
          EndingAt As Long, ByRef Which As Long) As Long

          Const Inf As Long = 2147483647
          Dim i As Long
          Dim InstrRes() As Long
          Dim LB As Long
          Dim Result As Long
          Dim UB As Long

1         On Error GoTo ErrHandler
2         LB = LBound(SearchFor): UB = UBound(SearchFor)

3         Result = Inf

4         ReDim InstrRes(LB To UB)
5         For i = LB To UB
6             InstrRes(i) = InStr(StartingAt, SearchWithin, SearchFor(i))
7             If InstrRes(i) > 0 Then
8                 If InstrRes(i) <= EndingAt Then
9                     If InstrRes(i) < Result Then
10                        Result = InstrRes(i)
11                        Which = i
12                    End If
13                End If
14            End If
15        Next
16        InStrMulti = IIf(Result = Inf, 0, Result)

17        Exit Function
ErrHandler:
18        ReThrow "InStrMulti", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : GetMoreFromStream, Sub-routine of ParseCSVContents
' Purpose    : Write CHUNKSIZE characters from the Stream into the buffer, modifying the passed-by-reference
'              arguments  Buffer, BufferUpdatedTo and Streaming.
'              Complexities:
'           a) We have to be careful not to update the buffer to a point part-way through a two-character end-of-line
'              or a multi-character delimiter, otherwise calling method SearchInBuffer might give the wrong result.
'           b) We update a few characters of the buffer beyond the BufferUpdatedTo point with the delimiter, the
'              QuoteChar and vbCrLf. This ensures that the calls to Instr that search the buffer for these strings do
'              not needlessly scan the unupdated part of the buffer.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub GetMoreFromStream(Stream As ADODB.Stream, Delimiter As String, QuoteChar As String, _
          ByRef Buffer As String, ByRef BufferUpdatedTo As Long)

          Const ChunkSize As Long = 5000  ' The number of characters to read from the stream on each call.
          ' Set to a small number for testing logic and a bigger number for
          ' performance, but not too high since a common use case is reading
          ' just the first line of a file. Suggest 5000? Note that when reading
          ' an entire file (NumRows argument to CSVRead is zero) function
          ' GetMoreFromStream is not called.
          Dim AtEndOfStream As Boolean
          Dim ExpandBufferBy As Long
          Dim FirstPass As Boolean
          Dim i As Long
          Dim NCharsToWriteToBuffer As Long
          Dim NewChars As String
          Dim OKToExit As Boolean

1         On Error GoTo ErrHandler
          
2         FirstPass = True
3         Do
4             NewChars = Stream.ReadText(IIf(FirstPass, ChunkSize, 1))
5             AtEndOfStream = Stream.EOS
6             FirstPass = False
7             If AtEndOfStream Then
                  'Ensure NewChars terminates with vbCrLf
8                 m_TerminatorLen = 0
9                 If Right$(NewChars, 1) <> vbCr And Right$(NewChars, 1) <> vbLf Then
10                    NewChars = NewChars & vbCrLf
11                    m_TerminatorLen = 2
12                ElseIf Right$(NewChars, 1) = vbCr Then
13                    NewChars = NewChars & vbLf
14                    m_TerminatorLen = 1
15                End If
16            End If

17            NCharsToWriteToBuffer = Len(NewChars) + Len(Delimiter) + 3

18            If BufferUpdatedTo + NCharsToWriteToBuffer > Len(Buffer) Then
19                ExpandBufferBy = MaxLngs(Len(Buffer), NCharsToWriteToBuffer)
20                Buffer = Buffer & String(ExpandBufferBy, "?")
21            End If
              
22            Mid$(Buffer, BufferUpdatedTo + 1, Len(NewChars)) = NewChars
23            BufferUpdatedTo = BufferUpdatedTo + Len(NewChars)

24            OKToExit = True
              'Ensure we don't leave the buffer updated to part way through a two-character end of line marker.
25            If Right$(NewChars, 1) = vbCr Then
26                OKToExit = False
27            End If
              'Ensure we don't leave the buffer updated to a point part-way through a multi-character delimiter
28            If Len(Delimiter) > 1 Then
29                For i = 1 To Len(Delimiter) - 1
30                    If i <= BufferUpdatedTo Then
31                        If Mid$(Buffer, BufferUpdatedTo - i + 1, i) = Left$(Delimiter, i) Then
32                            OKToExit = False
33                            Exit For
34                        End If
35                    End If
36                Next i
37                If BufferUpdatedTo >= Len(Delimiter) Then
38                    If Mid$(Buffer, BufferUpdatedTo - Len(Delimiter) + 1, Len(Delimiter)) = Delimiter Then
39                        OKToExit = True
40                    End If
41                End If
42            End If
43            If OKToExit Then Exit Do
44        Loop

          'Line below arranges that when calling Instr(Buffer,....) we don't pointlessly scan the space characters
          'we can be sure that there is space in the buffer to write the extra characters thanks to
45        Mid$(Buffer, BufferUpdatedTo + 1, 2 + Len(QuoteChar) + Len(Delimiter)) = vbCrLf & QuoteChar & Delimiter

46        Exit Sub
ErrHandler:
47        ReThrow "GetMoreFromStream", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CountQuotes
' Purpose    : Count the quotes in a string, only used when applying column-by-column type conversion, because in that
'              case it's not possible to use the count of quotes made at parsing time which is organised row-by-row.
' -----------------------------------------------------------------------------------------------------------------------
Private Function CountQuotes(Str As String, QuoteChar As String) As Long
          Dim n As Long
          Dim pos As Long

1         Do
2             pos = InStr(pos + 1, Str, QuoteChar)
3             If pos = 0 Then
4                 CountQuotes = n
5                 Exit Function
6             End If
7             n = n + 1
8         Loop
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ConvertField
' Purpose    : Convert a field in the file into an element of the returned array.
' Parameters :
'General
'  Field                : Field, i.e. characters from the file between successive delimiters.
'  AnyConversion        : Is any type conversion to take place? i.e. processing other than trimming whitespace and
'                         unquoting.
'  FieldLength          : The length of Field.
'Whitespace and Quotes
'  TrimFields           : Should leading and trailing spaces be trimmed from fields? For quoted fields, this will not
'                         remove spaces between the quotes.
'  QuoteChar            : The quote character, typically ". No support for different opening and closing quote characters
'                         or different escape character.
'  QuoteCount           : How many quote characters does Field contain?
'  ConvertQuoted        : Should quoted fields (after quote removal) be converted according to arguments
'                         ShowNumbersAsNumbers, ShowDatesAsDates, and the contents of Sentinels.
'  KeepQuotes           : Should quotes be kept instead of removed?
'Numbers
'  ShowNumbersAsNumbers : If Field is a string representation of a number should the function return that number?
'  SepStandard          : Is the decimal separator the same as the system defaults? If True then the next two arguments
'                         are ignored.
'  DecimalSeparator     : The decimal separator used in Field.
'  SysDecimalSeparator  : The default decimal separator on the system.
'Dates
'  ShowDatesAsDates     : If Field is a string representation of a date should the function return that date?
'  ISO8601              : If Field is a date, does it respect (a subset of) ISO8601?
'  AcceptWithoutTimeZone: In the case of ISO8601 dates, should conversion be applied to dates-with-time that have no time
'                         zone information?
'  AcceptWithTimeZone   : In the case of ISO8601 dates, should conversion be applied to dates-with-time that have time
'                         zone information?
'  DateOrder            : If Field is a string representation what order of parts must it respect (not relevant if
'                         ISO8601 is True) 0 = M-D-Y, 1= D-M-Y, 2 = Y-M-D.
'  DateSeparator        : The date separator, must be either "-" or "/".
'  SysDateSeparator     : The Windows system date separator.
'Booleans, Errors, Missings
'  AnySentinels         : Does the sentinel dictionary have any elements?
'  Sentinels            : A dictionary of Sentinels. If Sentinels.Exists(Field) Then ConvertField = Sentinels(Field)
'  MaxSentinelLength    : The maximum length of the keys of Sentinels.
'  ShowMissingsAs       : The value to which missing fields (consecutive delimiters) are converted. If CSVRead has a
'                         MissingStrings argument then values matching those strings are also converted to
'                         ShowMissingsAs, thanks to method MakeSentinels.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ConvertField(Field As String, FieldLength As Long, quoteCount As Long, ByRef Settings As TConvertSettings) As Variant

          Dim Converted As Boolean
          Dim dblResult As Double
          Dim dtResult As Date

1         If Settings.TrimFields Then
2             If Left$(Field, 1) = " " Then
3                 Field = Trim$(Field)
4                 FieldLength = Len(Field)
5             ElseIf Right$(Field, 1) = " " Then
6                 Field = Trim$(Field)
7                 FieldLength = Len(Field)
8             End If
9         End If

10        If FieldLength = 0 Then
11            ConvertField = Settings.ShowMissingsAs
12            Exit Function
13        End If

          'Fast path for the common case (unquoted field, numeric conversion wanted, and - per
          'Settings.TryNumberFirst, computed once per call to CSVRead rather than per field - no
          'configured sentinel string could itself be mistaken for a number, so skipping straight to
          'CastToDouble here can never change the result vs. the original ordering below, just reach
          'it without first paying for a Sentinels.Exists lookup on every short numeric field.
14        If Settings.TryNumberFirst Then
15            If quoteCount = 0 Then
16                CastToDouble Field, dblResult, Settings.SepStandard, Settings.DecimalSeparator, Settings.AscSeparator, Settings.SysDecimalSeparator, Converted
17                If Converted Then
18                    ConvertField = dblResult
19                    Exit Function
20                End If
21            End If
22        End If

          'Sentinels before the no-conversion exit below, so that MissingStrings applies even when
          'ConvertTypes asks for no conversion.
23        If Settings.AnySentinels Then
24            If FieldLength <= Settings.MaxSentinelLength Then
25                If Settings.Sentinels.Exists(Field) Then
26                    ConvertField = Settings.Sentinels.item(Field)
27                    Exit Function
28                End If
29            End If
30        End If

31        If Not Settings.AnyConversion Then
32            If quoteCount = 0 Then
33                ConvertField = Field
34                Exit Function
35            End If
36        End If

37        If quoteCount > 0 Then
38            If Settings.KeepQuotes Then
39                ConvertField = Field
40                Exit Function
41            End If
42            If Left$(Field, 1) = Settings.QuoteChar Then
43                If Right$(Field, 1) = Settings.QuoteChar Then
44                    Field = Mid$(Field, 2, FieldLength - 2)
45                    If quoteCount > 2 Then
46                        Field = Replace$(Field, Settings.QuoteChar & Settings.QuoteChar, Settings.QuoteChar)
47                    End If
48                    If Settings.ConvertQuoted Then
49                        FieldLength = Len(Field)
50                    Else
51                        ConvertField = Field
52                        Exit Function
53                    End If
54                End If
55            End If
56        End If

57        If Not Settings.ConvertQuoted Then
58            If quoteCount > 0 Then
59                ConvertField = Field
60                Exit Function
61            End If
62        End If

63        If Settings.ShowNumbersAsNumbers Then
64            CastToDouble Field, dblResult, Settings.SepStandard, Settings.DecimalSeparator, Settings.AscSeparator, Settings.SysDecimalSeparator, Converted
65            If Converted Then
66                ConvertField = dblResult
67                Exit Function
68            End If
69        End If

70        If Settings.ShowDatesAsDates Then
71            If Settings.ISO8601 Then
72                CastISO8601 Field, dtResult, Converted, Settings.AcceptWithoutTimeZone, Settings.AcceptWithTimeZone
73            Else
74                CastToDate Field, dtResult, Settings.DateOrder, Settings.DateSeparator, Settings.SysDateSeparator, Converted
75            End If
76            If Not Converted Then
77                If InStr(Field, ":") > 0 Then
78                    CastToTime Field, dtResult, Converted
79                    If Not Converted Then
80                        CastToTimeB Field, dtResult, Converted
81                    End If
82                End If
83            End If
84            If Converted Then
85                ConvertField = dtResult
86                Exit Function
87            End If
88        End If

89        ConvertField = Field
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SentinelsAreNumericSafe
' Purpose    : Sub-routine of ConvertField's TryNumberFirst fast path (Experimental branch, see also
'              CSVRead). Returns True only if none of the keys currently in Sentinels would themselves
'              parse as a number - i.e. it's safe for ConvertField to try CastToDouble before checking
'              Sentinels, since doing so can never produce a different result than the original check
'              order (Sentinels before numbers) would have. Computed once per call to CSVRead, not once
'              per field, so a full scan of (normally a handful of) Sentinels keys here is cheap.
' -----------------------------------------------------------------------------------------------------------------------
Private Function SentinelsAreNumericSafe(Sentinels As Scripting.Dictionary, SepStandard As Boolean, _
          DecimalSeparator As String, AscSeparator As Long, SysDecimalSeparator As String) As Boolean

          Dim Converted As Boolean
          Dim dblResult As Double
          Dim Key As Variant

1         SentinelsAreNumericSafe = True
2         For Each Key In Sentinels.Keys
3             CastToDouble CStr(Key), dblResult, SepStandard, DecimalSeparator, AscSeparator, SysDecimalSeparator, Converted
4             If Converted Then
5                 SentinelsAreNumericSafe = False
6                 Exit Function
7             End If
8         Next Key
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Unquote
' Purpose    : Unquote a field.
' -----------------------------------------------------------------------------------------------------------------------
Private Function Unquote(ByVal Field As String, QuoteChar As String, quoteCount As Long, KeepQuotes As Boolean) As String

1         On Error GoTo ErrHandler
2         If quoteCount > 0 Then
3             If Not KeepQuotes Then
4                 If Left$(Field, 1) = QuoteChar Then
5                     If Right$(Field, 1) = QuoteChar Then
6                         Field = Mid$(Field, 2, Len(Field) - 2)
7                         If quoteCount > 2 Then
8                             Field = Replace$(Field, QuoteChar & QuoteChar, QuoteChar)
9                         End If
10                    End If
11                End If
12            End If
13        End If
14        Unquote = Field

15        Exit Function
ErrHandler:
16        ReThrow "Unquote", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CastToDouble, sub-routine of ConvertField
' Purpose    : Casts strIn to double where strIn has specified decimals separator.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub CastToDouble(strIn As String, ByRef DblOut As Double, SepStandard As Boolean, _
          DecimalSeparator As String, AscSeparator As Long, SysDecimalSeparator As String, ByRef Converted As Boolean)
          
1         On Error GoTo ErrHandler
          'Checking the first character makes this function approx 12 times faster at rejecting non-numeric strings at the cost of about a 20% slowdown in converting numeric strings so worth it

2         Select Case Asc(strIn)
              Case 32, 43, 45, 46, 48 To 57, AscSeparator 'Characters " +-.0123456789" and also the decimal separator that may be different from "."
3                 If SepStandard Then
4                     DblOut = CDbl(strIn)
5                 Else
6                     If InStr(strIn, DecimalSeparator) > 0 Then
7                         DblOut = CDbl(Replace$(strIn, DecimalSeparator, SysDecimalSeparator))
8                     Else
9                         DblOut = CDbl(strIn)
10                    End If
11                End If
12                Converted = True
13        End Select
ErrHandler:
          'Do nothing - strIn was not a string representing a number.
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : TwoToFourDigitYear
' Author     : Philip Swannell
' Date       : 23-Feb-2023
' Purpose    : Amend in-place a two-digit "year part" of a date, paying attention to module-level constants
'              m_2DigitYearIsFrom and m_2DigitYearIsTo
' -----------------------------------------------------------------------------------------------------------------------
Private Sub TwoToFourDigitYear(ByRef y As String)
          Dim y_lng As Long

          Static rx As VBScript_RegExp_55.RegExp

1         If rx Is Nothing Then
2             Set rx = New RegExp
3             With rx
4                 .IgnoreCase = True
5                 .Pattern = "^[0-9][0-9]$"
6                 .Global = False
7             End With
8         End If
9         If Not rx.Test(y) Then Throw "Bad year part"
10        y_lng = (m_2DigitYearIsFrom \ 100) * 100 + CLng(y)
11        If y_lng > m_2DigitYearIsTo Then y_lng = y_lng - 100
12        If y_lng < m_2DigitYearIsFrom Then y_lng = y_lng + 100
13        y = CStr(y_lng)
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CastToDate, sub-routine of ConvertField
' Purpose    : In-place conversion of a string that looks like a date into a Long or Date. No error if string cannot be
'              converted to date. Converts Dates, DateTimes and Times. Times in very simple format hh:mm:ss
'              Does not handle ISO8601 - see alternative function CastISO8601
' Parameters :
'  strIn           : String
'  dtOut           : Result of cast
'  DateOrder       : The date order respected by the contents of strIn. 0 = M-D-Y, 1= D-M-Y, 2 = Y-M-D
'  DateSeparator   : The date separator used by the input
'  SysDateSeparator: The Windows system date separator
'  Converted       : Boolean flipped to TRUE if conversion takes place
' -----------------------------------------------------------------------------------------------------------------------
Private Sub CastToDate(strIn As String, ByRef DtOut As Date, DateOrder As Long, _
          DateSeparator As String, SysDateSeparator As String, _
          ByRef Converted As Boolean)

          Dim d As String
          Dim m As String
          Dim pos1 As Long 'First date separator
          Dim pos2 As Long 'Second date separator
          Dim pos3 As Long 'Space to separate date from time
          Dim pos4 As Long 'decimal point for fractions of a second
          Dim Converted2 As Boolean
          Dim HasFractionalSecond As Boolean
          Dim HasTimePart As Boolean
          Dim ld As Long
          Dim lm As Long
          Dim ly As Long
          Dim TimePart As String
          Dim TimePartConverted As Date
          Dim y As String
          
          'Can reject most input before switching on error handling - for speed
1         pos1 = InStr(strIn, DateSeparator)
2         If pos1 = 0 Then Exit Sub
3         pos2 = InStr(pos1 + 1, strIn, DateSeparator)
4         If pos2 = 0 Then Exit Sub

5         On Error GoTo ErrHandler

6         pos3 = InStr(pos2 + 1, strIn, " ")
          
7         HasTimePart = pos3 > 0
8         If HasTimePart Then
9             pos4 = InStr(pos3 + 1, strIn, ".")
10            HasFractionalSecond = pos4 > 0
11            TimePart = Mid$(strIn, pos3)
12            If HasFractionalSecond Then
13                CastToTimeB Mid$(TimePart, 2), TimePartConverted, Converted2
14                If Not Converted2 Then Exit Sub
15                TimePart = ""
16            End If
17        End If
          
18        If DateOrder = 2 Then 'Y-M-D
19            ly = pos1 - 1
20            y = Left$(strIn, ly)
21            lm = pos2 - pos1 - 1
22            m = Mid$(strIn, pos1 + 1, lm)
23            If HasTimePart Then
24                ld = pos3 - pos2 - 1
25                d = Mid$(strIn, pos2 + 1, ld)
26            Else
27                ld = Len(strIn) - pos2
28                d = Mid$(strIn, pos2 + 1)
29                If pos1 = 5 Then
30                    DtOut = MyCDate(y, m, d, lm, ld)
31                    Converted = True
32                    Exit Sub
33                End If
34            End If
35            If pos1 = 5 Then 'Len(y)=4
36                If Not HasFractionalSecond Then
37                    DtOut = CDate(strIn)
38                    Converted = True
39                    Exit Sub
40                End If
41            End If
42        ElseIf DateOrder = 1 Then 'D-M-Y
43            ld = pos1 - 1
44            d = Left$(strIn, ld)
45            lm = pos2 - pos1 - 1
46            m = Mid$(strIn, pos1 + 1, lm)
47            If HasTimePart Then
48                ly = pos3 - pos2 - 1
49                y = Mid$(strIn, pos2 + 1, ly)
50            Else
51                ly = Len(strIn) - pos2
52                y = Mid$(strIn, pos2 + 1)
53            End If
54        ElseIf DateOrder = 0 Then 'M-D-Y
55            lm = pos1 - 1
56            m = Left$(strIn, pos1 - 1)
57            ld = pos2 - pos1 - 1
58            d = Mid$(strIn, pos1 + 1, ld)
59            If HasTimePart Then
60                ly = pos3 - pos2 - 1
61                y = Mid$(strIn, pos2 + 1, ly)
62            Else
63                ly = Len(strIn) - pos2
64                y = Mid$(strIn, pos2 + 1)
65            End If
66        Else
67            Throw "DateOrder must be 0, 1, or 2"
68        End If

69        If Not IsNumeric(d) Then Exit Sub
70        If Not IsNumeric(y) Then Exit Sub
71        If ld > 2 Then Exit Sub
72        If ly = 2 Then
73            TwoToFourDigitYear y
74        ElseIf ly <> 4 Then
75            Exit Sub
76        End If

77        If HasTimePart Then
78            DtOut = CDate(y & SysDateSeparator & m & SysDateSeparator & d & TimePart)
79            If HasFractionalSecond Then
80                DtOut = DtOut + TimePartConverted
81            End If
82        Else
83            DtOut = MyCDate(y, m, d, lm, ld)
84        End If

85        Converted = True
86        Exit Sub
ErrHandler:
          'Do nothing - was not a string representing a date with the specified date order and date separator.
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : MyCDate
' Author     : Philip Swannell
' Date       : 24-Feb-2023
' Purpose    : Replacement for CDate. Where possible, avoids string concatenation and uses DateSerial for better speed.
' Parameters :
'  y     : The year - MUST BE OF LENGTH FOUR.
'  m     : The month
'  d     : The Day
'  lm    : The length of m
'  ld    : The length of d
' -----------------------------------------------------------------------------------------------------------------------
Private Function MyCDate(y As String, m As String, d As String, lm As Long, ld As Long)

1         If lm <= 2 Then
2             If ld <= 2 Then
3                 If m <= 12 Then
4                     If d <= 28 Then
5                         If m > 0 Then
6                             If d > 0 Then
7                                 MyCDate = DateSerial(y, m, d)
8                                 Exit Function
9                             End If
10                        End If
11                    End If
12                End If
13            End If
14        End If
15        MyCDate = CDate(y & "-" & m & "-" & d)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CastToTime
' Purpose    : Cast strings that represent a time to a date, no handling of TimeZone.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub CastToTime(strIn As String, ByRef DtOut As Date, ByRef Converted As Boolean)

1         On Error GoTo ErrHandler
          
2         DtOut = CDate(strIn)
3         If DtOut <= 1 Then
4             Converted = True
5         End If
6         Exit Sub
ErrHandler:
          'Do nothing, was not a valid time (e.g. h,m or s out of range)
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CastToTimeB
' Purpose    : CDate does not correctly cope with times such as '04:20:10.123 am' or '04:20:10.123', i.e, times with a
'              fractional second, so this method is called after CastToTime
' -----------------------------------------------------------------------------------------------------------------------
Private Sub CastToTimeB(strIn As String, ByRef DtOut As Date, ByRef Converted As Boolean)
          Static rx As VBScript_RegExp_55.RegExp
          Dim DecPointAt As Long
          Dim FractionalSecond As Double
          Dim SpaceAt As Long
          
1         On Error GoTo ErrHandler
2         If rx Is Nothing Then
3             Set rx = New RegExp
4             With rx
5                 .IgnoreCase = True
6                 .Pattern = "^[0-2]?[0-9]:[0-5]?[0-9]:[0-5]?[0-9](\.[0-9]+)( am| pm)?$"
7                 .Global = False        'Find first match only
8             End With
9         End If

10        If Not rx.Test(strIn) Then Exit Sub
11        DecPointAt = InStr(strIn, ".")
12        If DecPointAt = 0 Then Exit Sub ' should never happen
13        SpaceAt = InStr(strIn, " ")
14        If SpaceAt = 0 Then SpaceAt = Len(strIn) + 1
          'Val, not CDbl, which reads ".920" with the Windows decimal separator, so fails where that is a comma
15        FractionalSecond = Val(Mid$(strIn, DecPointAt, SpaceAt - DecPointAt)) / 86400
          
16        DtOut = CDate(Left$(strIn, DecPointAt - 1) + Mid$(strIn, SpaceAt)) + FractionalSecond
17        Converted = True
18        Exit Sub
ErrHandler:
          'Do nothing, was not a valid time (e.g. h,m or s out of range)
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : CastISO8601
' Purpose    : Convert ISO8601 formatted datestrings to UTC date. https://xkcd.com/1179/

'Always accepts dates without time
'Format                        Example
'yyyy-mm-dd                    2021-08-23

'If AcceptWithoutTimeZone is True:
'yyyy-mm-ddThh:mm:ss           2021-08-23T08:47:21
'yyyy-mm-ddThh:mm:ss.000       2021-08-23T08:47:20.920

'If AcceptWithTimeZone is True:
'yyyy-mm-ddThh:mm:ssZ          2021-08-23T08:47:21Z
'yyyy-mm-ddThh:mm:ss.000Z      2021-08-23T08:47:20.920Z
'yyyy-mm-ddThh:mm:ss+hh:mm     2021-08-23T08:47:21+05:00
'yyyy-mm-ddThh:mm:ss.000+hh:mm 2021-08-23T08:47:20.920+05:00

' Parameters :
'  StrIn                : The string to be converted
'  DtOut                : The date that the string converts to.
'  Converted            : Did the function convert (true) or reject as not a correctly formatted date (false)
'  AcceptWithoutTimeZone: Should the function accept datetime without time zone given?
'  AcceptWithTimeZone   : Should the function accept datetime with time zone given?

'       IMPORTANT:       WHEN TIMEZONE IS GIVEN THE FUNCTION RETURNS THE TIME IN UTC

' -----------------------------------------------------------------------------------------------------------------------
Private Sub CastISO8601(ByVal strIn As String, ByRef DtOut As Date, ByRef Converted As Boolean, _
          AcceptWithoutTimeZone As Boolean, AcceptWithTimeZone As Boolean)

          Dim d As Long
          Dim l As Long
          Dim LocalTime As Double
          Dim m As Long
          Dim MilliPart As Double
          Dim MinusPos As Long
          Dim PlusPos As Long
          Dim Sign As Long
          Dim y As Long
          Dim ZAtEnd As Boolean
          
          Static rxNoNo As VBScript_RegExp_55.RegExp
          Static RxYesNo As VBScript_RegExp_55.RegExp
          Static RxNoYes As VBScript_RegExp_55.RegExp
          Static rxYesYes As VBScript_RegExp_55.RegExp
          Static rxExists As Boolean

1         On Error GoTo ErrHandler
          
2         If Not rxExists Then
3             Set rxNoNo = New RegExp
              'Reject datetime
4             With rxNoNo
5                 .IgnoreCase = False
6                 .Pattern = "^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9]$"
7                 .Global = False
8             End With
              
              'Accept datetime without time zone, reject datetime with timezone
9             Set RxYesNo = New RegExp
10            With RxYesNo
11                .IgnoreCase = False
12                .Pattern = "^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9](T[0-2][0-9]:[0-5][0-9]:[0-5][0-9](\.[0-9]+)?)?$"
13                .Global = False
14            End With
              
              'Reject datetime without time zone, accept datetime with timezone
15            Set RxNoYes = New RegExp
16            With RxNoYes
17                .IgnoreCase = False
18                .Pattern = "^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9](T[0-2][0-9]:[0-5][0-9]:[0-5][0-9](\.[0-9]+)?(Z|((\+|\-)[0-2][0-9]:[0-5][0-9])))?$"
19                .Global = False
20            End With
              
              'Accept datetime, both with and without timezone
21            Set rxYesYes = New RegExp
22            With rxYesYes
23                .IgnoreCase = False
24                .Pattern = "^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9](T[0-2][0-9]:[0-5][0-9]:[0-5][0-9](\.[0-9]+)?((Z|((\+|\-)[0-2][0-9]:[0-5][0-9])))?)?$"
25                .Global = False
26            End With
27            rxExists = True
28        End If
          
29        l = Len(strIn)

30        If l = 10 Then
31            If rxNoNo.Test(strIn) Then
32                y = Left$(strIn, 4)
33                m = Mid$(strIn, 6, 2)
34                d = Mid$(strIn, 9, 2)
                  'Use DateSerial for speed, but carefully
35                If m > 0 And m <= 12 And d > 0 And d <= 28 Then
36                    DtOut = DateSerial(y, m, d)
37                Else
38                    DtOut = CDate(strIn)
39                End If
40                Converted = True
41                Exit Sub
42            End If
43        ElseIf l < 10 Then
44            Converted = False
45            Exit Sub
46        ElseIf l > 40 Then
47            Converted = False
48            Exit Sub
49        End If

50        Converted = False
          
51        If AcceptWithoutTimeZone Then
52            If AcceptWithTimeZone Then
53                If Not rxYesYes.Test(strIn) Then Exit Sub
54            Else
55                If Not RxYesNo.Test(strIn) Then Exit Sub
56            End If
57        Else
58            If AcceptWithTimeZone Then
59                If Not RxNoYes.Test(strIn) Then Exit Sub
60            Else
61                If Not rxNoNo.Test(strIn) Then Exit Sub
62            End If
63        End If
          
          'Replace the "T" separator
64        Mid$(strIn, 11, 1) = " "
          
65        If l = 19 Then
              'Tests show that CDate is faster than DateSerial(Mid$(... + TimeSerial(Mid$(...
66            DtOut = CDate(strIn)
67            Converted = True
68            Exit Sub
69        End If

70        If Right$(strIn, 1) = "Z" Then
71            Sign = 0
72            ZAtEnd = True
73        Else
74            PlusPos = InStr(20, strIn, "+")
75            If PlusPos > 0 Then
76                Sign = 1
77            Else
78                MinusPos = InStr(20, strIn, "-")
79                If MinusPos > 0 Then
80                    Sign = -1
81                End If
82            End If
83        End If

          'Fraction of a second: Val, not CDbl, which reads ".920" with the Windows decimal separator, so fails where
          'that is a comma. The regular expressions above ensure that it is a point followed by digits.
84        If Mid$(strIn, 20, 1) = "." Then 'Have fraction of a second
85            Select Case Sign
                  Case 0
                      'Example: "2021-08-23T08:47:20.920Z"
86                    MilliPart = Val(Mid$(strIn, 20, IIf(ZAtEnd, l - 20, l - 19)))
87                Case 1
                      'Example: "2021-08-23T08:47:20.920+05:00"
88                    MilliPart = Val(Mid$(strIn, 20, PlusPos - 20))
89                Case -1
                      'Example: "2021-08-23T08:47:20.920-05:00"
90                    MilliPart = Val(Mid$(strIn, 20, MinusPos - 20))
91            End Select
92        End If
          
93        LocalTime = CDate(Left$(strIn, 19)) + MilliPart / 86400

          Dim Adjust As Date
94        Select Case Sign
              Case 0
95                DtOut = LocalTime
96                Converted = True
97                Exit Sub
98            Case 1
99                If l <> PlusPos + 5 Then Exit Sub
100               Adjust = CDate(Right$(strIn, 5))
101               DtOut = LocalTime - Adjust
102               Converted = True
103           Case -1
104               If l <> MinusPos + 5 Then Exit Sub
105               Adjust = CDate(Right$(strIn, 5))
106               DtOut = LocalTime + Adjust
107               Converted = True
108       End Select

109       Exit Sub
ErrHandler:
          'Was not recognised as ISO8601 date
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseISO8601
' Purpose    : Test harness for calling from spreadsheets
' -----------------------------------------------------------------------------------------------------------------------
Private Function ParseISO8601(strIn As String) As Variant
          Dim Converted As Boolean
          Dim DtOut As Date

1         On Error GoTo ErrHandler
2         CastISO8601 strIn, DtOut, Converted, True, True

3         If Converted Then
4             ParseISO8601 = DtOut
5         Else
6             ParseISO8601 = "#Not recognised as ISO8601 date!"
7         End If
8         Exit Function
ErrHandler:
9         ReThrow "ParseISO8601", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ISOZSuffix
' Purpose    : The PC's current offset from UTC as ISO 8601 writes it, "Z" or such as "+01:00". Built here, not by
'              Format$, which would write ":" as the Windows time separator.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ISOZSuffix() As String
          Dim Minutes As Long
          Dim TimeZone As Double

1         On Error GoTo ErrHandler
2         TimeZone = GetLocalOffsetToUTC()
3         Minutes = CLng(Abs(TimeZone) * 1440)

4         If Minutes = 0 Then
5             ISOZSuffix = "Z"
6         Else
7             ISOZSuffix = IIf(TimeZone > 0, "+", "-") & Format$(Minutes \ 60, "00") & ":" & Format$(Minutes Mod 60, "00")
8         End If

9         Exit Function
ErrHandler:
10        ReThrow "ISOZSuffix", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : MakeSentinels
' Purpose    : Returns a Dictionary keyed on strings for which if a key to the dictionary is a field of the CSV file then
'              that field should be converted to the associated item value. Handles Booleans, Missings and Excel errors.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub MakeSentinels(ByRef Sentinels As Scripting.Dictionary, ConvertQuoted As Boolean, Delimiter As String, ByRef MaxLength As Long, _
          ByRef AnySentinels As Boolean, ShowBooleansAsBooleans As Boolean, ShowErrorsAsErrors As Boolean, _
          ByRef ShowMissingsAs As Variant, Optional TrueStrings As Variant, Optional FalseStrings As Variant, _
          Optional MissingStrings As Variant)

          Const Err_FalseStrings As String = "FalseStrings must be omitted, or given as a string or an array of " & _
              "strings that represent the Boolean value False"
          Const Err_MissingStrings As String = "MissingStrings must be omitted, or given as a string or an array of " & _
              "strings that represent missing values"
          Const Err_ShowMissings As String = "ShowMissingsAs has an illegal value, such as an array or an object"
          Const Err_TrueStrings As String = "TrueStrings must be omitted, or given as a string or an array of " & _
              "strings that represent the Boolean value True"
          Const Err_TrueStrings2 As String = "TrueStrings has been provided, but type conversion for Booleans is " & _
              "not switched on for any column"
          Const Err_FalseStrings2 As String = "FalseStrings has been provided, but type conversion for Booleans " & _
              "is not switched on for any column"

1         On Error GoTo ErrHandler

2         If IsMissing(ShowMissingsAs) Then
3             ShowMissingsAs = Empty
4         ElseIf TypeOf ShowMissingsAs Is Range Then
5             ShowMissingsAs = ShowMissingsAs.value
6         End If
          
7         Select Case VarType(ShowMissingsAs)
              Case vbEmpty, vbString, vbBoolean, vbError, vbLong, vbInteger, vbSingle, vbDouble
8             Case Else
9                 Throw Err_ShowMissings
10        End Select
          
11        If Not IsMissing(MissingStrings) And Not IsEmpty(MissingStrings) Then
12            AddKeysToDict Sentinels, MissingStrings, ShowMissingsAs, Err_MissingStrings, "MissingString", Delimiter
13        End If

14        If ShowBooleansAsBooleans Then
15            If IsMissing(TrueStrings) Or IsEmpty(TrueStrings) Then
16                AddKeysToDict Sentinels, Array("TRUE", "true", "True"), True, Err_TrueStrings, "TrueString", Delimiter
17            Else
18                AddKeysToDict Sentinels, TrueStrings, True, Err_TrueStrings, "TrueString", Delimiter
19            End If
20            If IsMissing(FalseStrings) Or IsEmpty(FalseStrings) Then
21                AddKeysToDict Sentinels, Array("FALSE", "false", "False"), False, Err_FalseStrings, "FalseString", Delimiter
22            Else
23                AddKeysToDict Sentinels, FalseStrings, False, Err_FalseStrings, "FalseString", Delimiter
24            End If
25        Else
26            If Not (IsMissing(TrueStrings) Or IsEmpty(TrueStrings)) Then
27                Throw Err_TrueStrings2
28            End If
29            If Not (IsMissing(FalseStrings) Or IsEmpty(FalseStrings)) Then
30                Throw Err_FalseStrings2
31            End If
32        End If
          
33        If ShowErrorsAsErrors Then
34            AddKeyToDict Sentinels, "#DIV/0!", CVErr(2007)
35            AddKeyToDict Sentinels, "#NAME?", CVErr(2029)
36            AddKeyToDict Sentinels, "#REF!", CVErr(2023)
37            AddKeyToDict Sentinels, "#NUM!", CVErr(2036)
38            AddKeyToDict Sentinels, "#NULL!", CVErr(2000)
39            AddKeyToDict Sentinels, "#N/A", CVErr(2042)
40            AddKeyToDict Sentinels, "#VALUE!", CVErr(2015)
41            AddKeyToDict Sentinels, "#SPILL!", CVErr(2045)
42            AddKeyToDict Sentinels, "#BLOCKED!", CVErr(2047)
43            AddKeyToDict Sentinels, "#CONNECT!", CVErr(2046)
44            AddKeyToDict Sentinels, "#UNKNOWN!", CVErr(2048)
45            AddKeyToDict Sentinels, "#GETTING_DATA!", CVErr(2043)
46            AddKeyToDict Sentinels, "#FIELD!", CVErr(2049)
47            AddKeyToDict Sentinels, "#CALC!", CVErr(2050)
48        End If

          'Add "quoted versions" of the existing sentinels
49        If ConvertQuoted Then
              Dim i As Long
              Dim items As Variant
              Dim Keys As Variant
              Dim NewKey As String
50            Keys = Sentinels.Keys
51            items = Sentinels.items
52            For i = LBound(Keys) To UBound(Keys)
53                NewKey = DQ & Replace$(Keys(i), DQ, DQ2) & DQ
54                AddKeyToDict Sentinels, NewKey, items(i)
55            Next i
56        End If

          Dim k As Variant
57        MaxLength = 0
58        For Each k In Sentinels.Keys
59            If Len(k) > MaxLength Then MaxLength = Len(k)
60        Next
61        AnySentinels = Sentinels.count > 0

62        Exit Sub
ErrHandler:
63        ReThrow "MakeSentinels", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AddKeysToDict, Sub-routine of MakeSentinels
' Purpose    : Broadcast AddKeyToDict over an array of keys.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub AddKeysToDict(ByRef Sentinels As Scripting.Dictionary, ByVal Keys As Variant, item As Variant, _
          FriendlyErrorString As String, KeyType As String, Delimiter As String)

          Dim i As Long
          Dim j As Long
        
1         On Error GoTo ErrHandler
        
2         If TypeOf Keys Is Range Then
3             Keys = Keys.value
4         End If
          
5         If VarType(Keys) = vbString Then
6             If InStr(Keys, ",") > 0 Then
7                 Keys = VBA.Split(Keys, ",")
8             End If
9         End If
          
10        Select Case NumDimensions(Keys)
              Case 0
11                ValidateSentinel Keys, KeyType, Delimiter, FriendlyErrorString
12                AddKeyToDict Sentinels, Keys, item, FriendlyErrorString
13            Case 1
14                For i = LBound(Keys) To UBound(Keys)
15                    ValidateSentinel Keys(i), KeyType, Delimiter, FriendlyErrorString
16                    AddKeyToDict Sentinels, Keys(i), item, FriendlyErrorString
17                Next i
18            Case 2
19                For i = LBound(Keys, 1) To UBound(Keys, 1)
20                    For j = LBound(Keys, 2) To UBound(Keys, 2)
21                        ValidateSentinel Keys(i, j), KeyType, Delimiter, FriendlyErrorString
22                        AddKeyToDict Sentinels, Keys(i, j), item, FriendlyErrorString
23                    Next j
24                Next i
25            Case Else
26                Throw FriendlyErrorString
27        End Select
28        Exit Sub
ErrHandler:
29        ReThrow "AddKeysToDict", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ValidateSentinel, Sub-routine of AddKeysToDict
' Purpose    : Check that one of the TrueStrings, FalseStrings or MissingStrings is a string, then that it can be a field
'              of the file. The type is checked first, so that the error says what is wrong with the argument.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ValidateSentinel(Key As Variant, KeyType As String, Delimiter As String, FriendlyErrorString As String)
1         On Error GoTo ErrHandler
2         If VarType(Key) <> vbString Then Throw FriendlyErrorString & ", but " & DescribeArg(Key) & " is not a string"
3         ValidateCSVField CStr(Key), KeyType, Delimiter
4         Exit Sub
ErrHandler:
5         ReThrow "ValidateSentinel", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AddKeyToDict, Sub-routine of MakeSentinels
' Purpose    : Wrap .Add method to have more helpful error message if things go awry.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub AddKeyToDict(ByRef Sentinels As Scripting.Dictionary, Key As Variant, item As Variant, _
          Optional FriendlyErrorString As String)

          Dim FoundRepeated As Boolean

1         On Error GoTo ErrHandler

2         If VarType(Key) <> vbString Then Throw FriendlyErrorString & ", but " & DescribeArg(Key) & " is not a string"
          
3         If Len(Key) = 0 Then Exit Sub
          
4         If Not Sentinels.Exists(Key) Then
5             Sentinels.Add Key, item
6         Else
7             FoundRepeated = True
8             If VarType(item) = VarType(Sentinels.item(Key)) Then
9                 If item = Sentinels.item(Key) Then
10                    FoundRepeated = False
11                End If
12            End If
13        End If
          
14        If FoundRepeated Then
15            Throw "There is a conflicting definition of what the string '" & Key & _
                  "' should be converted to, both the " & TypeName(item) & " value '" & ValueText(item) & _
                  "' and the " & TypeName(Sentinels.item(Key)) & " value '" & ValueText(Sentinels.item(Key)) & _
                  "' have been specified. Please check the TrueStrings, FalseStrings and MissingStrings arguments"
16        End If

17        Exit Sub
ErrHandler:
18        ReThrow "AddKeyToDict", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ValueText, Sub-routine of AddKeyToDict
' Purpose    : CStr, except of an error value, which CStr can't convert: its text, such as #N/A.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ValueText(x As Variant) As String
1         If VarType(x) = vbError Then
2             ValueText = MakeEncoder(vbNullString, vbNullString).item(x)
3         Else
4             ValueText = CStr(x)
5         End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseTextFile
' Purpose    : Convert a text file to a 2-dim array with one column, one line of file to one element of array, works for
'              files with any style of line endings - Windows, Mac, Unix, or a mixture of line endings.
' Parameters :
'  FileNameOrContents : FileName or CSV-style string.
'  isFile             : If True then fist argument is the name of a file, else it's a CSV-style string.
'  CharSet            : Used only if useADODB is True and isFile is True.
'  SkipToLine         : Return starts at this line of the file.
'  NumLinesToReturn   : This many lines are returned. Pass zero for all lines from SkipToLine.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ParseTextFile(FileNameOrContents As String, isFile As Boolean, _
          CharSet As String, SkipToLine As Long, NumLinesToReturn As Long, _
          CallingFromWorksheet As Boolean) As Variant

          Const Err_FileEmpty As String = "File is empty"
          Dim Buffer As String
          Dim BufferUpdatedTo As Long
          Dim FoundCR As Boolean
          Dim HaveReachedSkipToLine As Boolean
          Dim i As Long 'Index to read from Buffer
          Dim j As Long 'Index to write to Starts, Lengths
          Dim Err_StringTooLong As String
          Dim Lengths() As Long
          Dim MSLIA As Long
          Dim NumLinesFound As Long
          Dim NumLinesInFile As Long
          Dim PosCR As Long
          Dim PosLF As Long
          Dim ReturnArray() As String
          Dim SearchFor() As String
          Dim Starts() As Long
          Dim Stream As Object
          Dim Streaming As Boolean
          Dim Tmp As Long
          Dim Which As Long

1         On Error GoTo ErrHandler
          
2         If isFile Then

3             Set Stream = CreateObject("ADODB.Stream")
4             Stream.CharSet = CharSet
5             Stream.Open
6             Stream.LoadFromFile FileNameOrContents
7             If Stream.EOS Then Throw Err_FileEmpty
          
8             If NumLinesToReturn = 0 Then
9                 ReadAllFromStream Stream, Buffer
10                Streaming = False
11            Else
12                GetMoreFromStream Stream, vbNullString, vbNullString, Buffer, BufferUpdatedTo
13                Streaming = True
14            End If
15        Else
16            Buffer = FileNameOrContents
17            Streaming = False
18        End If
             
19        If Streaming Then
20            ReDim SearchFor(1 To 2)
21            SearchFor(1) = vbLf
22            SearchFor(2) = vbCr
23        End If

24        ReDim Starts(1 To 8): ReDim Lengths(1 To 8)
          
25        If Not Streaming Then
              'Ensure Buffer terminates with vbCrLf
26            If Right$(Buffer, 1) <> vbCr And Right$(Buffer, 1) <> vbLf Then
27                Buffer = Buffer & vbCrLf
28            ElseIf Right$(Buffer, 1) = vbCr Then
29                Buffer = Buffer & vbLf
30            End If
31            BufferUpdatedTo = Len(Buffer)
32        End If
          
33        NumLinesFound = 0
34        i = 0: j = 1
          
35        Starts(1) = i + 1
36        If SkipToLine = 1 Then HaveReachedSkipToLine = True

37        Do
38            If Not Streaming Then
39                If PosLF <= i Then PosLF = InStr(i + 1, Buffer, vbLf): If PosLF = 0 Then PosLF = BufferUpdatedTo + 1
40                If PosCR <= i Then PosCR = InStr(i + 1, Buffer, vbCr): If PosCR = 0 Then PosCR = BufferUpdatedTo + 1
41                If PosCR < PosLF Then
42                    FoundCR = True
43                    i = PosCR
44                Else
45                    FoundCR = False
46                    i = PosLF
47                End If
48            Else
49                i = SearchInBuffer(SearchFor, i + 1, Stream, vbNullString, _
                      vbNullString, Which, Buffer, BufferUpdatedTo)
50                FoundCR = (Which = 2)
51            End If

52            If i >= BufferUpdatedTo + 1 Then
53                Exit Do
54            End If

55            If j + 1 > UBound(Starts) Then
56                ReDim Preserve Starts(1 To UBound(Starts) * 2)
57                ReDim Preserve Lengths(1 To UBound(Lengths) * 2)
58            End If

59            Lengths(j) = i - Starts(j)
60            If FoundCR Then
61                If Mid$(Buffer, i + 1, 1) = vbLf Then
                      'Ending is Windows rather than Mac or Unix.
62                    i = i + 1
63                End If
64            End If
                          
65            Starts(j + 1) = i + 1
                          
66            j = j + 1
67            NumLinesFound = NumLinesFound + 1
68            If Not HaveReachedSkipToLine Then
69                If NumLinesFound = SkipToLine - 1 Then
70                    HaveReachedSkipToLine = True
71                    Tmp = Starts(j)
72                    ReDim Starts(1 To 8): ReDim Lengths(1 To 8)
73                    j = 1: NumLinesFound = 0
74                    Starts(1) = Tmp
75                End If
76            ElseIf NumLinesToReturn > 0 Then
77                If NumLinesFound = NumLinesToReturn Then
78                    Exit Do
79                End If
80            End If
81        Loop
         
          'Once SkipToLine is reached, NumLinesFound counts only the lines from there on.
82        If HaveReachedSkipToLine Then
83            NumLinesInFile = SkipToLine - 1 + NumLinesFound
84        Else
85            NumLinesInFile = NumLinesFound
86        End If
87        If SkipToLine > NumLinesInFile Then
88            If NumLinesToReturn = 0 Then 'Attempting to read from SkipToLine to the end of the file, but that would _
                                            be zero or a negative number of rows. So throw an error.
                                   
89                Throw "SkipToLine (" & CStr(SkipToLine) & ") exceeds the number of lines in the file (" & _
                      CStr(NumLinesInFile) & ")"
90            Else
                  'Attempting to read a set number of rows, function will return an array of null strings
91                NumLinesFound = 0
92            End If
93        End If
94        If NumLinesToReturn = 0 Then NumLinesToReturn = NumLinesFound

95        ReDim ReturnArray(1 To NumLinesToReturn, 1 To 1)
96        MSLIA = MaxStringLengthInArray()
97        For i = 1 To MinLngs(NumLinesToReturn, NumLinesFound)
98            If CallingFromWorksheet Then
99                If Lengths(i) > MSLIA Then
100                   Err_StringTooLong = "Line " & Format$(i, "#,###") & " of the file is of length " & Format$(Lengths(i), "###,###")
101                   If MSLIA >= 32767 Then
102                       Err_StringTooLong = Err_StringTooLong & ". Excel cells cannot contain strings longer than " & Format$(MSLIA, "####,####")
103                   Else
104                       Err_StringTooLong = Err_StringTooLong & _
                              ". An array containing a string longer than " & Format$(MSLIA, "###,###") & _
                              " cannot be returned from VBA to an Excel worksheet"
105                   End If
106                   Throw Err_StringTooLong
107               End If
108           End If
109           ReturnArray(i, 1) = Mid$(Buffer, Starts(i), Lengths(i))
110       Next i

111       ParseTextFile = ReturnArray

112       Exit Function
ErrHandler:
113       ReThrow "ParseTextFile", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CSVWrite
' Purpose   : Writes Data to a CSV file, overwriting any existing file, and returns FileName; or, if
'             FileName is omitted, returns Data as CSV text. If it fails, returns an error string starting
'             with # and ending with !.
' Arguments
' Data      : The data to write: an array, a range or a single value. Elements may be strings, numbers,
'             dates, Booleans, Empty, Excel errors or Null (written as `NULL`). Errors are written with
'             their English names, such as `#N/A`. A one-dimensional array is written as a single column.
'             Call CSVWrite with no arguments to see which version you have (the add-in or the VBA module,
'             and its version number) and the address of this documentation.
' FileName  : The full name of the file to write, including the path. Any existing file is overwritten. If
'             omitted, CSVWrite returns the CSV text instead of writing a file.
' QuoteAllStrings: How strings are quoted. Other values (numbers, dates, Booleans and errors) are never
'             quoted.
'             1) `TRUE` (the default): every string is quoted.
'             2) `FALSE`: only strings containing Delimiter, a double quote, a line feed or a carriage
'             return are quoted.
'             3) `"Raw"`: no string is quoted, and double quotes are not doubled, so the file may not be
'             valid CSV.
'
'             With `TRUE` or `FALSE`, double quotes within strings are doubled.
' DateFormat: The format for dates without a time, as a VBA `Format` string. Defaults to `yyyy-mm-dd`, which
'             `ISO` also means. Dates with a time use DateTimeFormat.
' DateTimeFormat: The format for dates with a time. Defaults to `ISO`, which writes `yyyy-mm-ddThh:mm:ss`,
'             plus the milliseconds if they aren't zero, as in `2021-08-23T08:47:20.920`. `ISOZ` is the
'             same, followed by the PC's offset from UTC at the time CSVWrite runs, such as `+01:00` for
'             British summer time. That one offset is added to every date and time, and the times aren't
'             converted. So if you write in July, a January time also gets `+01:00`, although Britain is
'             then on UTC. Otherwise, a VBA `Format` string, such as `dd-mmm-yyyy hh:mm`. For fractions of
'             a second, put `.0`, `.00` or `.000` after `ss`, as in `yyyy-mm-dd hh:mm:ss.000`. Those digits
'             are written correctly, though VBA's own `Format` writes them as zeros.
' Delimiter : The string that separates fields. Defaults to a comma, or to a semicolon where the Windows
'             decimal separator is a comma. It may have several characters, but cannot start with a double
'             quote, line feed or carriage return.
'
'             Numbers are written with the Windows decimal separator and are not quoted, so the delimiter
'             cannot start with that separator.
' Encoding  : `ANSI` (the default); `UTF-8` or `UTF-16`, written with a byte order mark; or `UTF-8NOBOM` or
'             `UTF-16NOBOM`, without one. With `ANSI`, Data must contain only characters in the system's
'             ANSI code page (Windows-1252 on Western-locale PCs), or CSVWrite returns an error.
' EOL       : The line ending: `Windows` (CR LF), `Unix` (LF) or `Mac` (CR); `CRLF`, `LF`, `CR` or the
'             characters themselves also work. Defaults to `Windows` when writing a file and `Unix` when
'             returning text. Every line, including the last, ends with it.
' TrueString: How `TRUE` is written. Defaults to `True`. It must not be empty, contain Delimiter or a line
'             break, or look like a number or a date, and may contain double quotes only at its start and
'             end.
' FalseString: How `FALSE` is written. Defaults to `False`. It must not be empty, contain Delimiter or a
'             line break, or look like a number or a date, and may contain double quotes only at its start
'             and end.
'
' Notes     : See also companion function CSVRead.
'
'             For discussion of the CSV format see
'             https://tools.ietf.org/html/rfc4180#section-2
' -----------------------------------------------------------------------------------------------------------------------
Public Function CSVWrite(Optional ByVal Data As Variant, Optional ByVal FileName As Variant = "", _
          Optional ByVal QuoteAllStrings As Variant = True, Optional ByVal DateFormat As Variant = "YYYY-MM-DD", _
          Optional ByVal DateTimeFormat As Variant = "ISO", Optional ByVal Delimiter As Variant = "", _
          Optional ByVal Encoding As Variant = "ANSI", Optional ByVal EOL As Variant = "", _
          Optional ByVal TrueString As Variant = "True", Optional ByVal FalseString As Variant = "False") As String
Attribute CSVWrite.VB_Description = "Writes Data to a CSV file, overwriting any existing file, and returns FileName; or, if FileName is omitted, returns Data as CSV text. If it fails, returns an error string starting with # and ending with !."
Attribute CSVWrite.VB_ProcData.VB_Invoke_Func = " \n14"

          'As in CSVRead, the arguments that must be strings are declared as Variant and checked here, so that one
          'of the wrong type gives an error that names it, rather than Excel's #VALUE!.
          Dim strFileName As String
          Dim strDateFormat As String
          Dim strDateTimeFormat As String
          Dim strDelimiter As String
          Dim strEncoding As String
          Dim strEOL As String
          Dim strTrueString As String
          Dim strFalseString As String

          'CSVWrite() says which version this is. Only an omitted Data: a blank cell is written.
          If IsOmitted(Data) Then
              CSVWrite = VersionLine()
              Exit Function
          End If

1         On Error GoTo ErrHandler
2         strFileName = ArgToString(FileName, "FileName")
3         strDateFormat = ArgToString(DateFormat, "DateFormat")
4         strDateTimeFormat = ArgToString(DateTimeFormat, "DateTimeFormat")
5         strDelimiter = ArgToString(Delimiter, "Delimiter")
6         strEncoding = ArgToString(Encoding, "Encoding")
7         strEOL = ArgToString(EOL, "EOL")
8         strTrueString = ArgToString(TrueString, "TrueString")
9         strFalseString = ArgToString(FalseString, "FalseString")

10        CSVWrite = CSVWriteCore(Data, strFileName, QuoteAllStrings, strDateFormat, strDateTimeFormat, strDelimiter, _
              strEncoding, strEOL, strTrueString, strFalseString)

11        Exit Function
ErrHandler:
12        CSVWrite = ReThrow("CSVWrite", Err, m_ErrorStyle = es_ReturnString)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CSVWriteCore
' Purpose   : The body of CSVWrite, which has converted the arguments that must be strings.
' -----------------------------------------------------------------------------------------------------------------------
Private Function CSVWriteCore(ByVal Data As Variant, ByVal FileName As String, _
          ByVal QuoteAllStrings As Variant, ByVal DateFormat As String, _
          ByVal DateTimeFormat As String, ByVal Delimiter As String, _
          ByVal Encoding As String, ByVal EOL As String, _
          ByVal TrueString As String, ByVal FalseString As String) As String

          Const Err_Delimiter2 As String = "Delimiter cannot start with a " & _
              "double quote, line feed or carriage return"
              
          Const Err_Dimensions As String = "Data has more than two dimensions, which is not supported"
          
          Dim Encoder As Scripting.Dictionary
          Dim EOLIsWindows As Boolean
          Dim FileContents As String
          Dim FracDigits As Long
          Dim i As Long
          Dim IsISO As Boolean
          Dim ISOSuffix As String
          Dim j As Long
          Dim Lines() As String
          Dim OneLine() As String
          Dim QuoteComplexStrings As Boolean
          Dim QuoteSimpleStrings As Boolean
          Dim WriteToFile As Boolean

1         On Error GoTo ErrHandler
          
2         WriteToFile = Len(FileName) > 0
                    
          'Numbers are written with the Windows decimal separator, so the default Delimiter is comma, or semicolon
          'where that separator is a comma; and a Delimiter starting with it would make the file ambiguous (and
          'CSVRead refuses a DecimalSeparator equal to the first character of Delimiter).
3         If Len(Delimiter) = 0 Then
4             If SystemDecimalSeparator() = "," Then Delimiter = ";" Else Delimiter = ","
5         End If
6         If Left$(Delimiter, 1) = DQ Or Left$(Delimiter, 1) = vbLf Or Left$(Delimiter, 1) = vbCr Then
7             Throw Err_Delimiter2
8         End If
9         If Left$(Delimiter, 1) = SystemDecimalSeparator() Then
10            Throw "Delimiter cannot start with '" & SystemDecimalSeparator() & _
                  "', the Windows decimal separator, which numbers are written with"
11        End If
          
12        ParseQuoteAllStrings QuoteAllStrings, QuoteSimpleStrings, QuoteComplexStrings
          
13        ValidateTrueAndFalseStrings TrueString, FalseString, Delimiter

14        WriteToFile = Len(FileName) > 0

15        If EOL = vbNullString Then
16            If WriteToFile Then
17                EOL = vbCrLf
18            Else
19                EOL = vbLf
20            End If
21        End If

22        EOL = OStoEOL(EOL, "EOL")
23        EOLIsWindows = EOL = vbCrLf
          
24        If DateFormat = "" Or UCase(DateFormat) = "ISO" Then
              'Avoid DateFormat being the null string as that would make CSVWrite's _
               behaviour depend on Windows locale (via calls to Format$ in function Encode).
25            DateFormat = "yyyy-mm-dd"
26        End If
          
          'ISO and ISOZ: the text is built by EncodeDate, with milliseconds when they aren't zero, and ISOZ's offset
          'from UTC as ISOSuffix. DateTimeFormat is then used only for dates before 1900, with the colons escaped, else
          'Format$ would write the Windows time separator.
27        Select Case UCase$(DateTimeFormat)
              Case "ISO", ""
28                DateTimeFormat = "yyyy-mm-ddThh\:mm\:ss"
29                IsISO = True
30            Case "ISOZ"
31                DateTimeFormat = "yyyy-mm-ddThh\:mm\:ss"
32                IsISO = True
33                ISOSuffix = ISOZSuffix()
34        End Select
          'A custom format may have .0, .00 or .000 after the seconds, written by EncodeDate
35        If Not IsISO Then FracDigits = FractionOfSecond(DateTimeFormat)

36        If TypeOf Data Is Range Then
              'Preserve elements of type Date by using .Value, not .Value2, but not the Currency elements .Value
              'gives for some currency formats - see RangeValueForWrite
37            Data = RangeValueForWrite(Data)
38        End If
39        Select Case NumDimensions(Data)
              Case 0
                  Dim Tmp() As Variant
40                ReDim Tmp(1 To 1, 1 To 1)
41                Tmp(1, 1) = Data
42                Data = Tmp
43            Case 1
                  'An empty array, such as Array(): no lines, so "" (or an empty file)
44                If UBound(Data) < LBound(Data) Then GoTo WriteOrReturn
45                ReDim Tmp(LBound(Data) To UBound(Data), 1 To 1)
46                For i = LBound(Data) To UBound(Data)
47                    Tmp(i, 1) = Data(i)
48                Next i
49                Data = Tmp
50            Case Is > 2
51                Throw Err_Dimensions
52        End Select

53        Set Encoder = MakeEncoder(TrueString, FalseString)

54        ReDim OneLine(LBound(Data, 2) To UBound(Data, 2))
55        ReDim Lines(LBound(Data) To UBound(Data) + 1) 'add one to ensure that result has a terminating EOL
        
56        For i = LBound(Data) To UBound(Data)
57            For j = LBound(Data, 2) To UBound(Data, 2)
58                OneLine(j) = Encode(Data(i, j), QuoteSimpleStrings, QuoteComplexStrings, DateFormat, DateTimeFormat, _
                      IsISO, ISOSuffix, FracDigits, Delimiter, Encoder)
59            Next j
60            Lines(i) = VBA.Join(OneLine, Delimiter)
61        Next i
62        FileContents = VBA.Join(Lines, EOL)
          
WriteOrReturn:
63        If WriteToFile Then
64            CSVWriteCore = SaveTextFile(FileName, FileContents, Encoding)
65        Else
66            If Len(FileContents) > MaxStringLengthInArray() Then
67                If IsWorksheetCall() Then
68                    Throw "Cannot return string of length " & Format$(CStr(Len(FileContents)), "#,###") & _
                          " to a cell of an Excel worksheet"
69                End If
70            End If
71            CSVWriteCore = FileContents
72        End If
          
73        Exit Function
ErrHandler:
74        CSVWriteCore = ReThrow("CSVWrite", Err, m_ErrorStyle = es_ReturnString)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : RangeValueForWrite
' Purpose    : Returns R.Value, so that cells holding dates are Dates, except that cells which .Value returns as
'              Currency (as it does for some currency number formats, such as pounds sterling) take their value from
'              .Value2 instead: Currency has only four decimal places, so 1.23456789 would be written as 1.2346.
' -----------------------------------------------------------------------------------------------------------------------
Private Function RangeValueForWrite(R As Variant) As Variant
          Dim GotValue2 As Boolean
          Dim i As Long
          Dim j As Long
          Dim Result As Variant
          Dim Value2 As Variant

1         On Error GoTo ErrHandler
2         Result = R.value
3         If IsArray(Result) Then
4             For i = LBound(Result, 1) To UBound(Result, 1)
5                 For j = LBound(Result, 2) To UBound(Result, 2)
6                     If VarType(Result(i, j)) = vbCurrency Then
7                         If Not GotValue2 Then
8                             Value2 = R.Value2
9                             GotValue2 = True
10                        End If
11                        Result(i, j) = Value2(i, j)
12                    End If
13                Next j
14            Next i
15        ElseIf VarType(Result) = vbCurrency Then
16            Result = R.Value2
17        End If
18        RangeValueForWrite = Result
19        Exit Function
ErrHandler:
20        ReThrow "RangeValueForWrite", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SaveTextFile
' Author     : Philip Swannell
' Date       : 28-Nov-2022
' Purpose    : Save a text file, overwriting any existing file of the same name. For ANSI encoding uses
'              Scripting.FileStream so that an error occurs if FileContents contains unsupported characters. Alternative
'              would be to use ADODB.Stream with CharSet = "windows-1252" but in that case unsupported characters get
'              written to file as question marks, resulting in loss of data.
' -----------------------------------------------------------------------------------------------------------------------
Private Function SaveTextFile(FileName As String, FileContents As String, Encoding As String)

          Const adModeReadWrite = 3
          Const adSaveCreateOverWrite = 2
          Const adTypeBinary = 1
          Const adTypeText = 2
          Dim BOMLength As Long
          Dim CharSet As String
          Dim iStr As Object
          Dim oStr As Object
          Dim Stream As Object
                    
          Const Err_Encoding As String = "Encoding must be ""ANSI"" (the default), ""UTF-8"", ""UTF-16"", ""UTF-8NOBOM"" or ""UTF-16NOBOM"""

1         On Error GoTo ErrHandler
          'Ignore hyphens and spaces
2         Select Case UCase$(Replace$(Replace$(Encoding, "-", vbNullString), " ", vbNullString))
              Case "UTF8", "UTF16", "UTF8BOM", "UTF16BOM"
3                 Set Stream = CreateObject("ADODB.Stream")
4                 CharSet = IIf(InStr(Encoding, "8") > 0, "utf-8", "utf-16")
5                 Stream.Open
6                 Stream.Type = adTypeText
7                 Stream.CharSet = CharSet
8                 Stream.WriteText FileContents
9                 Stream.SaveToFile FileName, adSaveCreateOverWrite
10                Stream.Close: Set Stream = Nothing
11                SaveTextFile = FileName

12            Case "UTF8NOBOM", "UTF16NOBOM"
                  ' Adapted from https://stackoverflow.com/questions/52339439/how-to-create-utf-16-file-in-vbscript

13                If InStr(Encoding, "8") > 0 Then
14                    CharSet = "utf-8"
15                    BOMLength = 3
16                Else
17                    CharSet = "utf-16"
18                    BOMLength = 2
19                End If

20                Set iStr = CreateObject("ADODB.Stream")
21                Set oStr = CreateObject("ADODB.Stream")

                  ' one stream for converting the text to UTF bytes
22                iStr.Mode = adModeReadWrite
23                iStr.Type = adTypeText
24                iStr.CharSet = CharSet
25                iStr.Open
26                iStr.WriteText FileContents

                  ' one steam to write bytes to a file
27                oStr.Mode = adModeReadWrite
28                oStr.Type = adTypeBinary
29                oStr.Open

                  ' switch first stream to binary mode and skip BOM
30                iStr.Position = 0
31                iStr.Type = adTypeBinary
32                iStr.Position = BOMLength

                  ' write remaining bytes to file and clean up
33                oStr.Write iStr.Read
34                oStr.SaveToFile FileName, adSaveCreateOverWrite
35                oStr.Close
36                iStr.Close
37                SaveTextFile = FileName

38            Case "ANSI", ""
                  'FileSystemObject would silently replace characters that the ANSI code page lacks (e.g. Greek beta by
                  'German sharp s), so check first: converting to the code page and back changes such characters.
                  Dim RoundTripped As String
                  Dim k As Long
39                RoundTripped = StrConv(StrConv(FileContents, vbFromUnicode), vbUnicode)
40                If RoundTripped <> FileContents Then
41                    For k = 1 To Len(FileContents)
42                        If Mid$(RoundTripped, k, 1) <> Mid$(FileContents, k, 1) Then Exit For
43                    Next k
44                    Throw "Data contains characters that the Windows ANSI code page (" & CStr(AnsiCodePage()) & _
                          ") lacks (first found is '" & Mid$(FileContents, k, 1) & "' with unicode character code " & _
                          AscW(Mid$(FileContents, k, 1)) & "). Try calling CSVWrite with argument Encoding as ""UTF-8"" or ""UTF-16"""
45                End If
46                If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
                  Dim ED As String
                  Dim EN As Long
47                On Error Resume Next
48                Set Stream = m_FSO.CreateTextFile(FileName, True, False)
49                EN = Err.Number: ED = Err.Description
50                On Error GoTo ErrHandler
51                If EN <> 0 Then Throw "Error '" & ED & "' when attempting to create file '" + FileName + "'"
52                Stream.Write FileContents
53                Stream.Close: Set Stream = Nothing
54                SaveTextFile = FileName
55            Case Else
56                Throw Err_Encoding
57        End Select

58        Exit Function
ErrHandler:
59        If Not Stream Is Nothing Then
60            Stream.Close
61            Set Stream = Nothing
62        End If
63        ReThrow "SaveTextFile", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ValidateTrueAndFalseStrings
' Purpose    : Stop the user from making bad choices for either TrueString or FalseString, e.g: strings that would be
'              interpreted as (the wrong) Boolean, or as numbers, dates or empties, strings containing line feed
'              characters, containing the delimiter etc.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ValidateTrueAndFalseStrings(TrueString As String, FalseString As String, Delimiter As String)
             
1         On Error GoTo ErrHandler
2         If LCase$(TrueString) = "true" Then
3             If LCase$(FalseString) = "false" Then
4                 Exit Function
5             End If
6         End If
          
7         If LCase$(TrueString) = "false" Then Throw "TrueString cannot take the value '" & TrueString & "'"
8         If LCase$(FalseString) = "true" Then Throw "FalseString cannot take the value '" & FalseString & "'"

9         If TrueString = FalseString Then
10            Throw "Got '" & TrueString & "' for both TrueString and FalseString, but these cannot be equal to one another"
11        End If
          
12        ValidateBooleanRepresentation TrueString, "TrueString", Delimiter
13        ValidateBooleanRepresentation FalseString, "FalseString", Delimiter

14        Exit Function
ErrHandler:
15        ReThrow "ValidateTrueAndFalseStrings", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SystemDateSeparator
' Author     : Philip Swannell
' Date       : 26-Jun-2024
' Purpose    : Returns the system date separator, and works in VBA for Word, Powerpoint etc., hence not calling
'              Application.International(xlDateSeparator) which is Excel specific.
' -----------------------------------------------------------------------------------------------------------------------
Private Function SystemDateSeparator()
          Static Sep As String
1         If Sep = "" Then
              Dim shell As Object
2             Set shell = CreateObject("WScript.Shell")
3             Sep = shell.RegRead("HKCU\Control Panel\International\sDate")
4         End If
5         SystemDateSeparator = Sep
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AnsiCodePage
' Purpose    : The Windows ANSI code page, such as 1252 on Western-locale PCs: what Encoding "ANSI" means, for CSVRead
'              and CSVWrite. (CSVWrite's StrConv and FileSystemObject use it without being told.)
' -----------------------------------------------------------------------------------------------------------------------
Private Function AnsiCodePage() As Long
          Static CP As Long
1         If CP = 0 Then
              Dim shell As Object
2             Set shell = CreateObject("WScript.Shell")
3             CP = CLng(shell.RegRead("HKLM\SYSTEM\CurrentControlSet\Control\Nls\CodePage\ACP"))
4         End If
5         AnsiCodePage = CP
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AnsiCharSet
' Purpose    : The ADODB.Stream CharSet for the Windows ANSI code page. The common code pages by name (the names under
'              HKEY_CLASSES_ROOT\MIME\Database\Charset in the registry); for others, the name the registry gives the
'              code page under HKEY_CLASSES_ROOT\MIME\Database\Codepage. Not that name for all: for 1252 it is
'              iso-8859-1, a different character set.
' -----------------------------------------------------------------------------------------------------------------------
Private Function AnsiCharSet() As String
          Dim CP As Long
          Dim Res As String
          Dim shell As Object
1         CP = AnsiCodePage()
2         Select Case CP
              Case 874, 1250 To 1258
3                 Res = "windows-" & CStr(CP)
4             Case 932
5                 Res = "shift_jis"
6             Case 936
7                 Res = "gb2312"
8             Case 949
9                 Res = "ks_c_5601-1987"
10            Case 950
11                Res = "big5"
12            Case 65001
13                Res = "utf-8"
14            Case Else
15                Set shell = CreateObject("WScript.Shell")
16                On Error Resume Next
17                Res = shell.RegRead("HKCR\MIME\Database\Codepage\" & CStr(CP) & "\WebCharset")
18                If Res = vbNullString Then Res = shell.RegRead("HKCR\MIME\Database\Codepage\" & CStr(CP) & "\BodyCharset")
19                On Error GoTo 0
20                If Res = vbNullString Then Res = "windows-" & CStr(CP)
21        End Select
22        AnsiCharSet = Res
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : SystemDecimalSeparator
' Author     : Philip Swannell
' Date       : 26-Jun-2024
' Purpose    : Returns the system decimal separator, and works in VBA for Word, Powerpoint etc., hence not calling
'              Application.DecimalSeparator which is Excel specific.
' -----------------------------------------------------------------------------------------------------------------------
Private Function SystemDecimalSeparator()
          Static Sep As String
1         If Sep = "" Then
              Dim shell As Object
2             Set shell = CreateObject("WScript.Shell")
3             Sep = shell.RegRead("HKCU\Control Panel\International\sDecimal")
4         End If
5         SystemDecimalSeparator = Sep
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ValidateBooleanRepresentation
' Purpose    : Stop the user from making bad choices for either TrueString or FalseString, e.g: strings that would be
'              interpreted as (the wrong) Boolean, or as numbers, dates or empties, strings containing line feed
'              characters, containing the delimiter etc.
' Parameters :
'  strValue : The string chosen e.g. "TRUE" or "VRAI" or "Yes"
'  strName  : Either the string "TrueString" or the string "FalseString", used for error message generation
'  Delimiter: The delimiter character used in the file.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ValidateBooleanRepresentation(strValue As String, strName As String, Delimiter As String)
          
          Dim Converted As Boolean
          Dim DateSeparator As Variant
          Dim DQCount As Long
          Dim DtOut As Date
          Dim i As Long
          Dim SysDateSeparator As String
              
1         On Error GoTo ErrHandler
2         SysDateSeparator = SystemDateSeparator()

3         If strValue = "" Then Throw strName & " cannot be the zero-length string"

4         If InStr(strValue, vbLf) > 0 Then Throw strName & " contains a line feed character (ascii 10), which is not permitted"
5         If InStr(strValue, vbCr) > 0 Then Throw strName & " contains a carriage return character (ascii 13), which is not permitted"
6         If InStr(strValue, Delimiter) > 0 Then Throw strName & " contains Delimiter '" & Delimiter & "' which is not permitted"
7         If InStr(strValue, DQ) > 0 Then
8             DQCount = Len(strValue) - Len(Replace$(strValue, DQ, vbNullString))
9             If DQCount <> 2 Or Left$(strValue, 1) <> DQ Or Right$(strValue, 1) <> DQ Then
10                Throw "When " & strName & " contains any double quote characters they must be at the start, the end and nowhere else"
11            End If
12        End If
              
13        If IsNumeric(strValue) Then Throw "Got '" & strValue & "' as " & strName & " but that's not valid because it represents a number"
              
14        For i = 0 To 2
15            For Each DateSeparator In Array("/", "-", " ")
16                Converted = False
17                CastToDate strValue, DtOut, i, _
                      CStr(DateSeparator), SysDateSeparator, Converted
18                If Converted Then
19                    Throw "Got '" & strValue & "' as " & _
                          strName & " but that's not valid because it represents a date"
20                End If
21            Next
22        Next

23        Exit Function
ErrHandler:
24        ReThrow "ValidateBooleanRepresentation", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ValidateCSVField
' Purpose    : Throw an error if FieldValue could not be a field of a CSV file, e.g. contains a line feed character but
'              does not start and end with double quotes.
' Parameters :
'  FieldValue : The field value to be validated
'  FieldName  : The name of the field - used for constructing the error description
'  Delimiter: The delimiter in use in the CSV
' -----------------------------------------------------------------------------------------------------------------------
Private Sub ValidateCSVField(FieldValue As String, FieldName As String, Delimiter As String)

          Dim DQsGood As Boolean
          Dim HasCR As Boolean
          Dim HasDelim As Boolean
          Dim HasDQ As Boolean
          Dim HasLF As Boolean
          Dim InnerPart As String

1         On Error GoTo ErrHandler
2         If Len(Delimiter) > 0 Then
3             HasDelim = InStr(FieldValue, Delimiter) > 0
4         End If
5         HasCR = InStr(FieldValue, vbCr) > 0
6         HasLF = InStr(FieldValue, vbLf) > 0
7         HasDQ = InStr(FieldValue, DQ) > 0

8         If Not (HasDelim Or HasCR Or HasLF Or HasDQ) Then
9             Exit Sub
10        End If

11        If HasDQ Then
12            DQsGood = True
13            If Left$(FieldValue, 1) <> DQ Then
14                DQsGood = False
15            ElseIf Right$(FieldValue, 1) <> DQ Then
16                DQsGood = False
17            Else
18                If Len(FieldValue) < 2 Then
19                    DQsGood = False
20                Else
21                    InnerPart = Mid$(FieldValue, 2, Len(FieldValue) - 2)
22                    If InStr(InnerPart, DQ) > 0 Then
23                        If Len(Replace$(InnerPart, DQ & DQ, "")) <> Len(Replace$(InnerPart, DQ, "")) Then
24                            DQsGood = False
25                        End If
26                    End If
27                End If
28            End If
29        End If

30        If HasCR Or HasLF Or HasDelim Or HasDQ Then
31            If Not DQsGood Then
32                Throw "Got '" & Replace$(Replace$(FieldValue, vbCr, "<CR>"), vbLf, "<LF>") & "' as " & _
                      FieldName & ", but that cannot be a field in a CSV file, since it is not correctly quoted"
33            End If
34        End If

35        Exit Sub
ErrHandler:
36        ReThrow "ValidateCSVField", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : OStoEOL
' Purpose    : Convert text describing an operating system to the end-of-line marker employed. Note that "Mac" converts
'              to vbCr but Apple operating systems since OSX use vbLf, matching Unix.
' -----------------------------------------------------------------------------------------------------------------------
Private Function OStoEOL(OS As String, ArgName As String) As String

          Const Err_Invalid As String = " must be one of ""Windows"", ""Unix"" or ""Mac"", or the associated end of line characters"

1         On Error GoTo ErrHandler
2         Select Case LCase$(OS)
              Case "windows", vbCrLf, "crlf"
3                 OStoEOL = vbCrLf
4             Case "unix", "linux", vbLf, "lf"
5                 OStoEOL = vbLf
6             Case "mac", vbCr, "cr"
7                 OStoEOL = vbCr
8             Case Else
9                 Throw ArgName & Err_Invalid
10        End Select

11        Exit Function
ErrHandler:
12        ReThrow "OStoEOL", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : MakeEncoder
' Author     : Philip Swannell
' Date       : 26-Nov-2022
' Purpose    : Returns a Dictionary for use in method Encode and which contains (as keys) the sentinel values (Booleans,
'              null, errors) and (as values) the strings to which those sentinels are converted.
'              This arrangement means that Excel errors are converted to their English-language representation even when
'              the Excel display language is not Excel.
' -----------------------------------------------------------------------------------------------------------------------
Private Function MakeEncoder(TrueString As String, FalseString As String) As Scripting.Dictionary

          Dim d As New Scripting.Dictionary
1         On Error GoTo ErrHandler
2         d.Add True, TrueString
3         d.Add False, FalseString
4         d.Add Null, "NULL"
5         d.Add CVErr(2000), "#NULL!"
6         d.Add CVErr(2007), "#DIV/0!"
7         d.Add CVErr(2015), "#VALUE!"
8         d.Add CVErr(2023), "#REF!"
9         d.Add CVErr(2029), "#NAME?"
10        d.Add CVErr(2036), "#NUM!"
11        d.Add CVErr(2042), "#N/A"
12        d.Add CVErr(2043), "#GETTING_DATA!"
13        d.Add CVErr(2045), "#SPILL!"
14        d.Add CVErr(2046), "#CONNECT!"
15        d.Add CVErr(2047), "#BLOCKED!"
16        d.Add CVErr(2048), "#UNKNOWN!"
17        d.Add CVErr(2049), "#FIELD!"
18        d.Add CVErr(2050), "#CALC!"
19        Set MakeEncoder = d

20        Exit Function
ErrHandler:
21        ReThrow "MakeEncoder", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Encode
' Purpose    : Encode arbitrary value as a string, sub-routine of CSVWrite.
' -----------------------------------------------------------------------------------------------------------------------
Private Function Encode(ByVal x As Variant, QuoteSimpleStrings As Boolean, QuoteComplexStrings As Boolean, DateFormat As String, _
          DateTimeFormat As String, IsISO As Boolean, ISOSuffix As String, FracDigits As Long, Delim As String, _
          Encoder As Scripting.Dictionary) As String
          
1         On Error GoTo ErrHandler
2         Select Case VarType(x)

              Case vbString
                  'We do not handle case QuoteSimpleStrings = TRUE and QuoteComplexStrings = FALSE as that case is never encountered
3                 If Not QuoteComplexStrings Then
4                     Encode = x
5                 ElseIf InStr(x, DQ) > 0 Then
6                     Encode = DQ & Replace$(x, DQ, DQ2) & DQ
7                 ElseIf QuoteSimpleStrings Then
8                     Encode = DQ & x & DQ
9                 ElseIf InStr(x, vbCr) > 0 Then
10                    Encode = DQ & x & DQ
11                ElseIf InStr(x, vbLf) > 0 Then
12                    Encode = DQ & x & DQ
13                ElseIf InStr(x, Delim) > 0 Then
14                    Encode = DQ & x & DQ
15                Else
16                    Encode = x
17                End If
18            Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbEmpty, 20 '20 = vbLongLong - not available on 32 bit.
19                Encode = CStr(x)
20            Case vbBoolean, vbError, vbNull
21                Encode = Encoder(x)
22            Case vbDate
23                Encode = EncodeDate(CDbl(x), DateFormat, DateTimeFormat, IsISO, ISOSuffix, FracDigits)
24            Case Else
25                Throw "Cannot convert variant of type " & TypeName(x) & " to String"
26        End Select
27        Exit Function
ErrHandler:
28        ReThrow "Encode", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : EncodeDate
' Purpose    : Sub-routine of Encode, for a date. The date is first rounded to the nearest millisecond, so a date within
'              half a millisecond of midnight (such as one from floating-point arithmetic) is one without a time, as the
'              C# add-in writes it (.NET rounds dates from VBA to the millisecond). With DateTimeFormat ISO or ISOZ
'              (IsISO) the text is built here, not by Format$, which has no milliseconds and writes ":" as the Windows
'              time separator: hh:mm:ss, then .fff if the milliseconds aren't zero, then ISOSuffix (ISOZ's offset).
'              With FracDigits (1 to 3) the custom DateTimeFormat has a placeholder, Chr$(1), for that many digits of
'              the second (see FractionOfSecond): the date is rounded to them, Format$ writes the whole seconds and
'              the digits replace the placeholder.
' -----------------------------------------------------------------------------------------------------------------------
Private Function EncodeDate(ByVal d As Double, DateFormat As String, DateTimeFormat As String, IsISO As Boolean, _
          ISOSuffix As String, FracDigits As Long) As String
          Const MsPerDay As Double = 86400000#
          Dim Days As Double
          Dim Fraction As Double
          Dim MsOfDay As Long
          Dim UnitsPerSecond As Double
          Dim Seconds As Double
          Dim TotalMs As Double
          Dim Units As Double

1         On Error GoTo ErrHandler
2         If d < 0 Then
              'Before 30-Dec-1899, where the time is the fraction with the opposite sign: as before, unrounded
3             If CLng(d) = d Then
4                 EncodeDate = Format$(d, DateFormat)
5             Else
6                 EncodeDate = Replace(Format$(d, DateTimeFormat), Chr$(1), String$(FracDigits, "0")) & ISOSuffix
7             End If
8             Exit Function
9         End If

10        TotalMs = Int(d * MsPerDay + 0.5)
11        Days = Int(TotalMs / MsPerDay)
12        MsOfDay = CLng(TotalMs - Days * MsPerDay)
13        If MsOfDay < 0 Then
14            Days = Days - 1
15            MsOfDay = MsOfDay + MsPerDay
16        ElseIf MsOfDay >= MsPerDay Then
17            Days = Days + 1
18            MsOfDay = MsOfDay - MsPerDay
19        End If

20        If MsOfDay = 0 Then
21            EncodeDate = Format$(CDate(Days), DateFormat)
22        ElseIf IsISO Then
23            EncodeDate = Format$(CDate(Days), "yyyy-mm-dd") & "T" & Format$(MsOfDay \ 3600000, "00") & ":" & _
                  Format$((MsOfDay \ 60000) Mod 60, "00") & ":" & Format$((MsOfDay \ 1000) Mod 60, "00")
24            If MsOfDay Mod 1000 <> 0 Then EncodeDate = EncodeDate & "." & Format$(MsOfDay Mod 1000, "000")
25            EncodeDate = EncodeDate & ISOSuffix
26        ElseIf FracDigits = 0 Then
27            EncodeDate = Format$(CDate(TotalMs / MsPerDay), DateTimeFormat)
28        Else
29            UnitsPerSecond = 10 ^ FracDigits
30            Units = Int(d * 86400# * UnitsPerSecond + 0.5)
31            Seconds = Int(Units / UnitsPerSecond)
32            Fraction = Units - Seconds * UnitsPerSecond
33            If Fraction < 0 Then
34                Seconds = Seconds - 1
35                Fraction = Fraction + UnitsPerSecond
36            ElseIf Fraction >= UnitsPerSecond Then
37                Seconds = Seconds + 1
38                Fraction = Fraction - UnitsPerSecond
39            End If
40            EncodeDate = Replace(Format$(CDate(Seconds / 86400#), DateTimeFormat), Chr$(1), _
                  Format$(Fraction, String$(FracDigits, "0")))
41        End If

42        Exit Function
ErrHandler:
43        ReThrow "EncodeDate", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : FractionOfSecond
' Purpose    : For a custom DateTimeFormat: if the seconds (ss) are followed by .0, .00 or .000, returns that number of
'              digits and replaces them in Fmt by a literal placeholder, Chr$(1), which EncodeDate replaces with the
'              digits; else returns 0. (Format$ itself rounds to the whole second and writes the zeros as they are.)
' -----------------------------------------------------------------------------------------------------------------------
Private Function FractionOfSecond(ByRef Fmt As String) As Long
          Dim k As Long
          Dim p As Long

1         p = InStr(1, Fmt, "ss.0", vbTextCompare)
2         If p = 0 Then Exit Function
3         k = 1
4         Do While k < 4 And Mid$(Fmt, p + 3 + k, 1) = "0"
5             k = k + 1
6         Loop
7         If k > 3 Then Exit Function 'Four or more zeros: left to Format$
8         Fmt = Left$(Fmt, p + 1) & DQ & "." & Chr$(1) & DQ & Mid$(Fmt, p + 3 + k)
9         FractionOfSecond = k
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : MaxStringLengthInArray
' Purpose    : Different versions of Excel have different limits for the longest string that can be an element of an
'              array passed from a VBA UDF back to Excel. I believe the limit is 255 for Excel 2013 and earlier
'              and 32,767 later versions of Excel including Excel 365.
' -----------------------------------------------------------------------------------------------------------------------
Private Function MaxStringLengthInArray() As Long
          Static Res As Long
1         If Res = 0 Then
2             Select Case Val(Application.Version)
                  Case Is <= 15 'Excel 2013 and earlier
3                     Res = 255
4                 Case Else
5                     Res = 32767
6             End Select
7         End If
8         MaxStringLengthInArray = Res
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Download
' Purpose   : Downloads bits from the Internet and saves them to a file.
'             See https://msdn.microsoft.com/en-us/library/ms775123(v=vs.85).aspx
' -----------------------------------------------------------------------------------------------------------------------
Private Function Download(URLAddress As String, ByVal FileName As String) As String
          Dim EN As Long
          Dim ErrString As String
          Dim Res As Long
          Dim TargetFolder As String

1         On Error GoTo ErrHandler
          
2         TargetFolder = FileFromPath(FileName, False)
3         CreatePath TargetFolder
4         If FileExists(FileName) Then
5             On Error Resume Next
6             FileDelete FileName
7             EN = Err.Number
8             On Error GoTo ErrHandler
9             If EN <> 0 Then
10                Throw "Cannot download from URL '" & URLAddress & "' because target file '" & FileName & _
                      "' already exists and cannot be deleted. Is the target file open in a program such as Excel?"
11            End If
12        End If
          
13        Res = URLDownloadToFile(0, URLAddress, FileName, 0, 0)
14        If Res <> 0 Then
15            ErrString = ParseDownloadError(CLng(Res))
16            Throw "Windows API function URLDownloadToFile returned error code " & CStr(Res) & _
                  " with description '" & ErrString & "'"
17        End If
18        If Not FileExists(FileName) Then Throw "Windows API function URLDownloadToFile did not report an error, " & _
              "but appears to have not successfuly downloaded a file from " & URLAddress & " to " & FileName
              
19        Download = FileName

20        Exit Function
ErrHandler:
21        ReThrow "Download", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ParseDownloadError, sub of Download
'              https://www.vbforums.com/showthread.php?882757-URLDownloadToFile-error-codes
' -----------------------------------------------------------------------------------------------------------------------
Private Function ParseDownloadError(ErrNum As Long) As String
          Dim ErrString As String
1         Select Case ErrNum
              Case &H80004004
2                 ErrString = "Aborted"
3             Case &H800C0001
4                 ErrString = "Destination File Exists"
5             Case &H800C0002
6                 ErrString = "Invalid Url"
7             Case &H800C0003
8                 ErrString = "No Session"
9             Case &H800C0004
10                ErrString = "Cannot Connect"
11            Case &H800C0005
12                ErrString = "Resource Not Found"
13            Case &H800C0006
14                ErrString = "Object Not Found"
15            Case &H800C0007
16                ErrString = "Data Not Available"
17            Case &H800C0008
18                ErrString = "Download Failure"
19            Case &H800C0009
20                ErrString = "Authentication Required"
21            Case &H800C000A
22                ErrString = "No Valid Media"
23            Case &H800C000B
24                ErrString = "Connection Timeout"
25            Case &H800C000C
26                ErrString = "Invalid Request"
27            Case &H800C000D
28                ErrString = "Unknown Protocol"
29            Case &H800C000E
30                ErrString = "Security Problem"
31            Case &H800C000F
32                ErrString = "Cannot Load Data"
33            Case &H800C0010
34                ErrString = "Cannot Instantiate Object"
35            Case &H800C0014
36                ErrString = "Redirect Failed"
37            Case &H800C0015
38                ErrString = "Redirect To Dir"
39            Case &H800C0016
40                ErrString = "Cannot Lock Request"
41            Case Else
42                ErrString = "Unknown"
43        End Select
44        ParseDownloadError = ErrString
End Function

Private Function GetFileSize(FilePath As String)

1         On Error GoTo ErrHandler1
2         If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
3         GetFileSize = m_FSO.GetFile(FilePath).Size

4         On Error GoTo ErrHandler2
5         If GetFileSize >= (2 ^ 31) Then
6             Throw "File is too large. It is " & Format(GetFileSize, "###,###") & _
                  " bytes, which exceeds the maximum allowed size of " & Format((2 ^ 31) - 1, "###,###")
7         End If
8         Exit Function

ErrHandler1:
9         Throw "Could not find file '" & FilePath & "'"

ErrHandler2:
10        ReThrow "GetFileSize", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : FileExists
' Purpose    : Returns True if FileName exists on disk, False o.w.
' -----------------------------------------------------------------------------------------------------------------------
Private Function FileExists(FileName As String) As Boolean
          Dim f As Scripting.File
1         On Error GoTo ErrHandler
2         If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
3         Set f = m_FSO.GetFile(FileName)
4         FileExists = True
5         Exit Function
ErrHandler:
6         FileExists = False
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : FolderExists
' Purpose   : Returns True or False. Does not matter if FolderPath has a terminating backslash or not.
' -----------------------------------------------------------------------------------------------------------------------
Private Function FolderExists(FolderPath As String) As Boolean
          Dim f As Scripting.Folder
          
1         On Error GoTo ErrHandler
2         If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
          
3         Set f = m_FSO.GetFolder(FolderPath)
4         FolderExists = True
5         Exit Function
ErrHandler:
6         FolderExists = False
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : FileDelete
' Purpose    : Delete a file, returns True or error string.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub FileDelete(FileName As String)
          Dim f As Scripting.File
1         On Error GoTo ErrHandler

2         If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject
3         Set f = m_FSO.GetFile(FileName)
4         f.Delete

5         Exit Sub
ErrHandler:
6         ReThrow "FileDelete", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : CreatePath
' Purpose   : Creates a folder on disk. FolderPath can be passed in as C:\This\That\TheOther even if the
'             folder C:\This does not yet exist. If successful returns the name of the
'             folder. If not successful throws an error.
' Arguments
' FolderPath: Path of the folder to be created. For example C:\temp\My_New_Folder. It does not matter if
'             this path has a terminating backslash or not.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub CreatePath(ByVal FolderPath As String)

          Dim f As Scripting.Folder
          Dim i As Long
          Dim ParentFolderName As String
          Dim ThisFolderName As String

1         On Error GoTo ErrHandler

2         If m_FSO Is Nothing Then Set m_FSO = New Scripting.FileSystemObject

3         If Left$(FolderPath, 2) = "\\" Then
4         ElseIf Mid$(FolderPath, 2, 2) <> ":\" Or _
              Asc(UCase$(Left$(FolderPath, 1))) < 65 Or _
              Asc(UCase$(Left$(FolderPath, 1))) > 90 Then
5             Throw "First three characters of FolderPath must give drive letter followed by "":\"" or else be""\\"" for " & _
                  "UNC folder name"
6         End If

7         FolderPath = Replace$(FolderPath, "/", "\")

8         If Right$(FolderPath, 1) <> "\" Then
9             FolderPath = FolderPath & "\"
10        End If

11        If FolderExists(FolderPath) Then
12            GoTo EarlyExit
13        End If

          'Go back until we find parent folder that does exist
14        For i = Len(FolderPath) - 1 To 3 Step -1
15            If Mid$(FolderPath, i, 1) = "\" Then
16                If FolderExists(Left$(FolderPath, i)) Then
17                    Set f = m_FSO.GetFolder(Left$(FolderPath, i))
18                    ParentFolderName = Left$(FolderPath, i)
19                    Exit For
20                End If
21            End If
22        Next i

23        If f Is Nothing Then Throw "Cannot create folder " & Left$(FolderPath, 3)

          'now add folders one level at a time
24        For i = Len(ParentFolderName) + 1 To Len(FolderPath)
25            If Mid$(FolderPath, i, 1) = "\" Then
                  
26                ThisFolderName = Mid$(FolderPath, InStrRev(FolderPath, "\", i - 1) + 1, _
                      i - 1 - InStrRev(FolderPath, "\", i - 1))
27                f.SubFolders.Add ThisFolderName
28                Set f = m_FSO.GetFolder(Left$(FolderPath, i))
29            End If
30        Next i

EarlyExit:
31        Set f = m_FSO.GetFolder(FolderPath)
32        Set f = Nothing

33        Exit Sub
ErrHandler:
34        ReThrow "CreatePath", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : FileFromPath
' Purpose    : Split file-with-path to file name (if ReturnFileName is True) or path otherwise.
' -----------------------------------------------------------------------------------------------------------------------
Private Function FileFromPath(FullFileName As String, Optional ReturnFileName As Boolean = True) As Variant
          Dim SlashPos As Long
          Dim SlashPos2 As Long

1         On Error GoTo ErrHandler

2         SlashPos = InStrRev(FullFileName, "\")
3         SlashPos2 = InStrRev(FullFileName, "/")
4         If SlashPos2 > SlashPos Then SlashPos = SlashPos2
5         If SlashPos = 0 Then Throw "Neither '\' nor '/' found"

6         If ReturnFileName Then
7             FileFromPath = Mid$(FullFileName, SlashPos + 1)
8         Else
9             FileFromPath = Left$(FullFileName, SlashPos - 1)
10        End If

11        Exit Function
ErrHandler:
12        ReThrow "FileFromPath", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : NumDimensions
' Purpose   : Returns the number of dimensions in an array variable, or 0 if the variable
'             is not an array.
' -----------------------------------------------------------------------------------------------------------------------
Private Function NumDimensions(x As Variant) As Long
          Dim i As Long
          Dim y As Long
1         If Not IsArray(x) Then
2             NumDimensions = 0
3             Exit Function
4         Else
5             On Error GoTo ExitPoint
6             i = 1
7             Do While True
8                 y = LBound(x, i)
9                 i = i + 1
10            Loop
11        End If
ExitPoint:
12        NumDimensions = i - 1
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : OneDArrayToTwoDArray
' Purpose    : Convert 1-d array of 2-element 1-d arrays into a 1-based, two-column, 2-d array.
' -----------------------------------------------------------------------------------------------------------------------
Private Function OneDArrayToTwoDArray(x As Variant) As Variant
          Const Err_1DArray As String = "If ConvertTypes is given as a 1-dimensional array, each element must " & _
              "be a 1-dimensional array with two elements"

          Dim i As Long
          Dim k As Long
          Dim TwoDArray() As Variant
          
1         On Error GoTo ErrHandler
2         ReDim TwoDArray(1 To UBound(x) - LBound(x) + 1, 1 To 2)
3         For i = LBound(x) To UBound(x)
4             k = k + 1
5             If Not IsArray(x(i)) Then Throw Err_1DArray
6             If NumDimensions(x(i)) <> 1 Then Throw Err_1DArray
7             If UBound(x(i)) - LBound(x(i)) <> 1 Then Throw Err_1DArray
8             TwoDArray(k, 1) = x(i)(LBound(x(i)))
9             TwoDArray(k, 2) = x(i)(1 + LBound(x(i)))
10        Next i
11        OneDArrayToTwoDArray = TwoDArray
12        Exit Function
ErrHandler:
13        ReThrow "OneDArrayToTwoDArray", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : GetLocalOffsetToUTC
' Purpose    : Get the PC's offset to UTC.
' See "gogeek"'s post at
' https://stackoverflow.com/questions/1600875/how-to-get-the-current-datetime-in-utc-from-an-excel-vba-macro
' -----------------------------------------------------------------------------------------------------------------------
Private Function GetLocalOffsetToUTC() As Double
          Static dt As Object
          Dim TimeNow As Date
          Dim UTC As Date

1         On Error GoTo ErrHandler
2         If dt Is Nothing Then
3             Set dt = CreateObject("WbemScripting.SWbemDateTime")
4         End If
5         TimeNow = Now()
6         dt.SetVarDate TimeNow
7         UTC = dt.GetVarDate(False)
8         GetLocalOffsetToUTC = Round((TimeNow - UTC) * 96) / 96 'ensure result is exactly a multiple of 15 minutes

9         Exit Function
ErrHandler:
10        ReThrow "GetLocalOffsetToUTC", Err
End Function
' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : FunctionWizardActive
' Purpose    : Test if Excel's Function Wizard is active to allow early exit in slow functions.
' https://stackoverflow.com/questions/20866484/can-i-disable-a-vba-udf-calculation-when-the-insert-function-function-arguments
' -----------------------------------------------------------------------------------------------------------------------
Private Function FunctionWizardActive() As Boolean
          
1         On Error GoTo ErrHandler
2         If Application.Name = "Microsoft Excel" Then
3             If Not Application.CommandBars.item("Standard").Controls.item(1).Enabled Then
4                 FunctionWizardActive = True
5             End If
6         End If

7         Exit Function
ErrHandler:
8         ReThrow "FunctionWizardActive", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : Throw
' Purpose    : Error handling - companion to ReThrow
' Parameters :
'  Description  : Description of what went wrong.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub Throw(ByVal Description As String)
1         Err.Raise vbObjectError + 1, "Throw", Description
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedures : ArgToString, ArgToBoolean, ArgToLong
' Purpose    : Check that an argument of CSVRead or CSVWrite, declared as Variant, has the type it must have, and
'              return it as that type. Unlike VBA, they don't convert between types: a number is not a string, a
'              number or a string is not a Boolean, and a string, a Boolean or a number with a fractional part is not
'              a whole number. Converting would hide mistakes. Empty (such as a blank cell) gives "", False or 0, as
'              an omitted argument gives the default, and a range of one cell gives its value. Otherwise, throw an
'              error that names the argument and says what it is.
' Parameters :
'  Arg      : The argument.
'  ArgName  : Its name, for the error message.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ArgToString(Arg As Variant, ArgName As String) As String
          Dim TheValue As Variant
1         TheValue = ScalarArg(Arg)
2         If VarType(TheValue) = vbString Then
3             ArgToString = TheValue
4         ElseIf Not IsEmpty(TheValue) Then
5             Throw ArgName & " must be a string, but is " & DescribeArg(Arg)
6         End If
End Function

Private Function ArgToBoolean(Arg As Variant, ArgName As String) As Boolean
          Dim TheValue As Variant
1         TheValue = ScalarArg(Arg)
2         If VarType(TheValue) = vbBoolean Then
3             ArgToBoolean = TheValue
4         ElseIf Not IsEmpty(TheValue) Then
5             Throw ArgName & " must be TRUE or FALSE, but is " & DescribeArg(Arg)
6         End If
End Function

Private Function ArgToLong(Arg As Variant, ArgName As String) As Long
          Dim TheValue As Variant
1         TheValue = ScalarArg(Arg)
2         Select Case VarType(TheValue)
              Case vbEmpty
3                 ArgToLong = 0
4             Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
5                 If TheValue <> Fix(TheValue) Then
6                     Throw ArgName & " must be a whole number, but is " & DescribeArg(Arg)
7                 ElseIf TheValue < -2147483648# Or TheValue > 2147483647# Then
8                     Throw ArgName & " must be a whole number between -2,147,483,648 and 2,147,483,647, but is " & _
                          DescribeArg(Arg)
9                 End If
10                ArgToLong = CLng(TheValue)
11            Case Else
12                Throw ArgName & " must be a whole number, but is " & DescribeArg(Arg)
13        End Select
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ScalarArg
' Purpose    : Sub-routine of ArgToString, ArgToBoolean and ArgToLong: the value of a range of one cell, the argument
'              itself if it is not a range, or Null (which none of them accepts) for an array, an object or a range of
'              several cells.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ScalarArg(Arg As Variant) As Variant
1         If IsObject(Arg) Then
2             ScalarArg = Null
3             If TypeOf Arg Is Range Then
4                 If Arg.Cells.CountLarge = 1 Then ScalarArg = Arg.Value2 'Value2: a date as a number, as Excel passes it to the add-in
5             End If
6         ElseIf IsArray(Arg) Then
7             ScalarArg = Null
8         Else
9             ScalarArg = Arg
10        End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : DescribeArg
' Purpose    : Describes an argument for an error message, such as "#NAME?", "the string ""abc""" or "a range of 3
'              cells".
' -----------------------------------------------------------------------------------------------------------------------
Private Function DescribeArg(Arg As Variant) As String
          Const MaxLen As Long = 40
          Dim Encoder As Scripting.Dictionary
          Dim NumCells As Double

1         On Error GoTo ErrHandler
2         If IsObject(Arg) Then
3             If TypeOf Arg Is Range Then
4                 NumCells = Arg.Cells.CountLarge
5                 If NumCells = 1 Then
6                     DescribeArg = DescribeArg(Arg.value)
7                 Else
8                     DescribeArg = "a range of " & Format$(NumCells, "#,##0") & " cells"
9                 End If
10            ElseIf Arg Is Nothing Then
11                DescribeArg = "Nothing"
12            Else
13                DescribeArg = "an object of type " & TypeName(Arg)
14            End If
15        ElseIf IsArray(Arg) Then
16            DescribeArg = "an array"
17        ElseIf IsError(Arg) Then
18            Set Encoder = MakeEncoder("True", "False")
19            If Encoder.Exists(Arg) Then
20                DescribeArg = Encoder.item(Arg)
21            Else
22                DescribeArg = CStr(Arg)
23            End If
24        ElseIf IsNull(Arg) Then
25            DescribeArg = "Null"
26        ElseIf IsEmpty(Arg) Then
27            DescribeArg = "empty"
28        ElseIf VarType(Arg) = vbString Then
29            If Len(Arg) > MaxLen Then
30                DescribeArg = "the string """ & Left$(Arg, MaxLen) & "..."""
31            Else
32                DescribeArg = "the string """ & Arg & """"
33            End If
34        Else
35            DescribeArg = CStr(Arg)
36        End If
37        Exit Function
ErrHandler:
38        DescribeArg = "a value of type " & TypeName(Arg)
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : ReThrow
' Purpose    : Common error handling to be used in the error handler of all methods.
' Parameters :
'  FunctionName: The name of the function from which ReThrow is called, typically in the function's error handler.
'  ReturnString: Pass in True if the method is a "top level" method that's exposed to the user and we wish for the
'                function to return an error string (starts with #, ends with !).
'                Pass in False if we want to (re)throw an error, with annotated Description.
' -----------------------------------------------------------------------------------------------------------------------
Private Function ReThrow(FunctionName As String, Error As ErrObject, Optional ReturnString As Boolean = False)

          Dim ErrorDescription As String
          Dim ErrorNumber As Long
          Dim LineDescription As String
          
1         ErrorDescription = Error.Description
2         ErrorNumber = Error.Number

          'Build up call stack, i.e. annotate error description by prepending #<FunctionName> and appending !
3         If m_ErrorStringsEmbedCallStack Then
4             If Erl = 0 Then
5                 LineDescription = " (line unknown): "
6             Else
7                 LineDescription = " (line " & CStr(Erl) & "): "
8             End If
9         Else
10            LineDescription = ": "
11        End If

12        If ReturnString Or m_ErrorStringsEmbedCallStack Then
13            ErrorDescription = "#" & FunctionName & LineDescription & ErrorDescription & "!"
14        End If

15        If ReturnString Then
16            ReThrow = ErrorDescription
17        Else
18            Err.Raise ErrorNumber, , ErrorDescription
19        End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : ThrowIfError
' Purpose   : In the event of an error, methods intended to be callable from spreadsheets
'             return an error string (starts with "#", ends with "!"). ThrowIfError allows such
'             methods to be used from VBA code while keeping error handling robust
'             MyVariable = ThrowIfError(MyFunctionThatReturnsAStringIfAnErrorHappens(...))
' -----------------------------------------------------------------------------------------------------------------------
Public Function ThrowIfError(Data As Variant) As Variant
1         ThrowIfError = Data
2         If VarType(Data) = vbString Then
3             If Left$(Data, 1) = "#" Then
4                 If Right$(Data, 1) = "!" Then
5                     Throw CStr(Data)
6                 End If
7             End If
8         End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : IsNumber
' Purpose   : Is a singleton a number?
' -----------------------------------------------------------------------------------------------------------------------
Private Function IsNumber(x As Variant) As Boolean
1         Select Case VarType(x)
              Case vbDouble, vbInteger, vbSingle, vbLong ', vbCurrency, vbDecimal
2                 IsNumber = True
3         End Select
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : NCols
' Purpose   : Number of columns in an array. Missing has zero rows, 1-dimensional arrays
'             have one row and the number of columns returned by this function.
' -----------------------------------------------------------------------------------------------------------------------
Private Function NCols(Optional TheArray As Variant) As Long
1         On Error GoTo ErrHandler
2         If TypeOf TheArray Is Range Then
3             NCols = TheArray.Columns.count
4         ElseIf IsMissing(TheArray) Then
5             NCols = 0
6         ElseIf VarType(TheArray) < vbArray Then
7             NCols = 1
8         Else
9             Select Case NumDimensions(TheArray)
                  Case 1
10                    NCols = UBound(TheArray, 1) - LBound(TheArray, 1) + 1
11                Case Else
12                    NCols = UBound(TheArray, 2) - LBound(TheArray, 2) + 1
13            End Select
14        End If

15        Exit Function
ErrHandler:
16        ReThrow "NCols", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : NRows
' Purpose   : Number of rows in an array. Missing has zero rows, 1-dimensional arrays have one row.
' -----------------------------------------------------------------------------------------------------------------------
Private Function NRows(Optional TheArray As Variant) As Long
1         On Error GoTo ErrHandler
2         If TypeOf TheArray Is Range Then
3             NRows = TheArray.Rows.count
4         ElseIf IsMissing(TheArray) Then
5             NRows = 0
6         ElseIf VarType(TheArray) < vbArray Then
7             NRows = 1
8         Else
9             Select Case NumDimensions(TheArray)
                  Case 1
10                    NRows = 1
11                Case Else
12                    NRows = UBound(TheArray, 1) - LBound(TheArray, 1) + 1
13            End Select
14        End If

15        Exit Function
ErrHandler:
16        ReThrow "NRows", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Transpose
' Purpose   : Returns the transpose of an array.
' Arguments
' TheArray  : An array of arbitrary values.
'             Return is always 1-based, even when input is zero-based.
' -----------------------------------------------------------------------------------------------------------------------
Private Function Transpose(TheArray As Variant) As Variant
          Dim Co As Long
          Dim i As Long
          Dim j As Long
          Dim m As Long
          Dim n As Long
          Dim Result As Variant
          Dim Ro As Long
1         On Error GoTo ErrHandler
2         Force2DArrayR TheArray, n, m
3         Ro = LBound(TheArray, 1) - 1
4         Co = LBound(TheArray, 2) - 1
5         ReDim Result(1 To m, 1 To n)
6         For i = 1 To n
7             For j = 1 To m
8                 Result(j, i) = TheArray(i + Ro, j + Co)
9             Next j
10        Next i
11        Transpose = Result
12        Exit Function
ErrHandler:
13        ReThrow "Transpose", Err
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Force2DArray
' Purpose   : In-place amendment of singletons and one-dimensional arrays to two dimensions.
'             singletons and 1-d arrays are returned as 2-d 1-based arrays. Leaves two
'             two dimensional arrays untouched (i.e. a zero-based 2-d array will be left as zero-based).
'             See also Force2DArrayR that also handles Range objects.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub Force2DArray(ByRef TheArray As Variant, Optional ByRef NR As Long, Optional ByRef NC As Long)
          Dim TwoDArray As Variant

1         On Error GoTo ErrHandler

2         Select Case NumDimensions(TheArray)
              Case 0
3                 ReDim TwoDArray(1 To 1, 1 To 1)
4                 TwoDArray(1, 1) = TheArray
5                 TheArray = TwoDArray
6                 NR = 1: NC = 1
7             Case 1
                  Dim i As Long
                  Dim LB As Long
8                 LB = LBound(TheArray, 1)
9                 NR = 1: NC = UBound(TheArray, 1) - LB + 1
10                ReDim TwoDArray(1 To 1, 1 To NC)
11                For i = 1 To UBound(TheArray, 1) - LBound(TheArray) + 1
12                    TwoDArray(1, i) = TheArray(LB + i - 1)
13                Next i
14                TheArray = TwoDArray
15            Case 2
16                NR = UBound(TheArray, 1) - LBound(TheArray, 1) + 1
17                NC = UBound(TheArray, 2) - LBound(TheArray, 2) + 1
                  'Nothing to do
18            Case Else
19                Throw "Cannot convert array of dimension greater than two"
20        End Select

21        Exit Sub
ErrHandler:
22        ReThrow "Force2DArray", Err
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure : Force2DArrayR
' Purpose   : When writing functions to be called from sheets, we often don't want to process
'             the inputs as Range objects, but instead as Arrays. This method converts the
'             input into a 2-dimensional 1-based array (even if it's a single cell or single row of cells)
' -----------------------------------------------------------------------------------------------------------------------
Private Sub Force2DArrayR(ByRef RangeOrArray As Variant, Optional ByRef NR As Long, Optional ByRef NC As Long)
1         If (TypeOf RangeOrArray Is Range) Then RangeOrArray = RangeOrArray.Value2
2         Force2DArray RangeOrArray, NR, NC
End Sub

Private Function MaxLngs(x As Long, y As Long) As Long
1         If x > y Then
2             MaxLngs = x
3         Else
4             MaxLngs = y
5         End If
End Function

Private Function MinLngs(x As Long, y As Long) As Long
1         If x > y Then
2             MinLngs = y
3         Else
4             MinLngs = x
5         End If
End Function

Private Function IsOneAndZero(a As Variant, b As Variant) As Boolean
1         If IsNumber(a) Then
2             If a = 1 Then
3                 If IsNumber(b) Then
4                     If b = 0 Then
5                         IsOneAndZero = True
6                     End If
7                 End If
8             End If
9         End If
End Function

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : AmendSkipToColAndNumCols
' Author     : Philip Swannell
' Date       : 06-Feb-2023
' Purpose    : Check arguments SkipToCol and NumCols and if necessary convert them from String to Long, by matching into
'              the header row of the file.
' -----------------------------------------------------------------------------------------------------------------------
Private Sub AmendSkipToColAndNumCols(ByVal FileName As String, ByRef SkipToCol As Variant, ByRef NumCols As Variant, _
          Optional ByVal Delimiter As Variant, Optional ByVal IgnoreRepeated As Boolean, Optional ByVal Comment As String, _
          Optional ByVal IgnoreEmptyLines As Boolean, Optional ByVal HeaderRowNum As Long, Optional ByVal Encoding As Variant)
                
          Const Err_BadInput = " must be a positive integer or a string matching a header in the file"
          Dim Headers As Variant
          Dim i As Long
          Dim origSkipToCol As String
          Dim ReadFile As Boolean
          Dim RealHeaderRowNum As Long
                               
1         On Error GoTo ErrHandler
          
          'Treat Empty (such as a blank cell) as missing argument would be treated
2         If IsEmpty(SkipToCol) Then SkipToCol = 1
3         If IsEmpty(NumCols) Then NumCols = 0
          
4         If IsNumber(SkipToCol) Then
5             If SkipToCol <> CLng(SkipToCol) Or SkipToCol < 1 Then
6                 Throw "SkipToCol" & Err_BadInput & ", but is " & DescribeArg(SkipToCol)
7             End If
8         ElseIf VarType(SkipToCol) = vbString Then
9             ReadFile = True
10        ElseIf VarType(SkipToCol) <> vbString Then
11            Throw "SkipToCol" & Err_BadInput & ", but is " & DescribeArg(SkipToCol)
12        End If
          
13        If IsNumber(NumCols) Then
14            If NumCols <> CLng(NumCols) Or NumCols < 0 Then
15                Throw "NumCols" & Err_BadInput & ", but is " & DescribeArg(NumCols)
16            End If
17        ElseIf VarType(NumCols) = vbString Then
18            ReadFile = True
19        ElseIf VarType(NumCols) <> vbString Then
20            Throw "NumCols" & Err_BadInput & ", but is " & DescribeArg(NumCols)
21        End If
          
22        If Not ReadFile Then Exit Sub
          
23        Headers = ThrowIfError(CSVRead(FileName, False, Delimiter, IgnoreRepeated, , Comment, IgnoreEmptyLines, , _
              HeaderRowNum, 1, 1, 0, , , , , Encoding))
24        RealHeaderRowNum = IIf(HeaderRowNum = 0, 1, HeaderRowNum)
25        If VarType(SkipToCol) = vbString Then
26            origSkipToCol = SkipToCol
27            For i = 1 To NCols(Headers)
28                If Headers(1, i) = SkipToCol Then
29                    SkipToCol = i
30                    Exit For
31                End If
32            Next i
33            If VarType(SkipToCol) = vbString Then Throw "Argument SkipToCol was given as the string '" & SkipToCol & _
                  "', but that cannot be found in the header row (row " & RealHeaderRowNum & ") of the file."
34        End If

35        If VarType(NumCols) = vbString Then
36            For i = 1 To NCols(Headers)
37                If Headers(1, i) = NumCols Then
38                    If i >= SkipToCol Then
39                        NumCols = i - SkipToCol + 1
40                    Else
41                        NumCols = SkipToCol - i + 1
42                        SkipToCol = i
43                    End If
44                    Exit For
45                End If
46            Next i
47            If VarType(NumCols) = vbString Then Throw "Argument NumCols was given as the string '" & NumCols & _
                  "', but that cannot be found in the header row (row " & RealHeaderRowNum & ") of the file."
48        End If

49        Exit Sub
ErrHandler:
50        ReThrow "AmendSkipToColAndNumCols", Err
End Sub

Private Sub ParseQuoteAllStrings(QuoteAllStrings, ByRef QuoteSimpleStrings As Boolean, QuoteComplexStrings As Boolean)

          Const Err_QuoteAllStrings = "QuoteAllStrings must be TRUE (quote all strings in Data), FALSE (quote only strings containing delimiter, double quote, line feed or carriage return) or ""Raw"" (no strings are quoted)"

1         If VarType(QuoteAllStrings) = vbBoolean Then
2             If QuoteAllStrings Then
3                 QuoteSimpleStrings = True
4                 QuoteComplexStrings = True
5             Else
6                 QuoteSimpleStrings = False
7                 QuoteComplexStrings = True
8             End If
9         ElseIf VarType(QuoteAllStrings) = vbString Then
10            If StrComp(QuoteAllStrings, "Raw", vbTextCompare) = 0 Then
11                QuoteSimpleStrings = False
12                QuoteComplexStrings = False
13            Else
14                Throw Err_QuoteAllStrings
15            End If
16        Else
17            Throw Err_QuoteAllStrings
18        End If
End Sub

' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : RegisterCSVRead
' Purpose    : Register the function CSVRead with the Excel function wizard, with a link to its documentation as
'              "Help on this function". Suggest this function is called from a WorkBook_Open event.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub RegisterCSVRead()
          Const Description As String = "Returns the contents of a CSV file, a file at a URL, or a string of CSV text, " & _
              "as an array."
          Dim ArgDescs() As String

1         On Error GoTo ErrHandler

2         ReDim ArgDescs(1 To 19)
3         ArgDescs(1) = "The full name of the file, including the path; or the URL of a file (http:// or https://); or a " & _
              "string of CSV text. If omitted, returns the version and the documentation's address."
4         ArgDescs(2) = "Letters from NDBETQK: N numbers, D dates, B Booleans, E Excel errors, T trim spaces, Q convert " & _
              "quoted fields too, K keep quotes. TRUE = NDB; FALSE (the default) = none. Or an array pairing " & _
              "columns with letters."
5         ArgDescs(3) = "The delimiter. If omitted, the first comma, tab, semicolon, colon or pipe outside quotes in the " & _
              "first 10,000 characters, else comma. FALSE returns the file's lines, one per element, as a text " & _
              "editor shows them."
6         ArgDescs(4) = "TRUE to ignore delimiters at the start or end of a line or straight after another delimiter, as " & _
              "in fixed-width files padded with delimiters. Defaults to FALSE."
7         ArgDescs(5) = "The format of dates in the file, for ConvertTypes D: Y-M-D (the default), D-M-Y or M-D-Y, with " & _
              "-, / or a space. Or ISO for ISO 8601 dates-with-time without a time zone, or ISOZ for those with " & _
              "one (returned in UTC)."
8         ArgDescs(6) = "Lines that start with this string are skipped."
9         ArgDescs(7) = "TRUE to skip empty lines. If FALSE (the default), each empty line gives a row of ShowMissingsAs " & _
              "values."
10        ArgDescs(8) = "The row that contains headers, or 0 (the default) for none. Header fields are trimmed but not " & _
              "type-converted. SkipToRow defaults to the row after it."
11        ArgDescs(9) = "The first row to return. Defaults to HeaderRowNum + 1. Lines skipped by Comment or " & _
              "IgnoreEmptyLines are not counted as rows."
12        ArgDescs(10) = "The first column to return: a number, or a string matching a header (in row HeaderRowNum, or " & _
              "row 1 if that is 0). Defaults to 1."
13        ArgDescs(11) = "The number of rows to return. If omitted or 0, all rows from SkipToRow to the end of the file. " & _
              "If the file has fewer, the return is padded with ShowMissingsAs."
14        ArgDescs(12) = "The number of columns to return, or a header (as for SkipToCol) to return up to that column. " & _
              "If omitted or 0, all columns from SkipToCol. If the file has fewer, the return is padded with " & _
              "ShowMissingsAs."
15        ArgDescs(13) = "For ConvertTypes B: the strings that mean TRUE, as a string (comma-separated for several), an " & _
              "array or a range. Defaults to TRUE, True and true."
16        ArgDescs(14) = "For ConvertTypes B: the strings that mean FALSE, as a string (comma-separated for several), an " & _
              "array or a range. Defaults to FALSE, False and false."
17        ArgDescs(15) = "The strings that mean a missing value, as a string (comma-separated for several), an array or " & _
              "a range. Matching fields, like empty fields, are returned as ShowMissingsAs."
18        ArgDescs(16) = "The value returned for missing fields, and as padding for short lines and for NumRows or " & _
              "NumCols beyond the file. Defaults to the empty string in a worksheet formula, Empty from VBA; " & _
              "#N/A is a common alternative."
19        ArgDescs(17) = "ASCII, ANSI, UTF-8 or UTF-16. Usually best omitted: UTF-8 and UTF-16 files are recognised by " & _
              "their byte order mark, and other files are read as ANSI."
20        ArgDescs(18) = "The decimal point used in the file's numbers, such as a comma in 3,14. Defaults to the Windows " & _
              "regional setting."
21        ArgDescs(19) = "For use from VBA only: receives the header row."
22        If Application.Name = "Microsoft Excel" Then
              Dim o As Object
23            Set o = Application
24            o.MacroOptions "CSVRead", Description, , , , , , , 0, "https://pgs62.github.io/VBA-CSV/stable/csvread/", ArgDescs
25        End If
26        Exit Sub

ErrHandler:
27        Debug.Print "Warning: Registration of function CSVRead failed with error: " & Err.Description
End Sub
' -----------------------------------------------------------------------------------------------------------------------
' Procedure  : RegisterCSVWrite
' Purpose    : Register the function CSVWrite with the Excel function wizard, with a link to its documentation as
'              "Help on this function". Suggest this function is called from a WorkBook_Open event.
' -----------------------------------------------------------------------------------------------------------------------
Public Sub RegisterCSVWrite()
          Const Description As String = "Writes Data to a CSV file, overwriting any existing file, and returns FileName; " & _
              "or, if FileName is omitted, returns Data as CSV text. If it fails, returns an " & _
              "error string starting with # and ending with !."
          Dim ArgDescs() As String

1         On Error GoTo ErrHandler

2         ReDim ArgDescs(1 To 10)
3         ArgDescs(1) = "An array, a range or a single value. Elements may be strings, numbers, dates, Booleans, Empty, " & _
              "Excel errors or Null. A one-dimensional array is written as one column. If omitted, returns the " & _
              "version and the documentation's address."
4         ArgDescs(2) = "The full name of the file, including the path. Any existing file is overwritten. If omitted, " & _
              "the function returns the CSV text instead."
5         ArgDescs(3) = "TRUE (the default) quotes all strings; FALSE only strings containing Delimiter, a double quote " & _
              "or a line break; ""Raw"" none, so the file may not be valid CSV. Other values are never quoted."
6         ArgDescs(4) = "The format for dates without a time, as a VBA Format string. Defaults to yyyy-mm-dd."
7         ArgDescs(5) = "The format for dates with a time: ISO (the default, yyyy-mm-ddThh:mm:ss, with .000 if the " & _
              "milliseconds aren't zero), ISOZ (ISO plus the PC's current offset from UTC, added to every " & _
              "date), or a VBA Format string, such as yyyy-mm-dd hh:mm:ss.000."
8         ArgDescs(6) = "The delimiter, a comma by default, or a semicolon if the Windows decimal separator is a comma; " & _
              "it may have several characters. Numbers are written with that separator, so the delimiter cannot " & _
              "start with it."
9         ArgDescs(7) = "ANSI (the default), UTF-8 or UTF-16 (with a byte order mark), UTF-8NOBOM or UTF-16NOBOM. With " & _
              "ANSI, characters outside the system's ANSI code page give an error."
10        ArgDescs(8) = "Windows (CR LF), Unix (LF) or Mac (CR), or CRLF, LF or CR. Defaults to Windows when writing a " & _
              "file, Unix when returning text. The last line also ends with it."
11        ArgDescs(9) = "How TRUE is written. Defaults to True."
12        ArgDescs(10) = "How FALSE is written. Defaults to False."
13        If Application.Name = "Microsoft Excel" Then
              Dim o As Object
14            Set o = Application
15            o.MacroOptions "CSVWrite", Description, , , , , , , 0, "https://pgs62.github.io/VBA-CSV/stable/csvwrite/", ArgDescs
16        End If
17        Exit Sub

ErrHandler:
18        Debug.Print "Warning: Registration of function CSVWrite failed with error: " & Err.Description
End Sub



