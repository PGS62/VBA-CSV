using System;
using System.Globalization;
using ExcelDna.Integration;
using CSVReadWrite.AddIn.Core;

namespace CSVReadWrite.AddIn
{
    // The worksheet functions (the XLL entry point). Each converts Excel-DNA's argument types to
    // plain .NET values, calls the core (which has no Excel-DNA types, because the COM server
    // runs in a separate copy of this assembly where ExcelDna.Integration may not load), and
    // converts the result back.
    //
    // IsThreadSafe = false throughout: VBA UDFs were always single-threaded, and a thread-safe
    // function must not touch Excel's object model or shared state.
    public static class WorksheetFunctions
    {
        // The Function Wizard evaluates a function on every keystroke; CSVRead would reread
        // its file each time. modCSVReadWrite.bas returns this text.
        private const string FunctionWizardMessage = "#Disabled in Function Wizard!";

        // MaxStringLength is set once, in AddIn.AutoOpen, from Excel's version.
        internal static readonly CallContext Context = new CallContext { FromWorksheet = true, LowerBound = 0, MaxStringLength = 32767 };

        // Each function's page on the documentation site: the Function Wizard's "Help on this
        // function" link, and (through IntelliSenseFile) the link on the function's name in the
        // IntelliSense tooltip. Excel takes a web address as a help topic only with "!0" at the end;
        // IntelliSense removes it. /stable/ is the latest release's documentation.
        internal const string DocumentationUrl = AddInInfo.DocumentationUrl;
        internal const string CSVReadHelpTopic = DocumentationUrl + "csvread/!0";
        internal const string CSVWriteHelpTopic = DocumentationUrl + "csvwrite/!0";

        private const string CSVReadDescription = "Returns the contents of a CSV file, a file at a URL, or a string of CSV text, as an array.";

        [ExcelFunction(Name = CsvReader.FunctionName, Description = CSVReadDescription, HelpTopic = CSVReadHelpTopic, IsThreadSafe = false)]
        public static object CSVRead(
            [ExcelArgument(Name = "FileName", Description = "The full name of the file, including the path; or the URL of a file (http:// or https://); or a string of CSV text. If omitted, returns the version and the documentation's address.")] object FileName,
            [ExcelArgument(Name = "ConvertTypes", Description = "Letters from NDBETQK: N numbers, D dates, B Booleans, E Excel errors, T trim spaces, Q convert quoted fields too, K keep quotes. TRUE = NDB; FALSE (the default) = none. Or an array pairing columns with letters.")] object ConvertTypes,
            [ExcelArgument(Name = "Delimiter", Description = "The delimiter. If omitted, the first comma, tab, semicolon, colon or pipe outside quotes in the first 10,000 characters, else comma. FALSE returns the file's lines, one per element, as a text editor shows them.")] object Delimiter,
            [ExcelArgument(Name = "IgnoreRepeated", Description = "TRUE to ignore delimiters at the start or end of a line or straight after another delimiter, as in fixed-width files padded with delimiters. Defaults to FALSE.")] object IgnoreRepeated,
            [ExcelArgument(Name = "DateFormat", Description = "The format of dates in the file, for ConvertTypes D: Y-M-D (the default), D-M-Y or M-D-Y, with -, / or a space. Or ISO for ISO 8601 dates-with-time without a time zone, or ISOZ for those with one (returned in UTC).")] object DateFormat,
            [ExcelArgument(Name = "Comment", Description = "Lines that start with this string are skipped.")] object Comment,
            [ExcelArgument(Name = "IgnoreEmptyLines", Description = "TRUE to skip empty lines. If FALSE (the default), each empty line gives a row of ShowMissingsAs values.")] object IgnoreEmptyLines,
            [ExcelArgument(Name = "HeaderRowNum", Description = "The row that contains headers, or 0 (the default) for none. Header fields are trimmed but not type-converted. SkipToRow defaults to the row after it.")] object HeaderRowNum,
            [ExcelArgument(Name = "SkipToRow", Description = "The first row to return. Defaults to HeaderRowNum + 1. Lines skipped by Comment or IgnoreEmptyLines are not counted as rows.")] object SkipToRow,
            [ExcelArgument(Name = "SkipToCol", Description = "The first column to return: a number, or a string matching a header (in row HeaderRowNum, or row 1 if that is 0). Defaults to 1.")] object SkipToCol,
            [ExcelArgument(Name = "NumRows", Description = "The number of rows to return. If omitted or 0, all rows from SkipToRow to the end of the file. If the file has fewer, the return is padded with ShowMissingsAs.")] object NumRows,
            [ExcelArgument(Name = "NumCols", Description = "The number of columns to return, or a header (as for SkipToCol) to return up to that column. If omitted or 0, all columns from SkipToCol. If the file has fewer, the return is padded with ShowMissingsAs.")] object NumCols,
            [ExcelArgument(Name = "TrueStrings", Description = "For ConvertTypes B: the strings that mean TRUE, as a string (comma-separated for several), an array or a range. Defaults to TRUE, True and true.")] object TrueStrings,
            [ExcelArgument(Name = "FalseStrings", Description = "For ConvertTypes B: the strings that mean FALSE, as a string (comma-separated for several), an array or a range. Defaults to FALSE, False and false.")] object FalseStrings,
            [ExcelArgument(Name = "MissingStrings", Description = "The strings that mean a missing value, as a string (comma-separated for several), an array or a range. Matching fields, like empty fields, are returned as ShowMissingsAs.")] object MissingStrings,
            [ExcelArgument(Name = "ShowMissingsAs", Description = "The value returned for missing fields, and as padding for short lines and for NumRows or NumCols beyond the file. Defaults to the empty string in a worksheet formula, Empty from VBA; #N/A is a common alternative.")] object ShowMissingsAs,
            [ExcelArgument(Name = "Encoding", Description = "ASCII, ANSI, UTF-8 or UTF-16. Usually best omitted: UTF-8 and UTF-16 files are recognised by their byte order mark, and other files are read as ANSI.")] object Encoding,
            // No HeaderRow: it is the VBA's ByRef output for the header row, which a worksheet formula can't receive.
            // VBA code gets it through the COM server's CSVRead (ComServer.cs).
            [ExcelArgument(Name = "DecimalSeparator", Description = "The decimal point used in the file's numbers, such as a comma in 3,14. Defaults to the Windows regional setting.")] object DecimalSeparator)
        {
            return CSVReadImpl(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, IgnoreEmptyLines,
                HeaderRowNum, SkipToRow, SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, MissingStrings,
                ShowMissingsAs, Encoding, DecimalSeparator);
        }

        private static object CSVReadImpl(object fileName, object convertTypes, object delimiter, object ignoreRepeated,
            object dateFormat, object comment, object ignoreEmptyLines, object headerRowNum, object skipToRow,
            object skipToCol, object numRows, object numCols, object trueStrings, object falseStrings,
            object missingStrings, object showMissingsAs, object encoding, object decimalSeparator)
        {
            // =CSVRead() says which version this is. Only an omitted FileName: a blank cell gives "".
            if (fileName is ExcelMissing) return AddInInfo.VersionLine;
            // As the VBA, CSVRead checks its arguments before giving up in the Function Wizard.
            Context.InFunctionWizard = ExcelDnaUtil.IsInFunctionWizard();
            try
            {
                // Excel passes VBA a range or array as a 1-based array, and ConvertTypes insists on it.
                object ct = IsOmitted(convertTypes) ? (object)false : Rebase1(FromExcelDna(convertTypes));
                object headerRow = null;
                object result = CsvReader.CSVRead(
                    ToStringArg(fileName, "", "FileName"),
                    ct,
                    FromExcelDna(delimiter),
                    ToBoolArg(ignoreRepeated, "IgnoreRepeated"),
                    ToStringArg(dateFormat, "Y-M-D", "DateFormat"),
                    ToStringArg(comment, "", "Comment"),
                    ToBoolArg(ignoreEmptyLines, "IgnoreEmptyLines"),
                    ToLongArg(headerRowNum, 0, "HeaderRowNum"),
                    ToLongArg(skipToRow, 0, "SkipToRow"),
                    IsOmitted(skipToCol) ? (object)1 : FromExcelDna(skipToCol),
                    ToLongArg(numRows, 0, "NumRows"),
                    IsOmitted(numCols) ? (object)0 : FromExcelDna(numCols),
                    FromExcelDna(trueStrings),
                    FromExcelDna(falseStrings),
                    FromExcelDna(missingStrings),
                    // "" by default here, not Empty as from VBA: a spilled Empty shows as 0, and
                    // AVERAGE etc. of the spilled cells count it. A blank cell counts as omitted.
                    IsOmitted(showMissingsAs) ? "" : FromExcelDna(showMissingsAs),
                    FromExcelDna(encoding),
                    ToStringArg(decimalSeparator, "", "DecimalSeparator"),
                    ref headerRow,
                    Context);
                return ToExcelDna(result);
            }
            catch (Exception ex)
            {
                // Not a bare #VALUE!: say what went wrong
                return Errors.ErrorText(CsvReader.FunctionName, Errors.Describe(ex));
            }
        }

        private const string CSVWriteDescription = "Writes Data to a CSV file, overwriting any existing file, and returns FileName; or, if FileName is omitted, returns Data as CSV text. If it fails, returns an error string starting with # and ending with !.";

        [ExcelFunction(Name = CsvWriter.FunctionName, Description = CSVWriteDescription, HelpTopic = CSVWriteHelpTopic, IsThreadSafe = false)]
        public static object CSVWrite(
            [ExcelArgument(Name = "Data", Description = "An array, a range or a single value. Elements may be strings, numbers, dates, Booleans, Empty, Excel errors or Null. A one-dimensional array is written as one column. If omitted, returns the version and the documentation's address.", AllowReference = true)] object Data,
            [ExcelArgument(Name = "FileName", Description = "The full name of the file, including the path. Any existing file is overwritten. If omitted, the function returns the CSV text instead.")] object FileName,
            [ExcelArgument(Name = "QuoteAllStrings", Description = "TRUE (the default) quotes all strings; FALSE only strings containing Delimiter, a double quote or a line break; \"Raw\" none, so the file may not be valid CSV. Other values are never quoted.")] object QuoteAllStrings,
            [ExcelArgument(Name = "DateFormat", Description = "The format for dates without a time, as a VBA Format string. Defaults to yyyy-mm-dd.")] object DateFormat,
            [ExcelArgument(Name = "DateTimeFormat", Description = "The format for dates with a time: ISO (the default, yyyy-mm-ddThh:mm:ss, with .000 if the milliseconds aren't zero), ISOZ (ISO plus the PC's current offset from UTC, added to every date), or a VBA Format string, such as yyyy-mm-dd hh:mm:ss.000.")] object DateTimeFormat,
            [ExcelArgument(Name = "Delimiter", Description = "The delimiter, a comma by default, or a semicolon if the Windows decimal separator is a comma; it may have several characters. Numbers are written with that separator, so the delimiter cannot start with it.")] object Delimiter,
            [ExcelArgument(Name = "Encoding", Description = "ANSI (the default), UTF-8 or UTF-16 (with a byte order mark), UTF-8NOBOM or UTF-16NOBOM. With ANSI, characters outside the system's ANSI code page give an error.")] object Encoding,
            [ExcelArgument(Name = "EOL", Description = "Windows (CR LF), Unix (LF) or Mac (CR), or CRLF, LF or CR. Defaults to Windows when writing a file, Unix when returning text. The last line also ends with it.")] object EOL,
            [ExcelArgument(Name = "TrueString", Description = "How TRUE is written. Defaults to True.")] object TrueString,
            [ExcelArgument(Name = "FalseString", Description = "How FALSE is written. Defaults to False.")] object FalseString)

        {
            // =CSVWrite() says which version this is. Only an omitted Data: a blank cell is written.
            if (Data is ExcelMissing) return AddInInfo.VersionLine;
            try
            {
                string fileName = ToStringArg(FileName, "", "FileName");
                // Not in the VBA, which in the Function Wizard writes a file at every keystroke
                // (C:\T, C:\Te, ...). Without a FileName the wizard shows the text, as the VBA's.
                if (fileName.Length > 0 && ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
                object data;
                if (Data is ExcelReference)
                {
                    data = ReferenceValue((ExcelReference)Data);
                }
                else
                {
                    data = FromExcelDna(Data);
                }
                return ToExcelDna(CsvWriter.CSVWrite(data,
                    fileName,
                    // Only omitted gives TRUE: a blank cell is an error, as in VBA (Empty)
                    QuoteAllStrings is ExcelMissing ? (object)true : FromExcelDna(QuoteAllStrings),
                    ToStringArg(DateFormat, "YYYY-MM-DD", "DateFormat"),
                    ToStringArg(DateTimeFormat, "ISO", "DateTimeFormat"),
                    ToStringArg(Delimiter, "", "Delimiter"),
                    ToStringArg(Encoding, "ANSI", "Encoding"),
                    ToStringArg(EOL, "", "EOL"),
                    ToStringArg(TrueString, "True", "TrueString"),
                    ToStringArg(FalseString, "False", "FalseString"),
                    Context));
            }
            catch (Exception ex)
            {
                // Not a bare #VALUE!: say what went wrong
                return Errors.ErrorText(CsvWriter.FunctionName, Errors.Describe(ex));
            }
        }

        // CSVRead_DNA and CSVWrite_DNA: the same functions under names for VBA-CSV's own tests,
        // hidden from the Function Wizard and from the list as you type. A workbook holding the
        // VBA module (as the test workbook does) can't be sure which CSVRead a formula calls:
        // one entered there calls the VBA's until the workbook is reopened, then the add-in's.
        [ExcelFunction(Name = CsvReader.FunctionName + "_DNA", IsHidden = true, IsThreadSafe = false)]
        public static object CSVRead_DNA(object FileName, object ConvertTypes, object Delimiter, object IgnoreRepeated,
            object DateFormat, object Comment, object IgnoreEmptyLines, object HeaderRowNum, object SkipToRow,
            object SkipToCol, object NumRows, object NumCols, object TrueStrings, object FalseStrings,
            object MissingStrings, object ShowMissingsAs, object Encoding, object DecimalSeparator)
        {
            return CSVRead(FileName, ConvertTypes, Delimiter, IgnoreRepeated, DateFormat, Comment, IgnoreEmptyLines,
                HeaderRowNum, SkipToRow, SkipToCol, NumRows, NumCols, TrueStrings, FalseStrings, MissingStrings,
                ShowMissingsAs, Encoding, DecimalSeparator);
        }

        [ExcelFunction(Name = CsvWriter.FunctionName + "_DNA", IsHidden = true, IsThreadSafe = false)]
        public static object CSVWrite_DNA([ExcelArgument(AllowReference = true)] object Data, object FileName,
            object QuoteAllStrings, object DateFormat, object DateTimeFormat, object Delimiter, object Encoding,
            object EOL, object TrueString, object FalseString)
        {
            return CSVWrite(Data, FileName, QuoteAllStrings, DateFormat, DateTimeFormat, Delimiter, Encoding, EOL,
                TrueString, FalseString);
        }

        // A range's Value (not Value2), read through Excel's object model as the VBA function's
        // Range argument is, so that cells formatted as dates stay dates (but Currency cells take
        // Value2: see ComServer.RangeValueForWrite). Errors arrive as Int32
        // 0x800A0000 | code, as through COM. (Of a reference with several areas, the first, as
        // Range.Value.) The address is built here: the C API's xlfReftext is only for macro-type
        // functions, and CSVWrite isn't one.
        private static object ReferenceValue(ExcelReference reference)
        {
            // "[Book1.xlsx]Sheet1"
            string sheetName = (string)XlCall.Excel(XlCall.xlSheetNm, reference);
            int close = sheetName.IndexOf(']');
            string bookName = sheetName.Substring(1, close - 1);
            string worksheetName = sheetName.Substring(close + 1);
            string address = A1(reference.RowFirst, reference.ColumnFirst) + ":" + A1(reference.RowLast, reference.ColumnLast);

            var toRelease = new System.Collections.Generic.List<object>();
            try
            {
                object workbooks = Get(ExcelDnaUtil.Application, "Workbooks", toRelease);
                object workbook = Get(workbooks, "Item", toRelease, bookName);
                object worksheets = Get(workbook, "Worksheets", toRelease);
                object worksheet = Get(worksheets, "Item", toRelease, worksheetName);
                object range = Get(worksheet, "Range", toRelease, address);
                return ComServer.FromVba(ComServer.RangeValueForWrite(range));
            }
            finally
            {
                foreach (object o in toRelease) System.Runtime.InteropServices.Marshal.ReleaseComObject(o);
            }
        }

        private static object Get(object target, string property, System.Collections.Generic.List<object> toRelease, params object[] args)
        {
            object result = target.GetType().InvokeMember(property, System.Reflection.BindingFlags.GetProperty, null, target, args);
            if (result != null && result.GetType().IsCOMObject) toRelease.Add(result);
            return result;
        }

        // Zero-based row and column to an A1-style cell address, e.g. (0, 27) to "AB1".
        private static string A1(int row, int column)
        {
            string letters = "";
            for (int c = column + 1; c > 0; c = (c - 1) / 26) letters = (char)('A' + (c - 1) % 26) + letters;
            return letters + (row + 1);
        }

        // A blank cell (ExcelEmpty) means the same as an omitted argument (ExcelMissing).
        internal static bool IsOmitted(object arg)
        {
            return arg is ExcelMissing || arg is ExcelEmpty;
        }

        // The arguments that must be a string, a Boolean or a whole number are checked as the VBA's
        // ArgToString, ArgToBoolean and ArgToLong check them: without converting between types, so a
        // number is not a string, a number or a string is not a Boolean, and a string, a Boolean or
        // a number with a fractional part is not a whole number. One of the wrong type gives an error
        // that names it, rather than a bare #VALUE!.

        // Omitted gives the default, but a blank cell gives "" (as in VBA, where the default
        // applies only to an omitted argument), so e.g. a blank Delimiter is an error.
        private static string ToStringArg(object arg, string defaultValue, string argName)
        {
            if (arg is ExcelMissing) return defaultValue;
            if (arg is ExcelEmpty) return "";
            if (arg is string) return (string)arg;
            throw new CsvException(argName + " must be a string, but is " + DescribeArg(arg));
        }

        private static bool ToBoolArg(object arg, string argName)
        {
            if (IsOmitted(arg)) return false;
            if (arg is bool) return (bool)arg;
            throw new CsvException(argName + " must be TRUE or FALSE, but is " + DescribeArg(arg));
        }

        private static int ToLongArg(object arg, int defaultValue, string argName)
        {
            if (IsOmitted(arg)) return defaultValue;
            if (!(arg is double) || (double)arg != Math.Truncate((double)arg))
                throw new CsvException(argName + " must be a whole number, but is " + DescribeArg(arg));
            double d = (double)arg;
            if (d > int.MaxValue || d < int.MinValue)
                throw new CsvException(argName + " must be a whole number between -2,147,483,648 and 2,147,483,647, but is " + DescribeArg(arg));
            return (int)d;
        }

        // An Excel-DNA value for an error message, as the VBA's DescribeArg.
        private static string DescribeArg(object arg)
        {
            if (arg is object[,]) return "an array";
            return Vba.Describe(FromExcelDnaScalar(arg));
        }

        // Excel-DNA values to the core's: omitted arguments and blank cells to null, errors to
        // ErrorValue. Excel-DNA passes a range or array as a zero-based object[,], converted in place.
        internal static object FromExcelDna(object value)
        {
            var matrix = value as object[,];
            if (matrix != null)
            {
                int nr = matrix.GetLength(0), nc = matrix.GetLength(1);
                for (int i = 0; i < nr; i++)
                    for (int j = 0; j < nc; j++)
                        matrix[i, j] = FromExcelDnaScalar(matrix[i, j]);
                return matrix;
            }
            return FromExcelDnaScalar(value);
        }

        private static object FromExcelDnaScalar(object value)
        {
            if (IsOmitted(value)) return null;
            if (value is ExcelError) return new ErrorValue(2000 + (int)(ExcelError)value);
            return value;
        }

        // A zero-based object[,] as a 1-based copy.
        private static object Rebase1(object value)
        {
            var m = value as object[,];
            if (m == null) return value;
            int nr = m.GetLength(0), nc = m.GetLength(1);
            var r = (object[,])Array.CreateInstance(typeof(object), new[] { nr, nc }, new[] { 1, 1 });
            for (int i = 0; i < nr; i++)
                for (int j = 0; j < nc; j++)
                    r[i + 1, j + 1] = m[i, j];
            return r;
        }

        // Back to Excel-DNA, as a zero-based object[,]: Excel shows a null as #NUM!, so it
        // becomes an empty cell; ErrorValue becomes an Excel error.
        internal static object ToExcelDna(object value)
        {
            var arr = value as Array;
            if (arr == null) return ToExcelDnaScalar(value);
            if (arr.Rank != 2) return ExcelError.ExcelErrorValue;
            var matrix = value as object[,];
            int nr = arr.GetLength(0), nc = arr.GetLength(1);
            if (matrix == null || arr.GetLowerBound(0) != 0 || arr.GetLowerBound(1) != 0)
            {
                // e.g. the String array of CSVRead with Delimiter FALSE
                int lb0 = arr.GetLowerBound(0), lb1 = arr.GetLowerBound(1);
                var copy = new object[nr, nc];
                for (int i = 0; i < nr; i++)
                    for (int j = 0; j < nc; j++)
                        copy[i, j] = arr.GetValue(i + lb0, j + lb1);
                matrix = copy;
            }
            for (int i = 0; i < nr; i++)
                for (int j = 0; j < nc; j++)
                {
                    object v = matrix[i, j];
                    if (v == null || v is ErrorValue || v is VbaDate) matrix[i, j] = ToExcelDnaScalar(v);
                }
            return matrix;
        }

        private static object ToExcelDnaScalar(object value)
        {
            if (value == null) return ExcelEmpty.Value;
            if (value is ErrorValue) return (ExcelError)(((ErrorValue)value).Code - 2000);
            // A date as its serial number, as Excel shows a Date returned by a VBA function.
            if (value is VbaDate) return ((VbaDate)value).Value;
            return value;
        }
    }
}
