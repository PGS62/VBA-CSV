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

        // Set once, in AddIn.AutoOpen, from Excel's version.
        internal static readonly CallContext Context = new CallContext { FromWorksheet = true, LowerBound = 0, MaxStringLength = 32767 };

        private const string CSVReadDescription = "Returns the contents of a comma-separated file on disk as an array.";

        // Registered as CSVRead_DNA, not CSVRead, while the VBA CSVRead (VBA-CSV.xlsm and users'
        // workbooks) is still in use, so that the two never clash. Becomes CSVRead at release.
        [ExcelFunction(Name = "CSVRead_DNA", Description = CSVReadDescription, IsThreadSafe = false)]
        public static object CSVRead(
            [ExcelArgument(Name = "FileName", Description = "The full name of the file, including the path, or else a URL of a file, or else a string in CSV format.")] object FileName,
            [ExcelArgument(Name = "ConvertTypes", Description = "Type conversion: Boolean or string. Allowed letters NDBETQK. N = Numbers, D = Dates, B = Booleans, E = Excel errors, T = trim leading & trailing spaces, Q = quoted fields also converted, K = quotes kept. TRUE = NDB, FALSE = no conversion.")] object ConvertTypes,
            [ExcelArgument(Name = "Delimiter", Description = "Delimiter string. Defaults to the first instance of comma, tab, semi-colon, colon or pipe found outside quoted regions within the first 10,000 characters. Enter FALSE to  see the file's contents as would be displayed in a text editor.")] object Delimiter,
            [ExcelArgument(Name = "IgnoreRepeated", Description = "Whether delimiters which appear at the start of a line, the end of a line or immediately after another delimiter should be ignored while parsing; useful for fixed-width files with delimiter padding between fields.")] object IgnoreRepeated,
            [ExcelArgument(Name = "DateFormat", Description = "The format of dates in the file such as `Y-M-D` (the default), `M-D-Y` or `Y/M/D`. Also `ISO` for ISO8601 (e.g., 2021-08-26T09:11:30) or `ISOZ` (time zone given e.g. 2021-08-26T13:11:30+05:00), in which case dates-with-time are returned in UTC time.")] object DateFormat,
            [ExcelArgument(Name = "Comment", Description = "Rows that start with this string will be skipped while parsing.")] object Comment,
            [ExcelArgument(Name = "IgnoreEmptyLines", Description = "Whether empty rows/lines in the file should be skipped while parsing (if `FALSE`, each column will be assigned ShowMissingsAs for that empty row).")] object IgnoreEmptyLines,
            [ExcelArgument(Name = "HeaderRowNum", Description = "The row in the file containing headers. Optional and defaults to 0. Type conversion is not applied to fields in the header row, though leading and trailing spaces are trimmed.")] object HeaderRowNum,
            [ExcelArgument(Name = "SkipToRow", Description = "The first row in the file that's included in the return. Optional and defaults to one more than HeaderRowNum.")] object SkipToRow,
            [ExcelArgument(Name = "SkipToCol", Description = "The column in the file at which reading starts, as a number or a string matching one of the file's headers. Optional and defaults to 1 to read from the first column.")] object SkipToCol,
            [ExcelArgument(Name = "NumRows", Description = "The number of rows to read from the file. If omitted (or zero), all rows from SkipToRow to the end of the file are read.")] object NumRows,
            [ExcelArgument(Name = "NumCols", Description = "If a number, sets the number of columns to read from the file. If a string matching one of the file's headers, sets the last column to be read. If omitted (or zero), all columns from SkipToCol are read.")] object NumCols,
            [ExcelArgument(Name = "TrueStrings", Description = "Indicates how `TRUE` values are represented in the file. May be a string, an array of strings or a range containing strings; by default, `TRUE`, `True` and `true` are recognised.")] object TrueStrings,
            [ExcelArgument(Name = "FalseStrings", Description = "Indicates how `FALSE` values are represented in the file. May be a string, an array of strings or a range containing strings; by default, `FALSE`, `False` and `false` are recognised.")] object FalseStrings,
            [ExcelArgument(Name = "MissingStrings", Description = "Indicates how missing values are represented in the file. May be a string, an array of strings or a range containing strings. By default, only an empty field (consecutive delimiters) is considered missing.")] object MissingStrings,
            [ExcelArgument(Name = "ShowMissingsAs", Description = "Fields which are missing in the file (consecutive delimiters) or match one of the MissingStrings are returned in the array as ShowMissingsAs. Defaults to Empty, but the null string or `#N/A!` error value can be good alternatives.")] object ShowMissingsAs,
            [ExcelArgument(Name = "Encoding", Description = "Allowed entries are `ASCII`, `ANSI`, `UTF-8`, or `UTF-16`. For most files this argument can be omitted and CSVRead will detect the file's encoding.")] object Encoding,
            [ExcelArgument(Name = "DecimalSeparator", Description = "The character that represents a decimal point. If omitted, then the value from Windows regional settings is used.")] object DecimalSeparator,
            [ExcelArgument(Name = "HeaderRow", Description = "For use from VBA only.")] object HeaderRow)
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
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            try
            {
                // Excel passes VBA a range or array as a 1-based array, and ConvertTypes insists on it.
                object ct = IsOmitted(convertTypes) ? (object)false : Rebase1(FromExcelDna(convertTypes));
                object headerRow = null;
                object result = CsvReader.CSVRead(
                    ToStringArg(fileName, ""),
                    ct,
                    FromExcelDna(delimiter),
                    ToBoolArg(ignoreRepeated),
                    ToStringArg(dateFormat, "Y-M-D"),
                    ToStringArg(comment, ""),
                    ToBoolArg(ignoreEmptyLines),
                    ToLongArg(headerRowNum, 0),
                    ToLongArg(skipToRow, 0),
                    IsOmitted(skipToCol) ? (object)1 : FromExcelDna(skipToCol),
                    ToLongArg(numRows, 0),
                    IsOmitted(numCols) ? (object)0 : FromExcelDna(numCols),
                    FromExcelDna(trueStrings),
                    FromExcelDna(falseStrings),
                    FromExcelDna(missingStrings),
                    FromExcelDna(showMissingsAs),
                    FromExcelDna(encoding),
                    ToStringArg(decimalSeparator, ""),
                    ref headerRow,
                    Context);
                return ToExcelDna(result);
            }
            catch (ArgumentErrorException ex)
            {
                return ex.Value;
            }
            catch (Exception ex)
            {
                // Not a bare #VALUE!: say what went wrong
                return Errors.ErrorText(CsvReader.FunctionName, Errors.Describe(ex));
            }
        }

        private const string CSVWriteDescription = "Creates a comma-separated file on disk containing Data. Any existing file of the same name is overwritten. If successful, the function returns FileName, otherwise an \"error string\" (starts with `#`, ends with `!`) describing what went wrong.";

        // Registered as CSVWrite_DNA, not CSVWrite, for the same reason as CSVRead_DNA.
        [ExcelFunction(Name = "CSVWrite_DNA", Description = CSVWriteDescription, IsThreadSafe = false)]
        public static object CSVWrite(
            [ExcelArgument(Name = "Data", Description = "An array of data, or an Excel range. Elements may be strings, numbers, dates, Booleans, empty, Excel errors or null values. Data typically has two dimensions, but if Data has only one dimension then the output file has a single column, one field per row.", AllowReference = true)] object Data,
            [ExcelArgument(Name = "FileName", Description = "The full name of the file, including the path. Alternatively, if FileName is omitted, then the function returns Data converted CSV-style to a string.")] object FileName,
            [ExcelArgument(Name = "QuoteAllStrings", Description = "If TRUE (the default) then elements of Data that are strings are quoted before being written to file, other elements (Numbers, Booleans, Errors) are not quoted. If FALSE then the only elements of Data that are quoted are strings containing Delimiter, line feed, carriage return or double quote. If \"Raw\" then no strings are quoted.")] object QuoteAllStrings,
            [ExcelArgument(Name = "DateFormat", Description = "A format string that determines how dates, including cells formatted as dates, appear in the file. If omitted, defaults to `yyyy-mm-dd`.")] object DateFormat,
            [ExcelArgument(Name = "DateTimeFormat", Description = "Format for datetimes. Defaults to `ISO` which abbreviates `yyyy-mm-ddThh:mm:ss`. Use `ISOZ` for ISO8601 format with time zone the same as the PC's clock.")] object DateTimeFormat,
            [ExcelArgument(Name = "Delimiter", Description = "The delimiter string, if omitted defaults to a comma. Delimiter may have more than one character.")] object Delimiter,
            [ExcelArgument(Name = "Encoding", Description = "Allowed entries are `ANSI` (the default), `UTF-8`, `UTF-16`, `UTF-8NOBOM` and `UTF-16NOBOM`.")] object Encoding,
            [ExcelArgument(Name = "EOL", Description = "Sets the file's line endings. Enter `Windows`, `Unix` or `Mac`. The default is `Windows` if FileName is provided, or `Unix` if not.")] object EOL,
            [ExcelArgument(Name = "TrueString", Description = "How the Boolean value True is to be represented in the file. Optional, defaulting to \"True\".")] object TrueString,
            [ExcelArgument(Name = "FalseString", Description = "How the Boolean value False is to be represented in the file. Optional, defaulting to \"False\".")] object FalseString)
        {
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            try
            {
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
                    ToStringArg(FileName, ""),
                    // Only omitted gives TRUE: a blank cell is an error, as in VBA (Empty)
                    QuoteAllStrings is ExcelMissing ? (object)true : FromExcelDna(QuoteAllStrings),
                    ToStringArg(DateFormat, "YYYY-MM-DD"),
                    ToStringArg(DateTimeFormat, "ISO"),
                    ToStringArg(Delimiter, ","),
                    ToStringArg(Encoding, "ANSI"),
                    ToStringArg(EOL, ""),
                    ToStringArg(TrueString, "True"),
                    ToStringArg(FalseString, "False"),
                    Context));
            }
            catch (ArgumentErrorException ex)
            {
                return ex.Value;
            }
            catch (Exception ex)
            {
                // Not a bare #VALUE!: say what went wrong
                return Errors.ErrorText(CsvWriter.FunctionName, Errors.Describe(ex));
            }
        }

        // A range's Value (not Value2), read through Excel's object model as the VBA function's
        // Range argument is, so that cells formatted as dates stay dates. Errors arrive as Int32
        // 0x800A0000 | code, as through COM. (Of a reference with several areas, the first, as
        // Range.Value.) The address is built here: the C API's xlfReftext is only for macro-type
        // functions, and CSVWrite_DNA isn't one.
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
                object value = range.GetType().InvokeMember("Value", System.Reflection.BindingFlags.GetProperty, null, range, null);
                return ComServer.FromVba(value);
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

        // TEMPORARY (Phase 1): see Core\SmokeTest.cs.
        [ExcelFunction(Name = Core.SmokeTest.FunctionName, Description = "Temporary toolchain test for the CSVReadWrite port.", IsHidden = true, IsThreadSafe = false)]
        public static object CSVReadWriteSmokeTest(
            [ExcelArgument(Name = "Data", Description = "Any value, range or array. \"error\" returns an error string.")] object Data)
        {
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            // An error value passed in is returned unchanged, as Excel's own functions do.
            if (Data is ExcelError) return Data;
            return ToExcelDna(Core.SmokeTest.Run(FromExcelDna(Data), "Worksheet"));
        }

        // An argument that VBA could not have coerced to its parameter's type: the function
        // returns Value (#VALUE!), as Excel does for a VBA UDF. That includes an error value
        // passed to a String, Boolean or Long parameter: #VALUE!, not the error itself.
        private sealed class ArgumentErrorException : Exception
        {
            internal readonly object Value;
            internal ArgumentErrorException(object value) { Value = value; }
        }

        // A blank cell (ExcelEmpty) means the same as an omitted argument (ExcelMissing).
        internal static bool IsOmitted(object arg)
        {
            return arg is ExcelMissing || arg is ExcelEmpty;
        }

        // As VBA coerces a worksheet value passed to a String parameter.
        // Omitted gives the default, but a blank cell gives "" (as in VBA, where the default
        // applies only to an omitted argument), so e.g. a blank Delimiter is an error.
        private static string ToStringArg(object arg, string defaultValue)
        {
            if (arg is ExcelMissing) return defaultValue;
            if (arg is ExcelEmpty) return "";
            if (arg is ExcelError) throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
            if (arg is string) return (string)arg;
            if (arg is bool) return (bool)arg ? "True" : "False";
            if (arg is double) return ((double)arg).ToString("G15", CultureInfo.CurrentCulture);
            throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
        }

        // As VBA coerces a worksheet value passed to a Boolean parameter.
        private static bool ToBoolArg(object arg)
        {
            if (IsOmitted(arg)) return false;
            if (arg is ExcelError) throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
            if (arg is bool) return (bool)arg;
            if (arg is double) return (double)arg != 0;
            bool b;
            if (arg is string && bool.TryParse(((string)arg).Trim(), out b)) return b;
            throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
        }

        // As VBA coerces a worksheet value passed to a Long parameter (rounding half to even).
        private static int ToLongArg(object arg, int defaultValue)
        {
            if (IsOmitted(arg)) return defaultValue;
            if (arg is ExcelError) throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
            double d;
            if (arg is double) d = (double)arg;
            else if (arg is bool) d = (bool)arg ? -1 : 0;
            else if (!(arg is string && double.TryParse((string)arg, NumberStyles.Float, CultureInfo.CurrentCulture, out d)))
                throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
            d = Math.Round(d, MidpointRounding.ToEven);
            if (d > int.MaxValue || d < int.MinValue) throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
            return (int)d;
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
