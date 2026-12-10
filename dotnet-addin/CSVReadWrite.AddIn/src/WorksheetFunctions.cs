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

        [ExcelFunction(Name = "CSVRead", Description = CSVReadDescription, IsThreadSafe = false)]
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

        // CSVRead under another name, for tests in a workbook that has its own (VBA) CSVRead.
        [ExcelFunction(Name = "CSVRead_DNA", Description = "Same as CSVRead. For testing.", IsHidden = true, IsThreadSafe = false)]
        public static object CSVRead_DNA(object FileName, object ConvertTypes, object Delimiter, object IgnoreRepeated,
            object DateFormat, object Comment, object IgnoreEmptyLines, object HeaderRowNum, object SkipToRow,
            object SkipToCol, object NumRows, object NumCols, object TrueStrings, object FalseStrings,
            object MissingStrings, object ShowMissingsAs, object Encoding, object DecimalSeparator, object HeaderRow)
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
        // returns Value, as Excel does for a VBA UDF (an error passed in is returned as it is).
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
        private static string ToStringArg(object arg, string defaultValue)
        {
            if (IsOmitted(arg)) return defaultValue;
            if (arg is ExcelError) throw new ArgumentErrorException(arg);
            if (arg is string) return (string)arg;
            if (arg is bool) return (bool)arg ? "True" : "False";
            if (arg is double) return ((double)arg).ToString("G15", CultureInfo.CurrentCulture);
            throw new ArgumentErrorException(ExcelError.ExcelErrorValue);
        }

        // As VBA coerces a worksheet value passed to a Boolean parameter.
        private static bool ToBoolArg(object arg)
        {
            if (IsOmitted(arg)) return false;
            if (arg is ExcelError) throw new ArgumentErrorException(arg);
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
            if (arg is ExcelError) throw new ArgumentErrorException(arg);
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
                    if (v == null || v is ErrorValue) matrix[i, j] = ToExcelDnaScalar(v);
                }
            return matrix;
        }

        private static object ToExcelDnaScalar(object value)
        {
            if (value == null) return ExcelEmpty.Value;
            if (value is ErrorValue) return (ExcelError)(((ErrorValue)value).Code - 2000);
            return value;
        }
    }
}
