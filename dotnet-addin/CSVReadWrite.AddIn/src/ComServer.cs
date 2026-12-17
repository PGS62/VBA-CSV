using System.Runtime.InteropServices;
using CSVReadWrite.AddIn.Core;

namespace CSVReadWrite.AddIn
{
    // The COM class VBA uses (the second entry point; WorksheetFunctions.cs is the first).
    // Late-bound:  Set csv = CreateObject("CSVReadWrite.ComServer")
    // Early-bound: Tools > References > CSVReadWrite, then Dim csv As New CSVReadWrite.ComServer
    //
    // Each method behaves as its worksheet namesake and runs the same core code. Like
    // modCSVReadWrite.bas (m_ErrorStyle = es_ReturnString), errors are returned as strings
    // "#<FunctionName>: <description>!", not raised. Arrays are returned 1-based.
    //
    // Once anyone compiles against this interface it is frozen: add methods only at the end
    // and never change an existing signature (add a new method instead). Update-Dist.ps1
    // regenerates the type library from it.
    [ComVisible(true)]
    [Guid("cc09a941-b3cc-453c-a5b0-80d18d38d346")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICSVReadWriteComServer
    {
        // Same parameters, in the same order and with the same defaults, as the VBA CSVRead.
        // (Defaults as attributes, not C# "= value", which C# won't allow before the
        // [Optional] ref HeaderRow.)
        object CSVRead(string FileName,
            [Optional, DefaultParameterValue(false)] object ConvertTypes,
            [Optional] object Delimiter,
            [Optional, DefaultParameterValue(false)] bool IgnoreRepeated,
            [Optional, DefaultParameterValue("Y-M-D")] string DateFormat,
            [Optional, DefaultParameterValue("")] string Comment,
            [Optional, DefaultParameterValue(false)] bool IgnoreEmptyLines,
            [Optional, DefaultParameterValue(0)] int HeaderRowNum,
            [Optional, DefaultParameterValue(0)] int SkipToRow,
            [Optional, DefaultParameterValue(1)] object SkipToCol,
            [Optional, DefaultParameterValue(0)] int NumRows,
            [Optional, DefaultParameterValue(0)] object NumCols,
            [Optional] object TrueStrings,
            [Optional] object FalseStrings,
            [Optional] object MissingStrings,
            [Optional] object ShowMissingsAs,
            [Optional] object Encoding,
            [Optional, DefaultParameterValue("")] string DecimalSeparator,
            [Optional] ref object HeaderRow);

        // Same parameters, in the same order and with the same defaults, as the VBA CSVWrite.
        string CSVWrite(object Data,
            [Optional, DefaultParameterValue("")] string FileName,
            [Optional, DefaultParameterValue(true)] object QuoteAllStrings,
            [Optional, DefaultParameterValue("YYYY-MM-DD")] string DateFormat,
            [Optional, DefaultParameterValue("ISO")] string DateTimeFormat,
            [Optional, DefaultParameterValue("")] string Delimiter,
            [Optional, DefaultParameterValue("ANSI")] string Encoding,
            [Optional, DefaultParameterValue("")] string EOL,
            [Optional, DefaultParameterValue("True")] string TrueString,
            [Optional, DefaultParameterValue("False")] string FalseString);

        // Which version this is, and the documentation's address: "CSVReadWrite 1.0.2 (C# add-in).
        // Documentation: https://...". A method rather than a property, because Update-Dist.ps1's
        // type library copies methods only; VBA calls it in the same way, as CSV.Version.
        string Version();
    }

    [ComVisible(true)]
    [Guid("ec7e0c5e-5b80-472e-b6f9-5ae6df450855")]
    [ProgId("CSVReadWrite.ComServer")]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(ICSVReadWriteComServer))]
    public class ComServer : ICSVReadWriteComServer
    {
        public object CSVRead(string FileName, object ConvertTypes, object Delimiter, bool IgnoreRepeated,
            string DateFormat, string Comment, bool IgnoreEmptyLines, int HeaderRowNum, int SkipToRow,
            object SkipToCol, int NumRows, object NumCols, object TrueStrings, object FalseStrings,
            object MissingStrings, object ShowMissingsAs, object Encoding, string DecimalSeparator,
            ref object HeaderRow)
        {
            object headerRow = HeaderRow;
            object result = CsvReader.CSVRead(FileName,
                IsOmitted(ConvertTypes) ? (object)false : FromVba(ConvertTypes),
                FromVba(Delimiter),
                IgnoreRepeated, DateFormat, Comment, IgnoreEmptyLines, HeaderRowNum, SkipToRow,
                IsOmitted(SkipToCol) ? (object)1 : FromVba(SkipToCol),
                NumRows,
                IsOmitted(NumCols) ? (object)0 : FromVba(NumCols),
                FromVba(TrueStrings), FromVba(FalseStrings), FromVba(MissingStrings), FromVba(ShowMissingsAs),
                FromVba(Encoding), DecimalSeparator, ref headerRow, CallContext.Com);
            HeaderRow = headerRow;
            return ForVba(result);
        }

        public string CSVWrite(object Data, string FileName, object QuoteAllStrings, string DateFormat,
            string DateTimeFormat, string Delimiter, string Encoding, string EOL, string TrueString, string FalseString)
        {
            // A Range's Value rather than Value2, as the VBA reads it, so cells holding dates stay dates
            // (but not its Currency cells: see RangeValueForWrite).
            object data = IsOmitted(Data) ? null : FromVba(RangeValueForWrite(Data));
            return CsvWriter.CSVWrite(data, FileName,
                IsOmitted(QuoteAllStrings) ? (object)true : FromVba(QuoteAllStrings),
                DateFormat, DateTimeFormat, Delimiter, Encoding, EOL, TrueString, FalseString, CallContext.Com);
        }

        public string Version()
        {
            return AddInInfo.VersionLine;
        }

        // An omitted optional argument arrives as System.Reflection.Missing when called
        // late-bound, but early-bound as the VT_ERROR DISP_E_PARAMNOTFOUND, which .NET boxes as
        // an Int32. So does a VBA Variant that IsMissing, passed on explicitly.
        //
        // VBA's vbNullString (and an unassigned String variable) is a null BSTR, which COM treats
        // as "" but .NET marshals as null - the same as Empty in a Variant parameter, and null in
        // a string one. So it arrives here as if omitted, late-bound and early-bound alike, where
        // the VBA CSVRead and CSVWrite would see "". Not worked around (an IDispatch of our own
        // could, but only for late-bound calls): dotnet-addin/README.md tells VBA code to pass ""
        // where it matters, as for ShowMissingsAs.
        private const int DISP_E_PARAMNOTFOUND = unchecked((int)0x80020004);

        internal static bool IsOmitted(object arg)
        {
            return arg == null || arg is System.Reflection.Missing
                || (arg is int && (int)arg == DISP_E_PARAMNOTFOUND);
        }

        // VBA values to the core's plain .NET values: omitted (and Empty) to null, a Range to its
        // Value2, a CVErr value (which arrives as an Int32 0x800A0000 | code) to ErrorValue.
        // Arrays are passed on with their own bounds (VBA's are usually 1-based).
        internal static object FromVba(object value)
        {
            if (IsOmitted(value)) return null;
            value = RangeToValue(value);
            if (value is int)
            {
                int code;
                if (TryGetErrorCode((int)value, out code)) return new ErrorValue(code);
            }
            var arr = value as System.Array;
            if (arr != null && arr.GetType().GetElementType() == typeof(object)) ErrorsInArray(arr);
            return value;
        }

        // CVErr values in an array (of Variants, here object) to ErrorValue, in place, including
        // in nested arrays such as Array(Array(1, "N"), ...).
        private static void ErrorsInArray(System.Array arr)
        {
            var vector = arr as object[];
            if (vector != null)
            {
                for (int i = 0; i < vector.Length; i++) vector[i] = ErrorOrNested(vector[i]);
                return;
            }
            var matrix = arr as object[,];
            if (matrix != null)
            {
                int lb0 = matrix.GetLowerBound(0), ub0 = matrix.GetUpperBound(0);
                int lb1 = matrix.GetLowerBound(1), ub1 = matrix.GetUpperBound(1);
                for (int i = lb0; i <= ub0; i++)
                    for (int j = lb1; j <= ub1; j++)
                        matrix[i, j] = ErrorOrNested(matrix[i, j]);
                return;
            }
            if (arr.Rank == 1)
            {
                // A 1-D array that isn't zero-based (VBA's Dim x(1 To n)) isn't an object[].
                for (int i = arr.GetLowerBound(0); i <= arr.GetUpperBound(0); i++) arr.SetValue(ErrorOrNested(arr.GetValue(i)), i);
            }
        }

        private static object ErrorOrNested(object element)
        {
            if (element is int)
            {
                int code;
                if (TryGetErrorCode((int)element, out code)) return new ErrorValue(code);
                // A Missing value stored in an array: an error value, but not Excel's (CSVWrite
                // writes it as "", as the VBA does).
                if ((int)element == DISP_E_PARAMNOTFOUND) return new ErrorValue(-1);
            }
            // The same, as .NET's COM interop delivers it from a VBA array (VT_ERROR
            // DISP_E_PARAMNOTFOUND becomes System.Reflection.Missing).
            if (element is System.Reflection.Missing) return new ErrorValue(-1);
            var nested = element as System.Array;
            if (nested != null && nested.GetType().GetElementType() == typeof(object)) ErrorsInArray(nested);
            return element;
        }

        // A CVErr(code) arrives as an Int32 0x800A0000 | code, for any code from 0 to 65535, not
        // only Excel's (such as CVErr(5)). A genuine Long of that value (-2146828288 to
        // -2146762753) is not a realistic collision.
        private static bool TryGetErrorCode(int value, out int code)
        {
            uint u = unchecked((uint)value);
            code = (int)(u & 0xFFFF);
            return (u & 0xFFFF0000u) == 0x800A0000u;
        }

        // A Range arrives as a COM object; use its Value2. Other COM objects (with no Value2
        // property) are returned unchanged.
        private static object RangeToValue(object value, string property = "Value2")
        {
            if (value == null || !value.GetType().IsCOMObject) return value;
            try
            {
                return value.GetType().InvokeMember(property, System.Reflection.BindingFlags.GetProperty, null, value, null);
            }
            catch (COMException)
            {
                return value;
            }
            catch (System.MissingMethodException)
            {
                return value;
            }
        }

        // For CSVWrite: a Range's Value, so that cells holding dates are dates, except that cells which
        // Value gives as Currency (as it does for some currency number formats, such as pounds sterling)
        // take Value2's Double instead: Currency has only four decimal places, so 1.23456789 would be
        // written as 1.2346. (Currency arrives as System.Decimal; Range.Value never gives VT_DECIMAL.)
        // As modCSVReadWrite.bas's RangeValueForWrite. Dates, too, take Value2's Double, as a VbaDate:
        // .NET gives Value's dates as DateTime, rounded to the millisecond by DateTime.FromOADate, which
        // rounds some times close to half-way between two milliseconds the wrong way (46370 + 0.5 ms,
        // stored as 0.49977 ms past midnight, to .001); VBA has the Date's full Double. Value2 is read
        // only if such a cell is found. Anything that isn't a Range is returned unchanged.
        internal static object RangeValueForWrite(object range)
        {
            object value = RangeToValue(range, "Value");
            if (ReferenceEquals(value, range)) return value;
            object[,] array = value as object[,];
            if (array != null)
            {
                object[,] value2 = null;
                for (int i = array.GetLowerBound(0); i <= array.GetUpperBound(0); i++)
                {
                    for (int j = array.GetLowerBound(1); j <= array.GetUpperBound(1); j++)
                    {
                        if (array[i, j] is decimal || array[i, j] is System.DateTime)
                        {
                            if (value2 == null) value2 = (object[,])RangeToValue(range, "Value2");
                            array[i, j] = array[i, j] is System.DateTime ? new VbaDate((double)value2[i, j]) : value2[i, j];
                        }
                    }
                }
                return array;
            }
            if (value is decimal) return RangeToValue(range, "Value2");
            if (value is System.DateTime) return new VbaDate((double)RangeToValue(range, "Value2"));
            return value;
        }

        // The core's results for VBA: zero-based arrays rebased to 1-based, as modCSVReadWrite.bas
        // returns them (m_LBound = 1), so existing loops keep working; ErrorValue as a VBA error
        // value (CVErr).
        internal static object ForVba(object value)
        {
            if (value is ErrorValue) return ToComError((ErrorValue)value);
            if (value is VbaDate) return ToComDate((VbaDate)value);
            var arr = value as System.Array;
            if (arr == null) return value;
            int rank = arr.Rank;
            var lengths = new int[rank];
            var lowerBounds = new int[rank];
            bool zeroBased = true;
            for (int d = 0; d < rank; d++)
            {
                if (arr.GetLowerBound(d) != 0) zeroBased = false;
                lengths[d] = arr.GetLength(d);
                lowerBounds[d] = 1;
            }
            if (zeroBased)
            {
                System.Array rebased = System.Array.CreateInstance(arr.GetType().GetElementType(), lengths, lowerBounds);
                // The same linear order for both, so element (i, j) lands at (i+1, j+1).
                System.Array.Copy(arr, rebased, arr.Length);
                arr = rebased;
            }
            var matrix = arr as object[,];
            if (matrix != null)
            {
                int lb0 = matrix.GetLowerBound(0), ub0 = matrix.GetUpperBound(0);
                int lb1 = matrix.GetLowerBound(1), ub1 = matrix.GetUpperBound(1);
                for (int i = lb0; i <= ub0; i++)
                    for (int j = lb1; j <= ub1; j++)
                    {
                        object v = matrix[i, j];
                        if (v is ErrorValue) matrix[i, j] = ToComError((ErrorValue)v);
                        else if (v is VbaDate) matrix[i, j] = ToComDate((VbaDate)v);
                    }
            }
            return arr;
        }

        // A Date for VBA. .NET marshals a DateTime as VT_DATE by way of ToOADate, which works to
        // the millisecond, so a value with less than a millisecond may come back to VBA a
        // little different from the OLE date the core computed.
        private static object ToComDate(VbaDate d)
        {
            return System.DateTime.FromOADate(d.Value);
        }

        private static object ToComError(ErrorValue e)
        {
            return new ErrorWrapper(unchecked((int)(0x800A0000u | (uint)e.Code)));
        }
    }
}
