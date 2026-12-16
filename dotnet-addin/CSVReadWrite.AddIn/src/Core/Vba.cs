using System;
using System.Globalization;

namespace CSVReadWrite.AddIn.Core
{
    // A VBA error value, as made by CVErr(Code): e.g. 2042 for #N/A. The core's representation
    // of an Excel error; the worksheet and COM wrappers convert it to and from their own.
    internal struct ErrorValue : IEquatable<ErrorValue>
    {
        internal readonly int Code;

        internal ErrorValue(int code)
        {
            Code = code;
        }

        public bool Equals(ErrorValue other) { return Code == other.Code; }
        public override bool Equals(object obj) { return obj is ErrorValue && Equals((ErrorValue)obj); }
        public override int GetHashCode() { return Code; }
    }

    // A VBA Date: its OLE Automation date value (days since 30 December 1899, time as the
    // fraction). Kept as the exact double VBA would have, and turned into a DateTime (for COM)
    // or a serial number (for a worksheet) only on the way out.
    internal struct VbaDate : IEquatable<VbaDate>
    {
        internal readonly double Value;

        internal VbaDate(double value)
        {
            Value = value;
        }

        public bool Equals(VbaDate other) { return Value.Equals(other.Value); }
        public override bool Equals(object obj) { return obj is VbaDate && Equals((VbaDate)obj); }
        public override int GetHashCode() { return Value.GetHashCode(); }
    }

    // VBA's own conversions from text, which use the OLE Automation functions in oleaut32.dll
    // with the user's locale: calling the same functions gives the same results.
    internal static class OleAut
    {
        private const int LOCALE_USER_DEFAULT = 0x0400;

        [System.Runtime.InteropServices.DllImport("oleaut32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling = true)]
        private static extern int VarDateFromStr(string strIn, int lcid, uint dwFlags, out double pdateOut);

        [System.Runtime.InteropServices.DllImport("oleaut32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling = true)]
        private static extern int VarR8FromStr(string strIn, int lcid, uint dwFlags, out double pdblOut);

        // VBA's CDate(s); false where CDate raises an error.
        internal static bool CDate(string s, out double date)
        {
            return VarDateFromStr(s, LOCALE_USER_DEFAULT, 0, out date) == 0;
        }

        // VBA's CDbl(s) (and its conversion of a String compared with a number); false where
        // VBA raises an error.
        internal static bool CDbl(string s, out double value)
        {
            return VarR8FromStr(s, LOCALE_USER_DEFAULT, 0, out value) == 0;
        }

        // VBA's IsNumeric(s) for a String.
        internal static bool IsNumeric(string s)
        {
            double unused;
            return CDbl(s, out unused);
        }

        [System.Runtime.InteropServices.DllImport("oleaut32.dll", ExactSpelling = true)]
        private static extern int VarBstrFromR8(double dblIn, int lcid, uint dwFlags, out IntPtr pbstrOut);

        [System.Runtime.InteropServices.DllImport("oleaut32.dll", ExactSpelling = true)]
        private static extern int VarBstrFromR4(float fltIn, int lcid, uint dwFlags, out IntPtr pbstrOut);

        private static string TakeBstr(int hr, IntPtr bstr)
        {
            if (hr != 0) return null;
            try
            {
                return System.Runtime.InteropServices.Marshal.PtrToStringBSTR(bstr);
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.FreeBSTR(bstr);
            }
        }

        // VBA's CStr of a Double and Single (15 and 7 significant digits).
        internal static string CStr(double d)
        {
            IntPtr b;
            return TakeBstr(VarBstrFromR8(d, LOCALE_USER_DEFAULT, 0, out b), b);
        }

        internal static string CStr(float f)
        {
            IntPtr b;
            return TakeBstr(VarBstrFromR4(f, LOCALE_USER_DEFAULT, 0, out b), b);
        }

        // A VARIANT holding a Date (VT_DATE): its OLE date double, passed as it is.
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Explicit, Size = 24)]
        private struct DateVariant
        {
            [System.Runtime.InteropServices.FieldOffset(0)] internal ushort VarType;
            [System.Runtime.InteropServices.FieldOffset(8)] internal double Value;
        }

        private const ushort VT_DATE = 7;

        [System.Runtime.InteropServices.DllImport("oleaut32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling = true)]
        private static extern int VarFormat(ref DateVariant pvarIn, string pstrFormat, int iFirstDay, int iFirstWeek, uint dwFlags, out IntPtr pbstrOut);

        // VBA's Format$(date, format), with Format's defaults (vbSunday, vbFirstJan1). false where
        // VBA raises an error.
        internal static bool FormatDate(double date, string format, out string result)
        {
            var v = new DateVariant { VarType = VT_DATE, Value = date };
            IntPtr bstr;
            result = null;
            if (VarFormat(ref v, format, 1, 1, 0, out bstr) != 0) return false;
            try
            {
                result = System.Runtime.InteropServices.Marshal.PtrToStringBSTR(bstr);
            }
            finally
            {
                System.Runtime.InteropServices.Marshal.FreeBSTR(bstr);
            }
            return true;
        }
    }

    // Helpers that reproduce VBA's own semantics where the port depends on them. The core
    // represents VBA's Empty (and an omitted Optional Variant) as null.
    internal static class Vba
    {
        internal const string DQ = "\"";

        // VBA's IsNumber in modCSVReadWrite.bas: Double, Integer, Single or Long.
        internal static bool IsNumber(object x)
        {
            return x is double || x is short || x is float || x is int;
        }

        internal static double ToDouble(object x)
        {
            if (x is double) return (double)x;
            if (x is int) return (int)x;
            if (x is short) return (short)x;
            if (x is float) return (float)x;
            throw new CsvException("Type mismatch");
        }

        // VBA's CLng: rounds half to even; raises Overflow outside the range of a Long.
        internal static int CLng(double x)
        {
            double r = Math.Round(x, MidpointRounding.ToEven);
            if (r > int.MaxValue || r < int.MinValue || double.IsNaN(r)) throw new CsvException("Overflow");
            return (int)r;
        }

        // VBA's CStr. Numbers use the system locale, as VBA does. CStr of an error value is a
        // VBA run-time error.
        internal static string CStr(object x)
        {
            if (x == null) return "";
            string s = x as string;
            if (s != null) return s;
            if (x is bool) return (bool)x ? "True" : "False";
            if (x is double) return ((double)x).ToString("G15", CultureInfo.CurrentCulture);
            if (x is float) return ((float)x).ToString("G7", CultureInfo.CurrentCulture);
            if (x is int || x is short) return Convert.ToString(x, CultureInfo.InvariantCulture);
            if (x is ErrorValue) throw new CsvException("Type mismatch");
            if (x is VbaDate) return Convert.ToString(DateTime.FromOADate(((VbaDate)x).Value), CultureInfo.CurrentCulture);
            return Convert.ToString(x, CultureInfo.CurrentCulture);
        }

        // An Excel error value's text, as CSVWrite writes it (MakeEncoder's dictionary); "" for
        // other codes.
        internal static string ErrorText(int code)
        {
            switch (code)
            {
                case 2000: return "#NULL!";
                case 2007: return "#DIV/0!";
                case 2015: return "#VALUE!";
                case 2023: return "#REF!";
                case 2029: return "#NAME?";
                case 2036: return "#NUM!";
                case 2042: return "#N/A";
                case 2043: return "#GETTING_DATA!";
                case 2045: return "#SPILL!";
                case 2046: return "#CONNECT!";
                case 2047: return "#BLOCKED!";
                case 2048: return "#UNKNOWN!";
                case 2049: return "#FIELD!";
                case 2050: return "#CALC!";
                default: return "";
            }
        }

        // Port of DescribeArg: a value for an error message, such as "#NAME?", "the string ""abc"""
        // or "an array". (The VBA says "a range of 3 cells" for a range; here ranges have already
        // become arrays.)
        internal static string Describe(object x)
        {
            const int maxLen = 40;
            if (x == null) return "empty";
            if (x is Array) return "an array";
            if (x is ErrorValue)
            {
                int code = ((ErrorValue)x).Code;
                string text = ErrorText(code);
                return text.Length > 0 ? text : "Error " + code.ToString(CultureInfo.InvariantCulture);
            }
            var s = x as string;
            if (s != null) return "the string \"" + (s.Length > maxLen ? s.Substring(0, maxLen) + "..." : s) + "\"";
            try
            {
                return CStr(x);
            }
            catch (CsvException)
            {
                return "a value of type " + TypeName(x);
            }
        }

        // VBA's TypeName, for the types the core can meet.
        internal static string TypeName(object x)
        {
            if (x == null) return "Empty";
            if (x is string) return "String";
            if (x is double) return "Double";
            if (x is int) return "Long";
            if (x is short) return "Integer";
            if (x is float) return "Single";
            if (x is bool) return "Boolean";
            if (x is ErrorValue) return "Error";
            if (x is DateTime || x is VbaDate) return "Date";
            if (x is decimal) return "Currency";
            if (x is byte) return "Byte";
            if (x is long) return "LongLong";
            if (x is DBNull) return "Null";
            var arr = x as Array;
            if (arr != null)
            {
                Type e = arr.GetType().GetElementType();
                return (e == typeof(string) ? "String" : e == typeof(double) ? "Double" : "Variant") + "()";
            }
            return "Object";
        }

        internal static int NumDimensions(object x)
        {
            var arr = x as Array;
            return arr == null ? 0 : arr.Rank;
        }

        // VBA's NCols: 1 for a scalar, else the length of the second dimension (the first for a
        // one-dimensional array).
        internal static int NCols(object x)
        {
            var arr = x as Array;
            if (arr == null) return 1;
            return arr.Rank == 1 ? arr.GetLength(0) : arr.GetLength(1);
        }

        // VBA's InStr(Start, s, find) with binary comparison: 1-based, 0 if not found.
        internal static int InStr(int start1, string s, string find)
        {
            if (start1 > s.Length) return 0;
            if (find.Length == 0) return start1;
            if (find.Length == 1) return s.IndexOf(find[0], start1 - 1) + 1;
            return s.IndexOf(find, start1 - 1, StringComparison.Ordinal) + 1;
        }

        internal static int InStr(string s, string find)
        {
            return InStr(1, s, find);
        }

        // VBA's Mid$(s, start, length): start is 1-based; the result is cut short at the end of s.
        // A negative length or a start below 1 is a VBA run-time error.
        internal static string Mid(string s, int start1, int length)
        {
            if (length < 0 || start1 < 1) throw new CsvException("Invalid procedure call or argument");
            if (start1 > s.Length || length == 0) return "";
            if (start1 - 1 + length > s.Length) length = s.Length - start1 + 1;
            return s.Substring(start1 - 1, length);
        }

        internal static string Left(string s, int n)
        {
            return n >= s.Length ? s : s.Substring(0, n);
        }

        internal static string Right(string s, int n)
        {
            return n >= s.Length ? s : s.Substring(s.Length - n);
        }

        // VBA's Trim$: removes spaces only, not tabs.
        internal static string Trim(string s)
        {
            return s.Trim(' ');
        }

        // VBA's Format$(n, "###,###"): thousands separators of the system locale, "" for zero.
        internal static string FormatThousands(long n)
        {
            return n.ToString("#,###", CultureInfo.CurrentCulture);
        }
    }
}
