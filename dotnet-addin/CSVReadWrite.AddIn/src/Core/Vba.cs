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
            return Convert.ToString(x, CultureInfo.CurrentCulture);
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
            if (x is DateTime) return "Date";
            if (x is decimal) return "Currency";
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
