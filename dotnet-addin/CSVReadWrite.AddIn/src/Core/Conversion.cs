using System;
using System.Collections.Generic;

namespace CSVReadWrite.AddIn.Core
{
    // Port of TConvertSettings: what ConvertField needs that is the same for every field of a
    // call (or of a column, for column-by-column conversion).
    internal sealed class ConvertSettings
    {
        internal bool AnyConversion;
        internal bool TrimFields;
        internal string QuoteChar = Vba.DQ;
        internal bool ConvertQuoted;
        internal bool KeepQuotes;
        internal bool ShowNumbersAsNumbers;
        internal bool ShowDatesAsDates;
        internal bool AnySentinels;
        internal Dictionary<string, object> Sentinels;
        internal int MaxSentinelLength;
        internal object ShowMissingsAs;
        // Numbers
        internal string DecimalSeparator = ".";
        internal bool TryNumberFirst;
        // Dates
        internal bool ISO8601;
        internal bool AcceptWithoutTimeZone;
        internal bool AcceptWithTimeZone;
        internal int DateOrder;
        internal string DateSeparator = "-";
        internal string SysDateSeparator = "/";

        internal ConvertSettings Clone()
        {
            return (ConvertSettings)MemberwiseClone();
        }
    }

    // The flags set by a ConvertTypes string (port of ParseCTString's ByRef arguments).
    internal struct CTFlags
    {
        internal bool ShowNumbersAsNumbers;
        internal bool ShowDatesAsDates;
        internal bool ShowBooleansAsBooleans;
        internal bool ShowErrorsAsErrors;
        internal bool ConvertQuoted;
        internal bool KeepQuotes;
        internal bool TrimFields;
    }

    internal static class Conversion
    {
        // Port of Unquote: only a field that starts and ends with a quote is unquoted.
        internal static string Unquote(string field, string quoteChar, int quoteCount, bool keepQuotes)
        {
            if (quoteCount > 0 && !keepQuotes && field.StartsWith(quoteChar, StringComparison.Ordinal) &&
                field.EndsWith(quoteChar, StringComparison.Ordinal))
            {
                field = Vba.Mid(field, 2, field.Length - 2);
                if (quoteCount > 2) field = field.Replace(quoteChar + quoteChar, quoteChar);
            }
            return field;
        }

        // Port of ConvertField.
        internal static object ConvertField(string field, int fieldLength, int quoteCount, ConvertSettings s)
        {
            if (s.TrimFields)
            {
                if (field.Length > 0 && (field[0] == ' ' || field[field.Length - 1] == ' '))
                {
                    field = Vba.Trim(field);
                    fieldLength = field.Length;
                }
            }

            if (fieldLength == 0) return s.ShowMissingsAs;

            double d;
            // Numbers first, when no sentinel could itself be read as a number (so the order
            // can't change the result); saves a dictionary lookup on each numeric field.
            if (s.TryNumberFirst && quoteCount == 0 && CastToDouble(field, s, out d)) return d;

            // Sentinels before the no-conversion exit, so that MissingStrings applies even when
            // ConvertTypes asks for no conversion.
            if (s.AnySentinels && fieldLength <= s.MaxSentinelLength)
            {
                object item;
                if (s.Sentinels.TryGetValue(field, out item)) return item;
            }

            if (!s.AnyConversion && quoteCount == 0) return field;

            if (quoteCount > 0)
            {
                if (s.KeepQuotes) return field;
                if (field.StartsWith(s.QuoteChar, StringComparison.Ordinal) && field.EndsWith(s.QuoteChar, StringComparison.Ordinal))
                {
                    field = Vba.Mid(field, 2, fieldLength - 2);
                    if (quoteCount > 2) field = field.Replace(s.QuoteChar + s.QuoteChar, s.QuoteChar);
                    if (s.ConvertQuoted)
                    {
                        fieldLength = field.Length;
                    }
                    else
                    {
                        return field;
                    }
                }
            }

            if (!s.ConvertQuoted && quoteCount > 0) return field;

            if (s.ShowNumbersAsNumbers && CastToDouble(field, s, out d)) return d;

            if (s.ShowDatesAsDates)
            {
                bool converted = s.ISO8601
                    ? Dates.CastISO8601(field, out d, s.AcceptWithoutTimeZone, s.AcceptWithTimeZone)
                    : Dates.CastToDate(field, s.DateOrder, s.DateSeparator, s.SysDateSeparator, out d);
                if (!converted && field.IndexOf(':') >= 0)
                {
                    converted = Dates.CastToTime(field, out d) || Dates.CastToTimeB(field, out d);
                }
                if (converted) return new VbaDate(d);
            }

            return field;
        }

        // Port of CastToDouble, with a deliberate difference: a number is only text of the plain
        // grammar (see NumberParser) with DecimalSeparator as its decimal point, correctly
        // rounded. The VBA's CDbl also accepts thousands separators (whose meaning depends on the
        // PC's regional settings), a D exponent and a trailing sign; those fields stay strings.
        // As in the VBA, only text starting with a space, sign, point, digit or the decimal
        // separator is tried. A value too large for a double is not a number, as with CDbl; one
        // too small becomes 0.
        internal static bool CastToDouble(string strIn, ConvertSettings s, out double dblOut)
        {
            return CastToDouble(strIn.ToCharArray(), 0, strIn.Length, s, out dblOut);
        }

        // As above, for the text a[start] .. a[start + length - 1].
        internal static bool CastToDouble(char[] a, int start, int length, ConvertSettings s, out double dblOut)
        {
            dblOut = 0;
            if (length == 0) return false;
            char c = a[start];
            if (!(c == ' ' || c == '+' || c == '-' || c == '.' || (c >= '0' && c <= '9') ||
                (s.DecimalSeparator.Length > 0 && c == s.DecimalSeparator[0]))) return false;
            switch (NumberParser.TryParse(a, start, length, s.DecimalSeparator, out dblOut))
            {
                case NumberParser.Result.Number:
                case NumberParser.Result.Underflow:
                    return true;
                default:
                    return false;
            }
        }

        // Port of SentinelsAreNumericSafe: no sentinel would itself be read as a number.
        internal static bool SentinelsAreNumericSafe(Dictionary<string, object> sentinels, ConvertSettings s)
        {
            double d;
            foreach (string key in sentinels.Keys)
            {
                if (CastToDouble(key, s, out d)) return false;
            }
            return true;
        }

        // Port of IsCTValid.
        internal static bool IsCTValid(object ct)
        {
            if (ct is bool) return true;
            string s = ct as string;
            if (s == null) return false;
            foreach (char c in s)
            {
                if ("NDBETQKndbetqk".IndexOf(c) < 0) return false;
            }
            return true;
        }

        // Port of StandardiseCT.
        internal static string StandardiseCT(object ct)
        {
            if (ct is bool) return (bool)ct ? "BDN" : "";
            string s = ct as string;
            if (s == null) return "";
            string u = s.ToUpperInvariant();
            string r = "";
            foreach (char c in "BDENQTK")
            {
                if (u.IndexOf(c) >= 0) r += c;
            }
            return r;
        }

        // Port of CTsEqual.
        internal static bool CTsEqual(object ct1, object ct2)
        {
            if (ct1 != null && ct2 != null && ct1.GetType() == ct2.GetType() && ct1.Equals(ct2)) return true;
            return StandardiseCT(ct1) == StandardiseCT(ct2);
        }

        // Port of ParseCTString.
        internal static void ParseCTString(string convertTypes, ref CTFlags f)
        {
            const string errConvertTypes = "ConvertTypes must be Boolean or string with allowed letters NDBETQK. " +
                "\"N\" show numbers as numbers, \"D\" show dates as dates, \"B\" show Booleans " +
                "as Booleans, \"E\" show Excel errors as errors, \"T\" to trim leading and trailing " +
                "spaces from fields, \"Q\" rules NDBE apply even to quoted fields, \"K\" keep quotes on quoted fields, TRUE = \"NDB\" " +
                "(convert unquoted numbers, dates and Booleans), FALSE = no conversion";
            const string errQuoted = "ConvertTypes is incorrect, \"Q\" indicates that conversion should apply even to " +
                "quoted fields, but none of \"N\", \"D\", \"B\" or \"E\" are present to indicate which type conversion to apply";
            const string errKQ = "ConvertTypes is incorrect, since it contains both \"Q\" and \"K\" which specify incompatible treatment of quoted fields";

            f.ShowNumbersAsNumbers = false;
            f.ShowDatesAsDates = false;
            f.ShowBooleansAsBooleans = false;
            f.ShowErrorsAsErrors = false;
            f.ConvertQuoted = false;
            f.KeepQuotes = false;
            f.TrimFields = false;
            foreach (char c in convertTypes)
            {
                switch (char.ToUpperInvariant(c))
                {
                    case 'N': f.ShowNumbersAsNumbers = true; break;
                    case 'D': f.ShowDatesAsDates = true; break;
                    case 'B': f.ShowBooleansAsBooleans = true; break;
                    case 'E': f.ShowErrorsAsErrors = true; break;
                    case 'Q': f.ConvertQuoted = true; break;
                    case 'T': f.TrimFields = true; break;
                    case 'K': f.KeepQuotes = true; break;
                    default:
                        throw new CsvException(errConvertTypes + " Found unrecognised character '" + c + "'");
                }
            }
            if (f.ConvertQuoted && f.KeepQuotes) throw new CsvException(errKQ);
            if (f.ConvertQuoted && !(f.ShowNumbersAsNumbers || f.ShowDatesAsDates || f.ShowBooleansAsBooleans || f.ShowErrorsAsErrors))
            {
                throw new CsvException(errQuoted);
            }
        }

        // A key of the column-by-column ConvertTypes dictionary: numbers as double (Scripting.
        // Dictionary treats 1 and 1# as the same key), strings as themselves.
        internal static object CTKey(object x)
        {
            return Vba.IsNumber(x) ? (object)Vba.ToDouble(x) : x;
        }

        // Port of ParseConvertTypes. Returns true for column-by-column conversion (ConvertTypes
        // an array), filling ctDict; otherwise sets f from the ConvertTypes string.
        internal static bool ParseConvertTypes(object convertTypes, ref CTFlags f, int headerRowNum, Dictionary<object, object> ctDict)
        {
            const string err2D = "If ConvertTypes is given as a two dimensional array then the " +
                " lower bounds in each dimension must be 1";
            const string errAmbiguous = "ConvertTypes is ambiguous, it can be interpreted as two rows, or as two columns";
            const string errBadColumnIdentifier = "Column identifiers in the left column (or top row) of " +
                "ConvertTypes must be strings or non-negative whole numbers";
            const string errBadCT = "Type Conversion given in bottom row (or right column) of ConvertTypes must be " +
                "Booleans or strings containing letters NDBETQK";
            const string errConvertTypes = "ConvertTypes must be a Boolean, a string with allowed letters \"NDBETQK\" or an array";
            const string errHeaderRowNum = "ConvertTypes specifies columns by their header (instead of by number), " +
                "but HeaderRowNum has not been specified";

            if (convertTypes is bool) convertTypes = StandardiseCT(convertTypes);
            if (convertTypes == null || convertTypes is string)
            {
                ParseCTString(convertTypes == null ? "" : (string)convertTypes, ref f);
                return false;
            }

            var arr = convertTypes as Array;
            object[,] ct;
            if (arr == null)
            {
                throw new CsvException(errConvertTypes);
            }
            else if (arr.Rank == 1)
            {
                ct = OneDArrayToTwoDArray(arr);
            }
            else if (arr.Rank == 2)
            {
                if (arr.GetLowerBound(0) != 1 || arr.GetLowerBound(1) != 1) throw new CsvException(err2D);
                ct = ToObjectMatrix(arr);
            }
            else
            {
                throw new CsvException(errConvertTypes);
            }

            int nr = ct.GetLength(0), nc = ct.GetLength(1);
            bool transposed = false;
            if (nr == 2 && nc == 2)
            {
                // Two rows or two columns?
                if (!IsCTValid(ct[2, 2])) throw new CsvException(errConvertTypes);
                if (IsCTValid(ct[1, 2]) && IsCTValid(ct[2, 1]) && StandardiseCT(ct[1, 2]) != StandardiseCT(ct[2, 1]))
                {
                    throw new CsvException(errAmbiguous);
                }
                if (IsCTValid(ct[2, 1]))
                {
                    ct = Transpose(ct);
                    transposed = true;
                }
            }
            else if (nr == 2)
            {
                ct = Transpose(ct);
                transposed = true;
            }
            else if (nc != 2)
            {
                throw new CsvException(errConvertTypes);
            }

            for (int i = 1; i <= ct.GetLength(0); i++)
            {
                object colIdentifier = ct[i, 1];
                object ctI = ct[i, 2];
                string where1 = transposed ? "1," + i : i + ",1";
                string where2 = transposed ? "2," + i : i + ",2";
                if (Vba.IsNumber(colIdentifier))
                {
                    double d = Vba.ToDouble(colIdentifier);
                    if (d != Vba.CLng(d) || d < 0)
                    {
                        throw new CsvException(errBadColumnIdentifier + " but ConvertTypes(" + where1 + ") is " + Vba.CStr(colIdentifier));
                    }
                }
                else if (!(colIdentifier is string))
                {
                    throw new CsvException(errBadColumnIdentifier + " but ConvertTypes(" + where1 + ") is of type " + Vba.TypeName(colIdentifier));
                }
                if (!IsCTValid(ctI))
                {
                    if (ctI is string) throw new CsvException(errBadCT + " but ConvertTypes(" + where2 + ") is string \"" + (string)ctI + "\"");
                    throw new CsvException(errBadCT + " but ConvertTypes(" + where2 + ") is of type " + Vba.TypeName(ctI));
                }
                object key = CTKey(colIdentifier);
                object existing;
                if (ctDict.TryGetValue(key, out existing))
                {
                    if (!CTsEqual(existing, ctI))
                    {
                        throw new CsvException("ConvertTypes is contradictory. Column " + Vba.CStr(colIdentifier) +
                            " is specified to be converted using two different conversion rules: " + Vba.CStr(ctI) +
                            " and " + Vba.CStr(existing));
                    }
                }
                else
                {
                    string std = StandardiseCT(ctI);
                    // So that the DateFormat given is parsed for column-by-column conversion
                    if (std.IndexOf('D') >= 0) f.ShowDatesAsDates = true;
                    // And these so that TrueStrings and FalseStrings are allowed (and checked) when any
                    // column converts Booleans, and the Excel errors' strings are checked against
                    // MissingStrings when any converts errors.
                    if (std.IndexOf('B') >= 0) f.ShowBooleansAsBooleans = true;
                    if (std.IndexOf('E') >= 0) f.ShowErrorsAsErrors = true;
                    if (colIdentifier is string && headerRowNum == 0) throw new CsvException(errHeaderRowNum);
                    ctDict.Add(key, std);
                }
            }
            return true;
        }

        private static object[,] ToObjectMatrix(Array arr)
        {
            int nr = arr.GetLength(0), nc = arr.GetLength(1);
            int lb0 = arr.GetLowerBound(0), lb1 = arr.GetLowerBound(1);
            var m = (object[,])Array.CreateInstance(typeof(object), new[] { nr, nc }, new[] { 1, 1 });
            for (int i = 0; i < nr; i++)
                for (int j = 0; j < nc; j++)
                    m[i + 1, j + 1] = arr.GetValue(i + lb0, j + lb1);
            return m;
        }

        // Port of OneDArrayToTwoDArray: an array of two-element arrays as a two-column array.
        private static object[,] OneDArrayToTwoDArray(Array x)
        {
            const string err1DArray = "If ConvertTypes is given as a 1-dimensional array, each element must " +
                "be a 1-dimensional array with two elements";
            int n = x.GetLength(0);
            var m = (object[,])Array.CreateInstance(typeof(object), new[] { n, 2 }, new[] { 1, 1 });
            int k = 0;
            for (int i = x.GetLowerBound(0); i <= x.GetUpperBound(0); i++)
            {
                k++;
                var inner = x.GetValue(i) as Array;
                if (inner == null || inner.Rank != 1 || inner.GetLength(0) != 2) throw new CsvException(err1DArray);
                int lb = inner.GetLowerBound(0);
                m[k, 1] = inner.GetValue(lb);
                m[k, 2] = inner.GetValue(lb + 1);
            }
            return m;
        }

        private static object[,] Transpose(object[,] a)
        {
            int n = a.GetLength(0), m = a.GetLength(1);
            var r = (object[,])Array.CreateInstance(typeof(object), new[] { m, n }, new[] { 1, 1 });
            for (int i = 1; i <= n; i++)
                for (int j = 1; j <= m; j++)
                    r[j, i] = a[i, j];
            return r;
        }

        // Port of MakeSentinels: the strings that convert to a value other than themselves.
        internal static void MakeSentinels(Dictionary<string, object> sentinels, bool convertQuoted, string delimiter,
            out int maxLength, out bool anySentinels, bool showBooleansAsBooleans, bool showErrorsAsErrors,
            ref object showMissingsAs, object trueStrings, object falseStrings, object missingStrings)
        {
            const string errFalseStrings = "FalseStrings must be omitted, or given as a string or an array of " +
                "strings that represent the Boolean value False";
            const string errMissingStrings = "MissingStrings must be omitted, or given as a string or an array of " +
                "strings that represent missing values";
            const string errShowMissings = "ShowMissingsAs has an illegal value, such as an array or an object";
            const string errTrueStrings = "TrueStrings must be omitted, or given as a string or an array of " +
                "strings that represent the Boolean value True";
            const string errTrueStrings2 = "TrueStrings has been provided, but type conversion for Booleans is " +
                "not switched on for any column";
            const string errFalseStrings2 = "FalseStrings has been provided, but type conversion for Booleans " +
                "is not switched on for any column";

            object sma = showMissingsAs;
            if (!(sma == null || sma is string || sma is bool || sma is ErrorValue || sma is int || sma is short || sma is float || sma is double))
            {
                throw new CsvException(errShowMissings);
            }

            if (missingStrings != null) AddKeysToDict(sentinels, missingStrings, showMissingsAs, errMissingStrings, "MissingString", delimiter);

            if (showBooleansAsBooleans)
            {
                AddKeysToDict(sentinels, trueStrings ?? new object[] { "TRUE", "true", "True" }, true, errTrueStrings, "TrueString", delimiter);
                AddKeysToDict(sentinels, falseStrings ?? new object[] { "FALSE", "false", "False" }, false, errFalseStrings, "FalseString", delimiter);
            }
            else
            {
                if (trueStrings != null) throw new CsvException(errTrueStrings2);
                if (falseStrings != null) throw new CsvException(errFalseStrings2);
            }

            if (showErrorsAsErrors)
            {
                AddKeyToDict(sentinels, "#DIV/0!", new ErrorValue(2007), null);
                AddKeyToDict(sentinels, "#NAME?", new ErrorValue(2029), null);
                AddKeyToDict(sentinels, "#REF!", new ErrorValue(2023), null);
                AddKeyToDict(sentinels, "#NUM!", new ErrorValue(2036), null);
                AddKeyToDict(sentinels, "#NULL!", new ErrorValue(2000), null);
                AddKeyToDict(sentinels, "#N/A", new ErrorValue(2042), null);
                AddKeyToDict(sentinels, "#VALUE!", new ErrorValue(2015), null);
                AddKeyToDict(sentinels, "#SPILL!", new ErrorValue(2045), null);
                AddKeyToDict(sentinels, "#BLOCKED!", new ErrorValue(2047), null);
                AddKeyToDict(sentinels, "#CONNECT!", new ErrorValue(2046), null);
                AddKeyToDict(sentinels, "#UNKNOWN!", new ErrorValue(2048), null);
                AddKeyToDict(sentinels, "#GETTING_DATA!", new ErrorValue(2043), null);
                AddKeyToDict(sentinels, "#FIELD!", new ErrorValue(2049), null);
                AddKeyToDict(sentinels, "#CALC!", new ErrorValue(2050), null);
            }

            // Quoted versions of the sentinels so far
            if (convertQuoted)
            {
                var existing = new List<KeyValuePair<string, object>>(sentinels);
                foreach (var kv in existing)
                {
                    AddKeyToDict(sentinels, Vba.DQ + kv.Key.Replace(Vba.DQ, Vba.DQ + Vba.DQ) + Vba.DQ, kv.Value, null);
                }
            }

            maxLength = 0;
            foreach (string k in sentinels.Keys)
            {
                if (k.Length > maxLength) maxLength = k.Length;
            }
            anySentinels = sentinels.Count > 0;
        }

        // Port of AddKeysToDict: a string (split at commas), or an array of strings.
        private static void AddKeysToDict(Dictionary<string, object> sentinels, object keys, object item,
            string friendlyErrorString, string keyType, string delimiter)
        {
            string s = keys as string;
            if (s != null && s.IndexOf(',') >= 0) keys = s.Split(',');

            var arr = keys as Array;
            if (arr == null)
            {
                ValidateSentinel(keys, keyType, delimiter, friendlyErrorString);
                AddKeyToDict(sentinels, keys, item, friendlyErrorString);
            }
            else if (arr.Rank == 1)
            {
                for (int i = arr.GetLowerBound(0); i <= arr.GetUpperBound(0); i++)
                {
                    object k = arr.GetValue(i);
                    ValidateSentinel(k, keyType, delimiter, friendlyErrorString);
                    AddKeyToDict(sentinels, k, item, friendlyErrorString);
                }
            }
            else if (arr.Rank == 2)
            {
                for (int i = arr.GetLowerBound(0); i <= arr.GetUpperBound(0); i++)
                {
                    for (int j = arr.GetLowerBound(1); j <= arr.GetUpperBound(1); j++)
                    {
                        object k = arr.GetValue(i, j);
                        ValidateSentinel(k, keyType, delimiter, friendlyErrorString);
                        AddKeyToDict(sentinels, k, item, friendlyErrorString);
                    }
                }
            }
            else
            {
                throw new CsvException(friendlyErrorString);
            }
        }

        // Port of ValidateSentinel: the type is checked first, so that the error says what is wrong
        // with the argument.
        private static void ValidateSentinel(object key, string keyType, string delimiter, string friendlyErrorString)
        {
            if (!(key is string)) throw new CsvException(friendlyErrorString + ", but " + Vba.Describe(key) + " is not a string");
            ValidateCSVField((string)key, keyType, delimiter);
        }

        // Port of AddKeyToDict.
        private static void AddKeyToDict(Dictionary<string, object> sentinels, object key, object item, string friendlyErrorString)
        {
            string k = key as string;
            if (k == null) throw new CsvException(friendlyErrorString + ", but " + Vba.Describe(key) + " is not a string");
            if (k.Length == 0) return;

            object existing;
            if (!sentinels.TryGetValue(k, out existing))
            {
                sentinels.Add(k, item);
                return;
            }
            bool same = (existing == null && item == null) ||
                (existing != null && item != null && existing.GetType() == item.GetType() && existing.Equals(item));
            if (!same)
            {
                throw new CsvException("There is a conflicting definition of what the string '" + k +
                    "' should be converted to, both the " + Vba.TypeName(item) + " value '" + ValueText(item) +
                    "' and the " + Vba.TypeName(existing) + " value '" + ValueText(existing) +
                    "' have been specified. Please check the TrueStrings, FalseStrings and MissingStrings arguments");
            }
        }

        // Port of ValueText: CStr, except of an error value, which CStr can't convert: its text, such
        // as #N/A.
        private static string ValueText(object x)
        {
            return x is ErrorValue ? Vba.ErrorText(((ErrorValue)x).Code) : Vba.CStr(x);
        }

        // Port of ValidateCSVField: a sentinel must be something a CSV field could be.
        internal static void ValidateCSVField(string fieldValue, string fieldName, string delimiter)
        {
            bool hasDelim = delimiter.Length > 0 && fieldValue.IndexOf(delimiter, StringComparison.Ordinal) >= 0;
            bool hasCR = fieldValue.IndexOf('\r') >= 0;
            bool hasLF = fieldValue.IndexOf('\n') >= 0;
            bool hasDQ = fieldValue.IndexOf('"') >= 0;
            if (!(hasDelim || hasCR || hasLF || hasDQ)) return;

            bool dqsGood = false;
            if (hasDQ)
            {
                dqsGood = true;
                if (!fieldValue.StartsWith(Vba.DQ, StringComparison.Ordinal)) dqsGood = false;
                else if (!fieldValue.EndsWith(Vba.DQ, StringComparison.Ordinal)) dqsGood = false;
                else if (fieldValue.Length < 2) dqsGood = false;
                else
                {
                    string inner = fieldValue.Substring(1, fieldValue.Length - 2);
                    if (inner.IndexOf('"') >= 0 && inner.Replace("\"\"", "").Length != inner.Replace("\"", "").Length) dqsGood = false;
                }
            }
            if (!dqsGood)
            {
                throw new CsvException("Got '" + fieldValue.Replace("\r", "<CR>").Replace("\n", "<LF>") + "' as " +
                    fieldName + ", but that cannot be a field in a CSV file, since it is not correctly quoted");
            }
        }
    }
}
