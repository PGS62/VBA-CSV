using System;
using System.Globalization;
using System.IO;
using System.Text;

namespace CSVReadWrite.AddIn.Core
{
    // Port of CSVWrite (modCSVReadWrite.bas), with one deliberate difference: numbers (Doubles
    // and Singles) are written as the shortest text that reads back as the same number, where
    // the VBA's CStr gives 15 significant digits (so 0.30000000000000004 is written as such, not
    // as 0.3). Dates are formatted by VBA's own Format$ (OLE Automation's VarFormat).
    internal static class CsvWriter
    {
        internal const string FunctionName = "CSVWrite";

        // As the VBA: errors are returned as a string "#CSVWrite: <description>!" ("#CSVWrite_DNA:"
        // from a worksheet). data is the
        // core's representation: a 2-D or 1-D array (any lower bounds) or a scalar.
        internal static string CSVWrite(object data, string fileName, object quoteAllStrings, string dateFormat,
            string dateTimeFormat, string delimiter, string encoding, string eol, string trueString, string falseString,
            CallContext context)
        {
            try
            {
                return Write(data, fileName ?? "", quoteAllStrings, dateFormat ?? "YYYY-MM-DD", dateTimeFormat ?? "ISO",
                    delimiter ?? "", encoding ?? "ANSI", eol ?? "", trueString ?? "True", falseString ?? "False", context);
            }
            catch (Exception ex)
            {
                return Errors.ErrorText(FunctionName + context.NameSuffix, Errors.Describe(ex));
            }
        }

        private static string Write(object data, string fileName, object quoteAllStrings, string dateFormat,
            string dateTimeFormat, string delimiter, string encoding, string eol, string trueString, string falseString,
            CallContext context)
        {
            const string errDelimiter2 = "Delimiter cannot start with a double quote, line feed or carriage return";
            const string errDimensions = "Data has more than two dimensions, which is not supported";

            // Numbers are written with the Windows decimal separator, so the default delimiter is
            // comma, or semicolon where that separator is a comma; and a delimiter starting with it
            // would make the file ambiguous (and CSVRead refuses a DecimalSeparator equal to the
            // first character of Delimiter).
            string sysDecimalSeparator = Files.SystemDecimalSeparator();
            if (delimiter.Length == 0) delimiter = sysDecimalSeparator == "," ? ";" : ",";
            if (delimiter[0] == '"' || delimiter[0] == '\n' || delimiter[0] == '\r') throw new CsvException(errDelimiter2);
            if (delimiter.StartsWith(sysDecimalSeparator, StringComparison.Ordinal))
            {
                throw new CsvException("Delimiter cannot start with '" + sysDecimalSeparator +
                    "', the Windows decimal separator, which numbers are written with");
            }

            bool quoteSimpleStrings, quoteComplexStrings;
            ParseQuoteAllStrings(quoteAllStrings, out quoteSimpleStrings, out quoteComplexStrings);

            ValidateTrueAndFalseStrings(trueString, falseString, delimiter);

            bool writeToFile = fileName.Length > 0;
            if (eol.Length == 0) eol = writeToFile ? "\r\n" : "\n";
            eol = OStoEOL(eol, "EOL");

            // Not the null string: that would make the output depend on the Windows locale.
            if (dateFormat.Length == 0 || dateFormat.ToUpperInvariant() == "ISO") dateFormat = "yyyy-mm-dd";

            // ISO and ISOZ: the text is built by the Encoder (see EncodeDate), with milliseconds when
            // they aren't zero, and ISOZ's offset from UTC as isoSuffix. DateTimeFormat is then used
            // only for dates before 1900 (whose fraction is the time with the opposite sign), with the
            // colons escaped, else Format$ would write the Windows time separator.
            bool isIso = false;
            string isoSuffix = "";
            switch (dateTimeFormat.ToUpperInvariant())
            {
                case "ISO":
                case "":
                    dateTimeFormat = "yyyy-mm-ddThh\\:mm\\:ss";
                    isIso = true;
                    break;
                case "ISOZ":
                    dateTimeFormat = "yyyy-mm-ddThh\\:mm\\:ss";
                    isIso = true;
                    isoSuffix = ISOZSuffix();
                    break;
            }
            // A custom format may have .0, .00 or .000 after the seconds, written by EncodeDate
            int fracDigits = isIso ? 0 : FractionOfSecond(ref dateTimeFormat);

            // Data as a 2-D array, with its own bounds
            var arr = data as Array;
            object[,] grid;
            if (arr == null)
            {
                grid = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
                grid[1, 1] = data;
            }
            else if (arr.Rank == 1)
            {
                int lb = arr.GetLowerBound(0), n = arr.GetLength(0);
                grid = (object[,])Array.CreateInstance(typeof(object), new[] { n, 1 }, new[] { lb, 1 });
                for (int i = 0; i < n; i++) grid[lb + i, 1] = arr.GetValue(lb + i);
            }
            else if (arr.Rank == 2)
            {
                grid = arr as object[,];
                if (grid == null)
                {
                    // e.g. a String() or Double() array from VBA
                    int lb0 = arr.GetLowerBound(0), lb1 = arr.GetLowerBound(1);
                    grid = (object[,])Array.CreateInstance(typeof(object), new[] { arr.GetLength(0), arr.GetLength(1) }, new[] { lb0, lb1 });
                    for (int i = 0; i < arr.GetLength(0); i++)
                        for (int j = 0; j < arr.GetLength(1); j++)
                            grid[lb0 + i, lb1 + j] = arr.GetValue(lb0 + i, lb1 + j);
                }
            }
            else
            {
                throw new CsvException(errDimensions);
            }

            var encoder = new Encoder(trueString, falseString, quoteSimpleStrings, quoteComplexStrings, dateFormat, dateTimeFormat,
                isIso, isoSuffix, fracDigits, delimiter);

            int r0 = grid.GetLowerBound(0), r1 = grid.GetUpperBound(0);
            int c0 = grid.GetLowerBound(1), c1 = grid.GetUpperBound(1);
            var sb = new StringBuilder();
            for (int i = r0; i <= r1; i++)
            {
                for (int j = c0; j <= c1; j++)
                {
                    if (j > c0) sb.Append(delimiter);
                    encoder.Encode(grid[i, j], sb);
                }
                sb.Append(eol);
            }
            // (As VBA.Join of the lines and one empty line: every line, the last included, ends with EOL.)

            if (writeToFile) return SaveTextFile(fileName, sb, encoding, FunctionName + context.NameSuffix);

            if (context.FromWorksheet && sb.Length > context.MaxStringLength)
            {
                throw new CsvException("Cannot return string of length " + Vba.FormatThousands(sb.Length) +
                    " to a cell of an Excel worksheet");
            }
            return sb.ToString();
        }

        // Port of ParseQuoteAllStrings.
        private static void ParseQuoteAllStrings(object quoteAllStrings, out bool quoteSimpleStrings, out bool quoteComplexStrings)
        {
            const string errQuoteAllStrings = "QuoteAllStrings must be TRUE (quote all strings in Data), FALSE (quote only strings containing delimiter, double quote, line feed or carriage return) or \"Raw\" (no strings are not quoted)";
            if (quoteAllStrings is bool)
            {
                quoteSimpleStrings = (bool)quoteAllStrings;
                quoteComplexStrings = true;
            }
            else if (quoteAllStrings is string && string.Equals((string)quoteAllStrings, "Raw", StringComparison.OrdinalIgnoreCase))
            {
                quoteSimpleStrings = false;
                quoteComplexStrings = false;
            }
            else
            {
                throw new CsvException(errQuoteAllStrings);
            }
        }

        // Port of ValidateTrueAndFalseStrings.
        private static void ValidateTrueAndFalseStrings(string trueString, string falseString, string delimiter)
        {
            if (trueString.ToLowerInvariant() == "true" && falseString.ToLowerInvariant() == "false") return;
            if (trueString.ToLowerInvariant() == "false") throw new CsvException("TrueString cannot take the value '" + trueString + "'");
            if (falseString.ToLowerInvariant() == "true") throw new CsvException("FalseString cannot take the value '" + falseString + "'");
            if (trueString == falseString)
            {
                throw new CsvException("Got '" + trueString + "' for both TrueString and FalseString, but these cannot be equal to one another");
            }
            ValidateBooleanRepresentation(trueString, "TrueString", delimiter);
            ValidateBooleanRepresentation(falseString, "FalseString", delimiter);
        }

        // Port of ValidateBooleanRepresentation.
        private static void ValidateBooleanRepresentation(string strValue, string strName, string delimiter)
        {
            string sysDateSeparator = Dates.SystemDateSeparator();
            if (strValue.Length == 0) throw new CsvException(strName + " cannot be the zero-length string");
            if (strValue.IndexOf('\n') >= 0) throw new CsvException(strName + " contains a line feed character (ascii 10), which is not permitted");
            if (strValue.IndexOf('\r') >= 0) throw new CsvException(strName + " contains a carriage return character (ascii 13), which is not permitted");
            if (strValue.IndexOf(delimiter, StringComparison.Ordinal) >= 0) throw new CsvException(strName + " contains Delimiter '" + delimiter + "' which is not permitted");
            if (strValue.IndexOf('"') >= 0)
            {
                int dqCount = strValue.Length - strValue.Replace("\"", "").Length;
                if (dqCount != 2 || strValue[0] != '"' || strValue[strValue.Length - 1] != '"')
                {
                    throw new CsvException("When " + strName + " contains any double quote characters they must be at the start, the end and nowhere else");
                }
            }
            if (OleAut.IsNumeric(strValue))
            {
                throw new CsvException("Got '" + strValue + "' as " + strName + " but that's not valid because it represents a number");
            }
            for (int i = 0; i <= 2; i++)
            {
                foreach (string dateSeparator in new[] { "/", "-", " " })
                {
                    double dt;
                    if (Dates.CastToDate(strValue, i, dateSeparator, sysDateSeparator, out dt))
                    {
                        throw new CsvException("Got '" + strValue + "' as " + strName + " but that's not valid because it represents a date");
                    }
                }
            }
        }

        // Port of OStoEOL.
        internal static string OStoEOL(string os, string argName)
        {
            switch (os.ToLowerInvariant())
            {
                case "windows":
                case "\r\n":
                case "crlf":
                    return "\r\n";
                case "unix":
                case "linux":
                case "\n":
                case "lf":
                    return "\n";
                case "mac":
                case "\r":
                case "cr":
                    return "\r";
                default:
                    throw new CsvException(argName + " must be one of \"Windows\", \"Unix\" or \"Mac\", or the associated end of line characters");
            }
        }

        // Port of FractionOfSecond: for a custom DateTimeFormat, if the seconds (ss) are followed by
        // .0, .00 or .000, returns that number of digits and replaces them in fmt by a literal
        // placeholder, \u0001, which EncodeDate replaces with the digits; else returns 0. (Format$
        // itself rounds to the whole second and writes the zeros as they are.)
        private static int FractionOfSecond(ref string fmt)
        {
            int p = fmt.IndexOf("ss.0", StringComparison.OrdinalIgnoreCase);
            if (p < 0) return 0;
            int k = 1;
            while (k < 4 && p + 3 + k < fmt.Length && fmt[p + 3 + k] == '0') k++;
            if (k > 3) return 0;   // Four or more zeros: left to Format$
            fmt = fmt.Substring(0, p + 2) + "\".\u0001\"" + fmt.Substring(p + 3 + k);
            return k;
        }

        // Port of ISOZSuffix: the PC's current offset from UTC as ISO 8601 writes it, "Z" or such
        // as "+01:00" (built here, not by Format$, which would write the Windows time separator).
        private static string ISOZSuffix()
        {
            double timeZone = GetLocalOffsetToUTC();
            int minutes = (int)Math.Round(Math.Abs(timeZone) * 1440, MidpointRounding.ToEven);
            if (minutes == 0) return "Z";
            return (timeZone > 0 ? "+" : "-") + (minutes / 60).ToString("00", CultureInfo.InvariantCulture) + ":" +
                (minutes % 60).ToString("00", CultureInfo.InvariantCulture);
        }

        // Port of GetLocalOffsetToUTC: the PC's current offset to UTC, in days, a multiple of 15
        // minutes.
        private static double GetLocalOffsetToUTC()
        {
            double days = TimeZoneInfo.Local.GetUtcOffset(DateTime.Now).TotalDays;
            return Math.Round(days * 96, MidpointRounding.ToEven) / 96;
        }

        // Port of SaveTextFile. Returns fileName. functionName is the name the error message tells the user to call again.
        private static string SaveTextFile(string fileName, StringBuilder contents, string encoding, string functionName)
        {
            const string errEncoding = "Encoding must be \"ANSI\" (the default), \"UTF-8\", \"UTF-16\", \"UTF-8NOBOM\" or \"UTF-16NOBOM\"";
            string text = contents.ToString();
            switch (encoding.Replace("-", "").Replace(" ", "").ToUpperInvariant())
            {
                case "UTF8":
                case "UTF16":
                case "UTF8BOM":
                case "UTF16BOM":
                {
                    // ADODB.Stream with the utf-8 or utf-16 character set: with a byte order mark
                    bool utf8 = encoding.IndexOf('8') >= 0;
                    byte[] bom = utf8 ? new byte[] { 0xEF, 0xBB, 0xBF } : new byte[] { 0xFF, 0xFE };
                    WriteBytes(fileName, bom, utf8 ? new UTF8Encoding(false).GetBytes(text) : Utf16Bytes(text), "Write to file failed.");
                    return fileName;
                }
                case "UTF8NOBOM":
                case "UTF16NOBOM":
                {
                    bool utf8 = encoding.IndexOf('8') >= 0;
                    WriteBytes(fileName, new byte[0], utf8 ? new UTF8Encoding(false).GetBytes(text) : Utf16Bytes(text), "Write to file failed.");
                    return fileName;
                }
                case "ANSI":
                case "":
                {
                    // The system's ANSI code page. A character it lacks would be replaced by a
                    // "best fit" (e.g. Greek beta by German sharp s): an error instead, as the VBA
                    // checks with StrConv to the code page and back.
                    Encoding ansi = Files.AnsiEncoding();
                    byte[] bytes = ansi.GetBytes(text);
                    string roundTripped = ansi.GetString(bytes);
                    if (roundTripped != text)
                    {
                        int k = 0;
                        while (k < text.Length && k < roundTripped.Length && text[k] == roundTripped[k]) k++;
                        char c = k < text.Length ? text[k] : text[text.Length - 1];
                        throw new CsvException("Data contains characters that the Windows ANSI code page (" + Files.AnsiCodePage() +
                            ") lacks (first found is '" + c + "' with unicode character code " + (short)c + "). Try calling " +
                            functionName + " with argument Encoding as \"UTF-8\" or \"UTF-16\"");
                    }
                    WriteBytes(fileName, new byte[0], bytes, null);
                    return fileName;
                }
                default:
                    throw new CsvException(errEncoding);
            }
        }

        // UTF-16 little-endian, each char as it is: as ADODB writes it. (.NET's UnicodeEncoding
        // would replace an unpaired surrogate by U+FFFD, and CSVRead, like the VBA, reads it back
        // as it is.)
        private static byte[] Utf16Bytes(string text)
        {
            var bytes = new byte[text.Length * 2];
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                bytes[2 * i] = (byte)c;
                bytes[2 * i + 1] = (byte)(c >> 8);
            }
            return bytes;
        }

        // Writes the file, overwriting any of the same name. failureMessage: the VBA's error for a
        // file that can't be written (null: FileSystemObject's messages).
        private static void WriteBytes(string fileName, byte[] preamble, byte[] bytes, string failureMessage)
        {
            try
            {
                using (var f = new FileStream(fileName, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    f.Write(preamble, 0, preamble.Length);
                    f.Write(bytes, 0, bytes.Length);
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException || ex is NotSupportedException)
            {
                if (failureMessage != null) throw new CsvException(failureMessage);
                string fso = ex is DirectoryNotFoundException ? "Path not found"
                    : ex is UnauthorizedAccessException || ex is IOException ? "Permission denied"
                    : "Bad file name or number";
                throw new CsvException("Error '" + fso + "' when attempting to create file '" + fileName + "'");
            }
        }

        // Port of Encode and MakeEncoder.
        private sealed class Encoder
        {
            private readonly string _trueString, _falseString, _dateFormat, _dateTimeFormat, _isoSuffix, _delimiter;
            private readonly bool _isIso;
            private readonly int _fracDigits;
            private readonly bool _quoteSimpleStrings, _quoteComplexStrings;
            private readonly NumberFormatInfo _numberFormat;
            private readonly string _decimalSeparator;

            internal Encoder(string trueString, string falseString, bool quoteSimpleStrings, bool quoteComplexStrings,
                string dateFormat, string dateTimeFormat, bool isIso, string isoSuffix, int fracDigits, string delimiter)
            {
                _fracDigits = fracDigits;
                _isIso = isIso;
                _isoSuffix = isoSuffix;
                _trueString = trueString;
                _falseString = falseString;
                _quoteSimpleStrings = quoteSimpleStrings;
                _quoteComplexStrings = quoteComplexStrings;
                _dateFormat = dateFormat;
                _dateTimeFormat = dateTimeFormat;
                _delimiter = delimiter;
                // As VBA's CStr: the system's decimal separator
                _decimalSeparator = Files.SystemDecimalSeparator();
                _numberFormat = (NumberFormatInfo)CultureInfo.InvariantCulture.NumberFormat.Clone();
                _numberFormat.NumberDecimalSeparator = _decimalSeparator;
            }

            internal void Encode(object x, StringBuilder sb)
            {
                // A Date from VBA (through COM) or from a worksheet range's Value
                if (x is DateTime) x = new VbaDate(((DateTime)x).ToOADate());
                string s = x as string;
                if (s != null)
                {
                    EncodeString(s, sb);
                    return;
                }
                if (x == null) return;   // Empty: CStr(Empty) is ""
                if (x is double)
                {
                    double d = (double)x;
                    // Zero (CStr gives "-0" for minus zero), NaN, infinities: as CStr
                    if (!DoubleToText.TryAppendShortest(sb, d, _decimalSeparator)) sb.Append(OleAut.CStr(d) ?? d.ToString(_numberFormat));
                    return;
                }
                if (x is int || x is short || x is long)
                {
                    sb.Append(Convert.ToString(x, CultureInfo.InvariantCulture));
                    return;
                }
                if (x is float)
                {
                    sb.Append(Shortest((float)x));
                    return;
                }
                if (x is decimal)
                {
                    // A VBA Currency or Decimal (COM gives both as System.Decimal): in full, without
                    // trailing zeros, as VBA's CStr writes either (a Currency has at most four decimal
                    // places, so its text is the same whichever it was).
                    string t = ((decimal)x).ToString(CultureInfo.InvariantCulture);
                    if (t.IndexOf('.') >= 0) t = t.TrimEnd('0').TrimEnd('.');
                    sb.Append(t.Replace(".", _decimalSeparator));
                    return;
                }
                if (x is bool)
                {
                    sb.Append((bool)x ? _trueString : _falseString);
                    return;
                }
                if (x is DBNull)
                {
                    sb.Append("NULL");
                    return;
                }
                if (x is ErrorValue)
                {
                    // Other codes are not in MakeEncoder's dictionary, whose Item then returns Empty,
                    // written as "".
                    sb.Append(Vba.ErrorText(((ErrorValue)x).Code));
                    return;
                }
                if (x is VbaDate)
                {
                    sb.Append(EncodeDate(((VbaDate)x).Value));
                    return;
                }
                throw new CsvException("Cannot convert variant of type " + Vba.TypeName(x) + " to String");
            }

            private void EncodeString(string x, StringBuilder sb)
            {
                if (!_quoteComplexStrings)
                {
                    sb.Append(x);
                }
                else if (x.IndexOf('"') >= 0)
                {
                    sb.Append('"').Append(x.Replace("\"", "\"\"")).Append('"');
                }
                else if (_quoteSimpleStrings || x.IndexOf('\r') >= 0 || x.IndexOf('\n') >= 0 ||
                    x.IndexOf(_delimiter, StringComparison.Ordinal) >= 0)
                {
                    sb.Append('"').Append(x).Append('"');
                }
                else
                {
                    sb.Append(x);
                }
            }

            // A Single: CStr (7 digits) if that reads back, otherwise the shortest of 8 and 9 digits
            // that does (9 always suffice).
            private string Shortest(float f)
            {
                string s = OleAut.CStr(f);
                if (s == null || float.IsNaN(f) || float.IsInfinity(f)) return s ?? f.ToString(_numberFormat);
                for (int digits = 7; digits <= 9; digits++)
                {
                    if (digits > 7) s = f.ToString("G" + digits, _numberFormat);
                    double v;
                    var r = NumberParser.TryParse(s, _decimalSeparator, out v);
                    if ((r == NumberParser.Result.Number || r == NumberParser.Result.Underflow) && (float)v == f) return s;
                }
                return s;
            }

            // Port of EncodeDate. The date is first rounded to the nearest millisecond, so a date
            // within half a millisecond of midnight is one without a time (as a Date from VBA is
            // anyway: .NET rounds it to the millisecond). With ISO and ISOZ, the text is built here:
            // hh:mm:ss, then .fff if the milliseconds aren't zero, then the offset from UTC. With
            // _fracDigits, the custom format's digits of the second (see FractionOfSecond).
            // The time of day is rounded, not the whole date: d * 86400000 is about 4E12, where a
            // Double's steps are about 0.0005 ms, so a time close to half-way between two milliseconds
            // could become exactly half-way and be rounded up (46370 + 0.5 ms, stored as 0.49977 ms
            // past midnight, to .001). The VBA gets this right as it is, as VBA evaluates
            // Int(d * MsPerDay + 0.5) at extended precision.
            private string EncodeDate(double d)
            {
                const double msPerDay = 86400000;
                string formatted;
                if (d < 0)
                {
                    // Before 30-Dec-1899, whose time is the fraction with the opposite sign: as before
                    bool dateOnly = Math.Round(d, MidpointRounding.ToEven) == d;
                    if (!OleAut.FormatDate(d, dateOnly ? _dateFormat : _dateTimeFormat, out formatted)) throw new CsvException("Invalid procedure call or argument");
                    formatted = formatted.Replace("\u0001", new string('0', _fracDigits));
                    return dateOnly || !_isIso ? formatted : formatted + _isoSuffix;
                }
                double wholeDays = Math.Floor(d);
                double timeOfDay = d - wholeDays; // exact
                double totalMs = wholeDays * msPerDay + Math.Floor(timeOfDay * msPerDay + 0.5);
                double days = Math.Floor(totalMs / msPerDay);
                int msOfDay = (int)(totalMs - days * msPerDay);
                if (msOfDay < 0) { days -= 1; msOfDay += (int)msPerDay; }
                else if (msOfDay >= msPerDay) { days += 1; msOfDay -= (int)msPerDay; }

                if (msOfDay == 0)
                {
                    if (!OleAut.FormatDate(days, _dateFormat, out formatted)) throw new CsvException("Invalid procedure call or argument");
                    return formatted;
                }
                if (_isIso)
                {
                    if (!OleAut.FormatDate(days, "yyyy-mm-dd", out formatted)) throw new CsvException("Invalid procedure call or argument");
                    var sb = new StringBuilder(formatted, 40);
                    sb.Append('T').Append((msOfDay / 3600000).ToString("00", CultureInfo.InvariantCulture))
                        .Append(':').Append((msOfDay / 60000 % 60).ToString("00", CultureInfo.InvariantCulture))
                        .Append(':').Append((msOfDay / 1000 % 60).ToString("00", CultureInfo.InvariantCulture));
                    if (msOfDay % 1000 != 0) sb.Append('.').Append((msOfDay % 1000).ToString("000", CultureInfo.InvariantCulture));
                    return sb.Append(_isoSuffix).ToString();
                }
                if (_fracDigits == 0)
                {
                    if (!OleAut.FormatDate(totalMs / msPerDay, _dateTimeFormat, out formatted)) throw new CsvException("Invalid procedure call or argument");
                    return formatted;
                }
                // The custom format's placeholder for the fraction of a second (see FractionOfSecond)
                double unitsPerSecond = Math.Pow(10, _fracDigits);
                double units = wholeDays * 86400 * unitsPerSecond + Math.Floor(timeOfDay * 86400 * unitsPerSecond + 0.5);
                double seconds = Math.Floor(units / unitsPerSecond);
                double fraction = units - seconds * unitsPerSecond;
                if (fraction < 0) { seconds -= 1; fraction += unitsPerSecond; }
                else if (fraction >= unitsPerSecond) { seconds += 1; fraction -= unitsPerSecond; }
                if (!OleAut.FormatDate(seconds / 86400, _dateTimeFormat, out formatted)) throw new CsvException("Invalid procedure call or argument");
                return formatted.Replace("\u0001", ((int)fraction).ToString(new string('0', _fracDigits), CultureInfo.InvariantCulture));
            }
        }
    }
}
