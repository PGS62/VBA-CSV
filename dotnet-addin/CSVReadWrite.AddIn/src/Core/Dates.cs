using System;
using System.Text.RegularExpressions;

namespace CSVReadWrite.AddIn.Core
{
    // Port of modCSVReadWrite.bas's date and time conversions: ParseDateFormat, CastToDate,
    // MyCDate, TwoToFourDigitYear, CastToTime, CastToTimeB, CastISO8601. Where the VBA uses
    // CDate, CDbl or IsNumeric, or compares a String with a number, this calls the same OLE
    // Automation function (see OleAut). Where the VBA would raise an error, which its error
    // handler turns into "not converted", these return false. Dates are OLE Automation date
    // values, as VBA's Date.
    internal static class Dates
    {
        // The VBA's regular expressions end in $, which in VBScript only matches at the very end;
        // .NET's $ also matches before a final line feed, so these use \z.
        private const RegexOptions Options = RegexOptions.CultureInvariant;

        // Port of ParseDateFormat.
        internal static void ParseDateFormat(string dateFormat, out int dateOrder, out string dateSeparator,
            out bool iso8601, out bool acceptWithoutTimeZone, out bool acceptWithTimeZone)
        {
            dateOrder = 0;
            dateSeparator = "";
            acceptWithoutTimeZone = false;
            acceptWithTimeZone = false;
            string u = dateFormat.ToUpperInvariant();
            if (u == "ISO")
            {
                iso8601 = true;
                acceptWithoutTimeZone = true;
                return;
            }
            if (u == "ISOZ")
            {
                iso8601 = true;
                acceptWithTimeZone = true;
                return;
            }
            iso8601 = false;

            const string errDateFormat = "DateFormat not valid should be one of 'ISO', 'ISOZ', 'M-D-Y', 'D-M-Y', 'Y-M-D', " +
                "'M/D/Y', 'D/M/Y', 'Y/M/D', 'M D Y', 'D M Y' or 'Y M D'. Omit to use the default date format of 'Y-M-D'";

            // Repeated D's become a single D, etc: only the order of the three parts matters.
            if (u.Length > 5)
            {
                foreach (string c in new[] { "D", "M", "Y" })
                {
                    while (u.IndexOf(c + c, StringComparison.Ordinal) >= 0) u = u.Replace(c + c, c);
                }
            }
            if (u.Length == 0)
            {
                dateOrder = 2;
                dateSeparator = "-";
                return;
            }
            if (u.Length != 5 || u[1] != u[3]) throw new CsvException(errDateFormat);
            dateSeparator = u.Substring(1, 1);
            if (dateSeparator != "/" && dateSeparator != "-" && dateSeparator != " ") throw new CsvException(errDateFormat);
            switch ("" + u[0] + u[2] + u[4])
            {
                case "MDY": dateOrder = 0; break;
                case "DMY": dateOrder = 1; break;
                case "YMD": dateOrder = 2; break;
                default: throw new CsvException(errDateFormat);
            }
        }

        // The system's date separator, read from the registry as modCSVReadWrite.bas does.
        private static string _sysDateSeparator;
        internal static string SystemDateSeparator()
        {
            if (_sysDateSeparator == null)
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Control Panel\International"))
                {
                    _sysDateSeparator = key == null ? "/" : Convert.ToString(key.GetValue("sDate", "/"));
                }
            }
            return _sysDateSeparator;
        }

        private static readonly Regex TwoDigits = new Regex(@"^[0-9][0-9]\z", Options | RegexOptions.IgnoreCase);

        // Port of TwoToFourDigitYear: years 30-99 are 1930-1999, 00-29 are 2000-2029
        // (m_2DigitYearIsFrom = 1930, m_2DigitYearIsTo = 2029).
        private static bool TwoToFourDigitYear(ref string y)
        {
            if (!TwoDigits.IsMatch(y)) return false;   // VBA: Throw "Bad year part"
            int yl = 1900 + int.Parse(y, System.Globalization.CultureInfo.InvariantCulture);
            if (yl > 2029) yl -= 100;
            if (yl < 1930) yl += 100;
            y = yl.ToString(System.Globalization.CultureInfo.InvariantCulture);
            return true;
        }

        // Port of CastToDate: dateOrder 0 = M-D-Y, 1 = D-M-Y, 2 = Y-M-D.
        internal static bool CastToDate(string strIn, int dateOrder, string dateSeparator, string sysDateSeparator, out double dtOut)
        {
            dtOut = 0;
            int pos1 = Vba.InStr(strIn, dateSeparator);
            if (pos1 == 0) return false;
            int pos2 = Vba.InStr(pos1 + 1, strIn, dateSeparator);
            if (pos2 == 0) return false;

            int pos3 = Vba.InStr(pos2 + 1, strIn, " ");
            bool hasTimePart = pos3 > 0;
            bool hasFractionalSecond = false;
            string timePart = "";
            double timePartConverted = 0;
            if (hasTimePart)
            {
                int pos4 = Vba.InStr(pos3 + 1, strIn, ".");
                hasFractionalSecond = pos4 > 0;
                timePart = Vba.Mid(strIn, pos3, strIn.Length);
                if (hasFractionalSecond)
                {
                    if (!CastToTimeB(Vba.Mid(timePart, 2, timePart.Length), out timePartConverted)) return false;
                    timePart = "";
                }
            }

            string y, m, d;
            int ly, lm, ld;
            if (dateOrder == 2)
            {
                ly = pos1 - 1;
                y = Vba.Left(strIn, ly);
                lm = pos2 - pos1 - 1;
                m = Vba.Mid(strIn, pos1 + 1, lm);
                if (hasTimePart)
                {
                    ld = pos3 - pos2 - 1;
                    d = Vba.Mid(strIn, pos2 + 1, ld);
                }
                else
                {
                    ld = strIn.Length - pos2;
                    d = Vba.Mid(strIn, pos2 + 1, ld);
                    if (pos1 == 5) return MyCDate(y, m, d, lm, ld, out dtOut);
                }
                if (pos1 == 5 && !hasFractionalSecond) return OleAut.CDate(strIn, out dtOut);
            }
            else if (dateOrder == 1)
            {
                ld = pos1 - 1;
                d = Vba.Left(strIn, ld);
                lm = pos2 - pos1 - 1;
                m = Vba.Mid(strIn, pos1 + 1, lm);
                ly = hasTimePart ? pos3 - pos2 - 1 : strIn.Length - pos2;
                y = Vba.Mid(strIn, pos2 + 1, ly);
            }
            else if (dateOrder == 0)
            {
                lm = pos1 - 1;
                m = Vba.Left(strIn, lm);
                ld = pos2 - pos1 - 1;
                d = Vba.Mid(strIn, pos1 + 1, ld);
                ly = hasTimePart ? pos3 - pos2 - 1 : strIn.Length - pos2;
                y = Vba.Mid(strIn, pos2 + 1, ly);
            }
            else
            {
                return false;
            }

            if (!OleAut.IsNumeric(d)) return false;
            if (!OleAut.IsNumeric(y)) return false;
            if (ld > 2) return false;
            if (ly == 2)
            {
                if (!TwoToFourDigitYear(ref y)) return false;
            }
            else if (ly != 4)
            {
                return false;
            }

            if (hasTimePart)
            {
                if (!OleAut.CDate(y + sysDateSeparator + m + sysDateSeparator + d + timePart, out dtOut)) return false;
                if (hasFractionalSecond) dtOut += timePartConverted;
            }
            else
            {
                if (!MyCDate(y, m, d, lm, ld, out dtOut)) return false;
            }
            return true;
        }

        // Port of MyCDate: DateSerial where that is safe, otherwise CDate(y-m-d). VBA compares
        // the String m with 12 (etc.) as numbers: a String that isn't a number is an error.
        private static bool MyCDate(string y, string m, string d, int lm, int ld, out double dt)
        {
            dt = 0;
            if (lm <= 2 && ld <= 2)
            {
                double mv, dv;
                if (!OleAut.CDbl(m, out mv)) return false;
                if (mv <= 12)
                {
                    if (!OleAut.CDbl(d, out dv)) return false;
                    if (dv <= 28 && mv > 0 && dv > 0) return DateSerial(y, m, d, out dt);
                }
            }
            return OleAut.CDate(y + "-" + m + "-" + d, out dt);
        }

        // VBA's DateSerial(y, m, d) with String arguments, each converted to an Integer (half
        // to even). Two-digit years as Windows' default: 0-29 are 2000-2029, 30-99 are 1930-1999.
        // Only called with m in 1-12 and d in 1-28.
        private static bool DateSerial(string ys, string ms, string ds, out double dt)
        {
            dt = 0;
            int y, m, d;
            if (!ToInteger(ys, out y) || !ToInteger(ms, out m) || !ToInteger(ds, out d)) return false;
            if (y >= 0 && y <= 29) y += 2000;
            else if (y >= 30 && y <= 99) y += 1900;
            if (y < 100 || y > 9999 || m < 1 || m > 12 || d < 1 || d > 28) return false;
            dt = (new DateTime(y, m, d) - new DateTime(1899, 12, 30)).Days;
            return true;
        }

        private static bool ToInteger(string s, out int i)
        {
            i = 0;
            double v;
            if (!OleAut.CDbl(s, out v)) return false;
            v = Math.Round(v, MidpointRounding.ToEven);
            if (v < short.MinValue || v > short.MaxValue) return false;
            i = (int)v;
            return true;
        }

        // Port of CastToTime: a time without a time zone.
        internal static bool CastToTime(string strIn, out double dtOut)
        {
            return OleAut.CDate(strIn, out dtOut) && dtOut <= 1;
        }

        private static readonly Regex TimeWithFraction =
            new Regex(@"^[0-2]?[0-9]:[0-5]?[0-9]:[0-5]?[0-9](\.[0-9]+)( am| pm)?\z", Options | RegexOptions.IgnoreCase);

        // A fraction of a second such as ".920" (a point and digits, as the callers' regular
        // expressions ensure), whatever the Windows decimal separator: VBA's CDbl, used before, failed
        // where that is a comma. As the VBA's Val.
        private static bool TryParseFraction(string s, out double value)
        {
            return double.TryParse(s, System.Globalization.NumberStyles.AllowDecimalPoint,
                System.Globalization.CultureInfo.InvariantCulture, out value);
        }

        // Port of CastToTimeB: times with a fractional second, which CDate doesn't handle.
        internal static bool CastToTimeB(string strIn, out double dtOut)
        {
            dtOut = 0;
            if (!TimeWithFraction.IsMatch(strIn)) return false;
            int decPointAt = Vba.InStr(strIn, ".");
            if (decPointAt == 0) return false;
            int spaceAt = Vba.InStr(strIn, " ");
            if (spaceAt == 0) spaceAt = strIn.Length + 1;
            double fraction;
            if (!TryParseFraction(Vba.Mid(strIn, decPointAt, spaceAt - decPointAt), out fraction)) return false;
            double t;
            if (!OleAut.CDate(Vba.Left(strIn, decPointAt - 1) + Vba.Mid(strIn, spaceAt, strIn.Length), out t)) return false;
            dtOut = t + fraction / 86400;
            return true;
        }

        private static readonly Regex IsoNoNo = new Regex(
            @"^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9]\z", Options);
        private static readonly Regex IsoYesNo = new Regex(
            @"^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9](T[0-2][0-9]:[0-5][0-9]:[0-5][0-9](\.[0-9]+)?)?\z", Options);
        private static readonly Regex IsoNoYes = new Regex(
            @"^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9](T[0-2][0-9]:[0-5][0-9]:[0-5][0-9](\.[0-9]+)?(Z|((\+|\-)[0-2][0-9]:[0-5][0-9])))?\z", Options);
        private static readonly Regex IsoYesYes = new Regex(
            @"^[0-9][0-9][0-9][0-9]\-[[0-1][0-9]\-[0-3][0-9](T[0-2][0-9]:[0-5][0-9]:[0-5][0-9](\.[0-9]+)?((Z|((\+|\-)[0-2][0-9]:[0-5][0-9])))?)?\z", Options);

        // Port of CastISO8601: dates and (if accepted) date-times in ISO 8601; with a time
        // zone, the result is in UTC.
        internal static bool CastISO8601(string strIn, out double dtOut, bool acceptWithoutTimeZone, bool acceptWithTimeZone)
        {
            dtOut = 0;
            int l = strIn.Length;
            if (l == 10)
            {
                if (IsoNoNo.IsMatch(strIn))
                {
                    int y, m, d;
                    if (!ToLong(strIn.Substring(0, 4), out y) || !ToLong(strIn.Substring(5, 2), out m) || !ToLong(strIn.Substring(8, 2), out d)) return false;
                    if (m > 0 && m <= 12 && d > 0 && d <= 28)
                    {
                        return DateSerial(strIn.Substring(0, 4), strIn.Substring(5, 2), strIn.Substring(8, 2), out dtOut);
                    }
                    return OleAut.CDate(strIn, out dtOut);
                }
            }
            else if (l < 10 || l > 40)
            {
                return false;
            }

            Regex rx = acceptWithoutTimeZone
                ? (acceptWithTimeZone ? IsoYesYes : IsoYesNo)
                : (acceptWithTimeZone ? IsoNoYes : IsoNoNo);
            if (!rx.IsMatch(strIn)) return false;

            // Replace the "T" separator
            strIn = strIn.Substring(0, 10) + " " + strIn.Substring(11);

            if (l == 19) return OleAut.CDate(strIn, out dtOut);

            int sign = 0, plusPos = 0, minusPos = 0;
            bool zAtEnd = false;
            if (strIn[l - 1] == 'Z')
            {
                zAtEnd = true;
            }
            else
            {
                plusPos = Vba.InStr(20, strIn, "+");
                if (plusPos > 0)
                {
                    sign = 1;
                }
                else
                {
                    minusPos = Vba.InStr(20, strIn, "-");
                    if (minusPos > 0) sign = -1;
                }
            }

            double milliPart = 0;
            if (Vba.Mid(strIn, 20, 1) == ".")
            {
                string frac = sign == 0 ? Vba.Mid(strIn, 20, zAtEnd ? l - 20 : l - 19)
                    : sign == 1 ? Vba.Mid(strIn, 20, plusPos - 20)
                    : Vba.Mid(strIn, 20, minusPos - 20);
                if (!TryParseFraction(frac, out milliPart)) return false;
            }

            double localTime;
            if (!OleAut.CDate(strIn.Substring(0, 19), out localTime)) return false;
            localTime += milliPart / 86400;

            double adjust;
            switch (sign)
            {
                case 0:
                    dtOut = localTime;
                    return true;
                case 1:
                    if (l != plusPos + 5) return false;
                    if (!OleAut.CDate(Vba.Right(strIn, 5), out adjust)) return false;
                    dtOut = localTime - adjust;
                    return true;
                default:
                    if (l != minusPos + 5) return false;
                    if (!OleAut.CDate(Vba.Right(strIn, 5), out adjust)) return false;
                    dtOut = localTime + adjust;
                    return true;
            }
        }

        // VBA's assignment of a String to a Long (rounding half to even).
        private static bool ToLong(string s, out int i)
        {
            i = 0;
            double v;
            if (!OleAut.CDbl(s, out v)) return false;
            v = Math.Round(v, MidpointRounding.ToEven);
            if (v < int.MinValue || v > int.MaxValue) return false;
            i = (int)v;
            return true;
        }
    }
}
