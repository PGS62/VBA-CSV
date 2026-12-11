using System;
using System.Globalization;
using System.Numerics;
using System.Text;
using CSVReadWrite.AddIn.Core;

namespace CSVReadWrite.AddIn.TestHarness
{
    // Tests of DoubleToText (Schubfach): its text must be identical to that of the algorithm it
    // replaced (VBA's CStr if that reads back, otherwise .NET's G16 if that does, otherwise G17),
    // and must read back as the same double.
    internal static class DoubleToTextTests
    {
        private static Action<string, bool, object> _check;
        private static string _sep;
        private static NumberFormatInfo _numberFormat;

        // n: the number of doubles of each kind (random bit patterns, random in [0,1), ...)
        internal static void Run(Action<string, bool, object> check, int n)
        {
            _check = check;
            _sep = Files.SystemDecimalSeparator();
            _numberFormat = (NumberFormatInfo)CultureInfo.InvariantCulture.NumberFormat.Clone();
            _numberFormat.NumberDecimalSeparator = _sep;

            Table();

            var rng = new Random(12345);
            var bytes = new byte[8];
            Compare("random bit patterns", n, () =>
            {
                rng.NextBytes(bytes);
                return BitConverter.ToDouble(bytes, 0);
            });
            Compare("random in [0,1) to full precision", n, () => rng.NextDouble() + rng.NextDouble() / (1 << 26) / (1 << 26));
            Compare("2 decimal places", n, () => rng.Next(-10000000, 10000000) / 100.0);
            Compare("integers", n, () => (double)(((long)rng.Next() << 31) | (long)rng.Next()) / (1L << rng.Next(0, 62)));
            Compare("subnormals", n, () => BitConverter.Int64BitsToDouble(((long)rng.Next() << 21) ^ rng.Next()));
            Compare("random digit strings", n, () =>
            {
                int digits = rng.Next(1, 18);
                var sb = new StringBuilder();
                for (int i = 0; i < digits; i++) sb.Append((char)('0' + rng.Next(10)));
                sb.Append("E").Append(rng.Next(-330, 309 - digits));
                return double.Parse(sb.ToString(), CultureInfo.InvariantCulture);
            });

            // Powers of ten and their neighbours, and the thresholds between layouts
            int count = 0, fail = 0;
            string firstFailure = null;
            for (int e = -324; e <= 308; e++)
            {
                foreach (double m in new[] { 1.0, 1.5, 9.99999999999999, 9.999999999999999, 1.2345678901234567, 9.9999999999999982 })
                {
                    double p;
                    try { p = double.Parse(m.ToString("R", CultureInfo.InvariantCulture) + "E" + e, CultureInfo.InvariantCulture); }
                    catch (OverflowException) { continue; }
                    if (p == 0 || double.IsInfinity(p)) continue;
                    long bits = BitConverter.DoubleToInt64Bits(p);
                    for (long delta = -3; delta <= 3; delta++)
                    {
                        double d = BitConverter.Int64BitsToDouble(bits + delta);
                        CompareOne(d, ref count, ref fail, ref firstFailure);
                        CompareOne(-d, ref count, ref fail, ref firstFailure);
                    }
                }
            }
            foreach (double d in new[] { double.Epsilon, double.MaxValue, 2.2250738585072014E-308, 2.2250738585072009E-308, 0.1, 0.3, 0.30000000000000004, 1E15, 999999999999999.0, 9999999999999998.0, 1E16, 123456789012345680.0, 5E-324, 1E23, 9007199254740993.0 })
            {
                CompareOne(d, ref count, ref fail, ref firstFailure);
                CompareOne(-d, ref count, ref fail, ref firstFailure);
            }
            Report("powers of ten, neighbours and special values", count, fail, firstFailure);

            Speed(rng);
        }

        // The table against BigInteger, and FloorLog2Pow10 against the table's exponents.
        private static void Table()
        {
            bool ok = true;
            string what = "";
            for (int e = DoubleToText.MinPow10; e <= DoubleToText.MaxPow10 && ok; e++)
            {
                BigInteger p = BigInteger.Pow(10, Math.Abs(e));
                int floorLog2 = e >= 0 ? DoubleToText.BitLength(p) - 1 : -DoubleToText.BitLength(p);
                if (DoubleToText.FloorLog2Pow10(e) != floorLog2)
                {
                    ok = false;
                    what = "FloorLog2Pow10(" + e + ")";
                }
                ulong hi = DoubleToText.Pow10[2 * (e - DoubleToText.MinPow10)];
                if ((hi >> 63) != 1)
                {
                    ok = false;
                    what = "entry " + e + " not normalised";
                }
            }
            _check("DoubleToText: table normalised, FloorLog2Pow10 exact", ok, what);
        }

        // Counts of texts that differ from the old algorithm's only because the old one wasn't the
        // closest of its length to the double (.NET Framework's G16 rounds twice: to 17 digits,
        // then to 16), with an example.
        private static int _closer;
        private static readonly System.Collections.Generic.Dictionary<string, int> _kinds = new System.Collections.Generic.Dictionary<string, int>();
        private static readonly System.Collections.Generic.Dictionary<string, string> _examples = new System.Collections.Generic.Dictionary<string, string>();

        private static void Compare(string kind, int n, Func<double> next)
        {
            int count = 0, fail = 0;
            string firstFailure = null;
            for (int i = 0; i < n; i++) CompareOne(next(), ref count, ref fail, ref firstFailure);
            Report(kind, count, fail, firstFailure);
        }

        private static void Report(string kind, int count, int fail, string firstFailure)
        {
            var sb = new StringBuilder();
            foreach (var kv in _kinds) sb.Append("\r\n      " + kv.Value + " " + kv.Key + ", e.g. " + _examples[kv.Key]);
            _check("DoubleToText: " + count + " " + kind + " as before" + (_closer == 0 ? "" : ", except" + sb),
                fail == 0, fail + " differ, first: " + firstFailure);
            _closer = 0;
            _kinds.Clear();
            _examples.Clear();
        }

        private static int SignificantDigits(string s)
        {
            int e = s.IndexOf('E');
            if (e >= 0) s = s.Substring(0, e);
            var sb = new StringBuilder();
            foreach (char c in s) if (c >= '0' && c <= '9') sb.Append(c);
            return sb.ToString().Trim('0').Length;
        }

        private static void CompareOne(double d, ref int count, ref int fail, ref string firstFailure)
        {
            if (double.IsNaN(d) || double.IsInfinity(d) || d == 0) return;
            count++;
            var sb = new StringBuilder();
            DoubleToText.TryAppendShortest(sb, d, _sep);
            string observed = sb.ToString();
            string expected = Reference(d);
            if (observed == expected) return;
            string kind = null;
            if (ReadsBack(observed, d))
            {
                int no = SignificantDigits(observed), ne = SignificantDigits(expected);
                if (no < ne)
                {
                    // Shorter: the old G16 (rounded twice) didn't read back where the correctly
                    // rounded one does; or a subnormal, with fewer than 15 digits of precision,
                    // where CStr's 15 aren't the shortest.
                    kind = Math.Abs(d) < 2.2250738585072014E-308 ? "shorter (subnormal)" : ne == 17 ? "shorter (16 not 17)" : null;
                }
                else if (no == ne && SameLayout(observed, expected))
                {
                    int c = CompareDistance(observed, expected, d);
                    if (c < 0) kind = "closer";
                    else if (c == 0 && (observed[observed.Length - 1] - '0') % 2 == 0) kind = "tie, to even";
                }
            }
            if (kind != null)
            {
                _closer++;
                int k;
                _kinds.TryGetValue(kind, out k);
                _kinds[kind] = k + 1;
                if (!_examples.ContainsKey(kind))
                {
                    _examples[kind] = d.ToString("G17", CultureInfo.InvariantCulture) + ": " + observed + " (was " + expected + ")";
                }
                return;
            }
            fail++;
            if (firstFailure == null)
            {
                firstFailure = d.ToString("R", CultureInfo.InvariantCulture) + " (0x" + BitConverter.DoubleToInt64Bits(d).ToString("X16") +
                    "): got " + observed + ", expected " + expected + (ReadsBack(observed, d) ? "" : ", doesn't read back");
            }
        }

        // The same number of significant digits and the same layout (fixed or E, same exponent).
        private static bool SameLayout(string a, string b)
        {
            int ea = a.IndexOf('E'), eb = b.IndexOf('E');
            if ((ea < 0) != (eb < 0)) return false;
            if (ea >= 0 && a.Substring(ea) != b.Substring(eb)) return false;
            return a.Length == b.Length;
        }

        // Sign of |a - d| - |b - d|, exactly.
        private static int CompareDistance(string a, string b, double d)
        {
            BigInteger den;
            BigInteger exact = ExactScaled(d, out den);   // d = exact / den
            BigInteger na, da, nb, db;
            Rational(a, out na, out da);
            Rational(b, out nb, out db);
            // |na/da - exact/den| vs |nb/db - exact/den|, all over the common denominator
            BigInteger distA = BigInteger.Abs(na * den - exact * da) * db;
            BigInteger distB = BigInteger.Abs(nb * den - exact * db) * da;
            return distA.CompareTo(distB);
        }

        private static BigInteger ExactScaled(double d, out BigInteger den)
        {
            long bits = BitConverter.DoubleToInt64Bits(d);
            bool negative = bits < 0;
            int be = (int)((bits >> 52) & 0x7FF);
            long m = bits & ((1L << 52) - 1);
            if (be != 0) m |= 1L << 52; else be = 1;
            int e = be - 1075;
            BigInteger num = m;
            den = BigInteger.One;
            if (e >= 0) num <<= e; else den <<= -e;
            return negative ? -num : num;
        }

        private static void Rational(string s, out BigInteger num, out BigInteger den)
        {
            int exp = 0;
            int ePos = s.IndexOf('E');
            if (ePos >= 0)
            {
                exp = int.Parse(s.Substring(ePos + 1), CultureInfo.InvariantCulture);
                s = s.Substring(0, ePos);
            }
            int sepPos = s.IndexOf(_sep, StringComparison.Ordinal);
            if (sepPos >= 0)
            {
                exp -= s.Length - sepPos - _sep.Length;
                s = s.Remove(sepPos, _sep.Length);
            }
            num = BigInteger.Parse(s, CultureInfo.InvariantCulture);
            den = BigInteger.One;
            if (exp >= 0) num *= BigInteger.Pow(10, exp); else den = BigInteger.Pow(10, -exp);
        }

        // The algorithm DoubleToText replaced.
        private static string Reference(double d)
        {
            string s = OleAut.CStr(d);
            if (ReadsBack(s, d)) return s;
            s = d.ToString("G16", _numberFormat);
            if (ReadsBack(s, d)) return s;
            return d.ToString("G17", _numberFormat);
        }

        private static bool ReadsBack(string s, double d)
        {
            double v;
            var r = NumberParser.TryParse(s, _sep, out v);
            return (r == NumberParser.Result.Number || r == NumberParser.Result.Underflow) && v == d;
        }

        private static void Speed(Random rng)
        {
            const int n = 1000000;
            var data = new double[n];
            for (int i = 0; i < n; i++) data[i] = rng.NextDouble() + rng.NextDouble() / (1 << 26) / (1 << 26);
            var sb = new StringBuilder();
            var sw = System.Diagnostics.Stopwatch.StartNew();
            for (int i = 0; i < n; i++)
            {
                DoubleToText.TryAppendShortest(sb, data[i], _sep);
                sb.Append(',');
            }
            double tNew = sw.Elapsed.TotalSeconds;
            sb.Clear();
            sw.Restart();
            for (int i = 0; i < n; i++) sb.Append(Reference(data[i])).Append(',');
            double tOld = sw.Elapsed.TotalSeconds;
            Console.WriteLine("DoubleToText: 1M full-precision doubles " + tNew.ToString("0.000") + " s, the algorithm it replaced " +
                tOld.ToString("0.000") + " s");
        }
    }
}
