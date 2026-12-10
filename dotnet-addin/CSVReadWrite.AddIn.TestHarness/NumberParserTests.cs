using System;
using System.Globalization;
using System.Text;
using CSVReadWrite.AddIn.Core;

namespace CSVReadWrite.AddIn.TestHarness
{
    // Tests of NumberParser: correct rounding against an exact reference, exact round trips of
    // doubles, known hard cases, and the grammar.
    internal static class NumberParserTests
    {
        private static Action<string, bool, object> _check;

        internal static void Run(Action<string, bool, object> check)
        {
            _check = check;
            KnownCases();
            Grammar();
            RoundTrips(1000000);
            AgainstExact(300000);
            Speed();
        }

        private static string Bits(double d)
        {
            return d.ToString("R", CultureInfo.InvariantCulture) + " (0x" + BitConverter.DoubleToInt64Bits(d).ToString("X16") + ")";
        }

        private static void Expect(string s, double expected)
        {
            double v;
            var r = NumberParser.TryParse(s, ".", out v);
            bool ok = r == NumberParser.Result.Number && BitConverter.DoubleToInt64Bits(v) == BitConverter.DoubleToInt64Bits(expected);
            _check("parse \"" + s + "\" = " + Bits(expected), ok, r + " " + Bits(v));
        }

        private static void ExpectResult(string s, NumberParser.Result expected, string sep = ".")
        {
            double v;
            var r = NumberParser.TryParse(s, sep, out v);
            _check("parse \"" + s + "\" with separator \"" + sep + "\" gives " + expected, r == expected, r + " " + Bits(v));
        }

        private static void KnownCases()
        {
            Expect("0.1", 0.1);
            Expect("1e23", 1e23);
            Expect("9007199254740993", 9007199254740992.0);            // 2^53 + 1: tie, to even
            Expect("9007199254740995", 9007199254740996.0);            // tie, to even (up)
            Expect("2.2250738585072011e-308", BitConverter.Int64BitsToDouble(0x000FFFFFFFFFFFFF)); // largest subnormal
            Expect("2.2250738585072014e-308", BitConverter.Int64BitsToDouble(0x0010000000000000)); // smallest normal
            Expect("4.9406564584124654e-324", double.Epsilon);
            Expect("2.4703282292062328e-324", double.Epsilon);         // just over half: up
            Expect("1.7976931348623157e308", double.MaxValue);
            Expect("0.1000000000000000055511151231257827021181583404541015625", 0.1);   // exact value of 0.1
            Expect("0.10000000000000000555111512312578270211815834045410156250000001", 0.1);
            // 3 + 2^-52 is halfway between 3 and the next double (3 + 2^-51)
            Expect("3.0000000000000002220446049250313080847263336181640625", 3.0);  // exactly halfway: to even
            Expect("3.00000000000000022204460492503130808472633361816406250000001", BitConverter.Int64BitsToDouble(0x4008000000000001)); // just over: up
            Expect("3.000000000000000444089209850062616169452667236328125", BitConverter.Int64BitsToDouble(0x4008000000000001)); // the next double exactly
            Expect("5.0000000000000004440892098500626161694526672363281250", 5.0);  // halfway above 5 (ulp 2^-50): to even
            Expect("123456789012345678901234567890", 1.2345678901234568e29);
            Expect("  -1.5e3  ", -1500.0);
            Expect("+.5", 0.5);
            Expect("5.", 5.0);
            Expect("0", 0.0);
            Expect("-0", -0.0);
            Expect("000123.4500", 123.45);
            Expect("1E5", 100000.0);
            Expect("1e-5", 1e-5);
            ExpectResult("1e309", NumberParser.Result.Overflow);
            ExpectResult("1.7976931348623159e308", NumberParser.Result.Overflow);
            ExpectResult("1e-400", NumberParser.Result.Underflow);
            ExpectResult("2.4703282292062327e-324", NumberParser.Result.Underflow);  // just under half: to zero
        }

        private static void Grammar()
        {
            foreach (string s in new[] { "", " ", "+", "-", ".", "e5", "1e", "1e+", "1.2.3", "1,5", "1d5", "1 2", "1-", "&H10", "(5)", "1,000", "--1", "1e5.5" })
            {
                ExpectResult(s, NumberParser.Result.NotPlain);
            }
            double v;
            var r = NumberParser.TryParse("1,5", ",", out v);
            _check("parse \"1,5\" with separator \",\" is 1.5", r == NumberParser.Result.Number && v == 1.5, r + " " + v);
        }

        // Every double, written with 17 significant digits, must read back exactly.
        private static void RoundTrips(int count)
        {
            var rnd = new Random(12345);
            var bytes = new byte[8];
            int failures = 0;
            string first = null;
            for (int k = 0; k < count; k++)
            {
                rnd.NextBytes(bytes);
                double d = BitConverter.ToDouble(bytes, 0);
                if (double.IsNaN(d) || double.IsInfinity(d)) continue;
                string s = d.ToString(k % 2 == 0 ? "G17" : "E16", CultureInfo.InvariantCulture);
                double v;
                var r = NumberParser.TryParse(s, ".", out v);
                if (r != NumberParser.Result.Number && !(d == 0) || BitConverter.DoubleToInt64Bits(v) != BitConverter.DoubleToInt64Bits(d))
                {
                    if (failures++ == 0) first = s + " -> " + r + " " + Bits(v) + ", expected " + Bits(d);
                }
            }
            _check("round trips of " + count + " random doubles", failures == 0, failures + " failures, first: " + first);
        }

        // Random digit strings: the fast paths must agree with exact arithmetic.
        private static void AgainstExact(int count)
        {
            var rnd = new Random(678);
            int failures = 0;
            string first = null;
            var sb = new StringBuilder();
            for (int k = 0; k < count; k++)
            {
                sb.Clear();
                int nDigits = 1 + rnd.Next(k % 3 == 0 ? 40 : 20);
                int point = rnd.Next(nDigits + 1);
                for (int i = 0; i < nDigits; i++)
                {
                    if (i == point) sb.Append('.');
                    // Runs of 0s and 9s, which sit near halfway points, as well as random digits
                    int kind = rnd.Next(10);
                    sb.Append(kind == 0 ? '0' : kind == 1 ? '9' : (char)('0' + rnd.Next(10)));
                }
                int exp = rnd.Next(-360, 330);
                sb.Append('e').Append(exp);
                string s = sb.ToString();
                double v;
                var r = NumberParser.TryParse(s, ".", out v);
                double exact = NumberParser.Exact(s, ".");
                bool same = BitConverter.DoubleToInt64Bits(v) == BitConverter.DoubleToInt64Bits(exact) ||
                    (r == NumberParser.Result.Overflow && double.IsInfinity(exact)) ||
                    (r == NumberParser.Result.Underflow && exact == 0);
                if (!same && failures++ == 0) first = s + " -> " + r + " " + Bits(v) + ", exact " + Bits(exact);
            }
            _check("agreement with exact arithmetic on " + count + " random digit strings", failures == 0, failures + " failures, first: " + first);
        }

        private static void Speed()
        {
            var rnd = new Random(9);
            var strings = new string[1000000];
            for (int k = 0; k < strings.Length; k++) strings[k] = rnd.NextDouble().ToString("R", CultureInfo.InvariantCulture);
            var sw = System.Diagnostics.Stopwatch.StartNew();
            double sum = 0, v;
            foreach (string s in strings)
            {
                NumberParser.TryParse(s, ".", out v);
                sum += v;
            }
            double ours = sw.Elapsed.TotalSeconds;
            sw.Restart();
            foreach (string s in strings) sum += double.Parse(s, CultureInfo.InvariantCulture);
            double framework = sw.Elapsed.TotalSeconds;
            Console.WriteLine("INFO parsing 1M 17-digit numbers: NumberParser " + ours.ToString("0.000") + " s, double.Parse " + framework.ToString("0.000") + " s");
        }
    }
}
