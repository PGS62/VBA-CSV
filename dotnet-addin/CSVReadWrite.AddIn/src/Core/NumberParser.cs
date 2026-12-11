using System;
using System.Numerics;

namespace CSVReadWrite.AddIn.Core
{
    // Text to double, correctly rounded (the nearest double, ties to even), which VBA's CDbl
    // does not guarantee. Accepts the plain grammar
    //     spaces* [+-]? (digits [sep digits?] | sep digits) ([eE] [+-]? digits)? spaces*
    // where sep is the decimal separator. Tries Clinger's fast path, then the Eisel-Lemire
    // algorithm (Lemire, "Number Parsing at a Gigabyte per Second", 2021), then exact arithmetic.
    internal static class NumberParser
    {
        internal enum Result
        {
            Number,      // value holds the correctly rounded double
            NotPlain,    // not of the plain grammar (the caller may try CDbl's wider grammar)
            Overflow,    // of the plain grammar, but too large for a double
            Underflow,   // of the plain grammar, non-zero, but rounds to zero
        }

        private const int MaxDigits = 19; // significant digits that fit in a ulong

        internal static Result TryParse(string s, string decimalSeparator, out double value)
        {
            return TryParse(s.ToCharArray(), 0, s.Length, decimalSeparator, out value);
        }

        // The text s[start] .. s[start + length - 1]: for reading a field straight from the
        // parser's buffer, without making a string of it.
        internal static Result TryParse(char[] s, int start, int length, string decimalSeparator, out double value)
        {
            value = 0;
            int n = start + length, p = start;
            while (p < n && s[p] == ' ') p++;
            bool negative = false;
            if (p < n && (s[p] == '+' || s[p] == '-'))
            {
                negative = s[p] == '-';
                p++;
            }

            ulong w = 0;          // the first MaxDigits significant digits
            int sigDigits = 0;    // significant digits seen (all, not just those in w)
            int exp10 = 0;        // value = w * 10^exp10, before the exponent part
            bool truncated = false;
            int intDigits = 0, fracDigits = 0;

            // Digits before the decimal point. (Accumulate's rules, inlined: this loop runs for
            // every digit of every number.)
            while (p < n)
            {
                uint d = (uint)(s[p] - '0');
                if (d > 9) break;
                if (sigDigits < MaxDigits)
                {
                    if (sigDigits > 0 || d != 0)
                    {
                        w = w * 10 + d;
                        sigDigits++;
                    }
                }
                else
                {
                    Accumulate(s[p], ref w, ref sigDigits, ref exp10, ref truncated, false);
                }
                intDigits++;
                p++;
            }
            int sepLen = decimalSeparator.Length;
            if (sepLen > 0 && p + sepLen <= n && Matches(s, p, decimalSeparator))
            {
                p += sepLen;
                while (p < n)
                {
                    uint d = (uint)(s[p] - '0');
                    if (d > 9) break;
                    if (sigDigits < MaxDigits)
                    {
                        if (sigDigits > 0 || d != 0)
                        {
                            w = w * 10 + d;
                            sigDigits++;
                        }
                        exp10--;
                    }
                    else
                    {
                        Accumulate(s[p], ref w, ref sigDigits, ref exp10, ref truncated, true);
                    }
                    fracDigits++;
                    p++;
                }
            }
            if (intDigits + fracDigits == 0) return Result.NotPlain;

            if (p < n && (s[p] == 'e' || s[p] == 'E'))
            {
                p++;
                bool expNegative = false;
                if (p < n && (s[p] == '+' || s[p] == '-'))
                {
                    expNegative = s[p] == '-';
                    p++;
                }
                if (p >= n || s[p] < '0' || s[p] > '9') return Result.NotPlain;
                int e = 0;
                while (p < n && s[p] >= '0' && s[p] <= '9')
                {
                    if (e < 100000) e = e * 10 + (s[p] - '0');
                    p++;
                }
                exp10 += expNegative ? -e : e;
            }
            while (p < n && s[p] == ' ') p++;
            if (p != n) return Result.NotPlain;

            if (w == 0)
            {
                value = negative ? -0.0 : 0.0;
                return Result.Number;
            }

            Result r = Convert(w, exp10, truncated, s, start, length, decimalSeparator, out value);
            if (negative) value = -value;
            return r;
        }

        private static bool Matches(char[] s, int p, string what)
        {
            for (int k = 0; k < what.Length; k++)
            {
                if (s[p + k] != what[k]) return false;
            }
            return true;
        }

        // Adds digit c. Leading zeros are not significant; a digit beyond MaxDigits only moves
        // the decimal exponent (and marks the result truncated if it isn't zero).
        private static void Accumulate(char c, ref ulong w, ref int sigDigits, ref int exp10, ref bool truncated, bool fraction)
        {
            int d = c - '0';
            if (sigDigits == 0 && d == 0)
            {
                if (fraction) exp10--;
                return;
            }
            if (sigDigits < MaxDigits)
            {
                w = w * 10 + (ulong)d;
                sigDigits++;
                if (fraction) exp10--;
            }
            else
            {
                sigDigits++;
                if (d != 0) truncated = true;
                if (!fraction) exp10++;
            }
        }

        private static readonly double[] ExactPowersOfTen =
        {
            1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11,
            1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22,
        };

        private static Result Convert(ulong w, int q, bool truncated, char[] s, int start, int length, string sep, out double value)
        {
            // Clinger's fast path: w and 10^|q| both exact doubles, so one rounding.
            if (!truncated && w <= (1UL << 53) && q >= -22 && q <= 22)
            {
                value = q >= 0 ? w * ExactPowersOfTen[q] : w / ExactPowersOfTen[-q];
                return Result.Number;
            }

            double v1;
            bool ok1 = EiselLemire(w, q, out v1);
            if (ok1 && truncated)
            {
                // The true value lies between w and w + 1 (times 10^q): if both round the
                // same way, that is the answer.
                double v2;
                if (w == ulong.MaxValue || !EiselLemire(w + 1, q, out v2) || v2 != v1) ok1 = false;
            }
            if (ok1)
            {
                value = v1;
            }
            else
            {
                value = Exact(new string(s, start, length), sep);
            }
            if (double.IsInfinity(value)) return Result.Overflow;
            if (value == 0) return Result.Underflow;
            return Result.Number;
        }

        // ---------------------------------------------------------------------------------
        // Eisel-Lemire. Returns false when the result can't be decided from the 128-bit
        // approximation of 5^q (then Exact decides).

        private const int SmallestPowerOfTen = -342;
        private const int LargestPowerOfTen = 308;

        private static bool EiselLemire(ulong w, int q, out double value)
        {
            value = 0;
            if (q < SmallestPowerOfTen) return true;                       // rounds to zero
            if (q > LargestPowerOfTen) { value = double.PositiveInfinity; return true; }

            int lz = LeadingZeros(w);
            w <<= lz;

            ulong hi, lo;
            int index = 2 * (q - SmallestPowerOfTen);
            Mul64(w, PowersOfFive[index], out hi, out lo);
            const ulong precisionMask = 0xFFFFFFFFFFFFFFFFUL >> 55;
            if ((hi & precisionMask) == precisionMask)
            {
                ulong hi2, lo2;
                Mul64(w, PowersOfFive[index + 1], out hi2, out lo2);
                ulong newLo = lo + hi2;
                if (newLo < lo) hi++;
                lo = newLo;
                // Lower bits that could still carry: let exact arithmetic decide. (Outside
                // q = -27..55, where the 128-bit approximation isn't exact.)
                if (lo == 0xFFFFFFFFFFFFFFFFUL && (q < -27 || q > 55)) return false;
            }

            int upperbit = (int)(hi >> 63);
            int shift = upperbit + 64 - 52 - 3;
            ulong mantissa = hi >> shift;
            int power2 = (int)((((152170 + 65536) * q) >> 16) + 63) + upperbit - lz - (-1023);

            if (power2 <= 0)
            {
                // Subnormal
                if (-power2 + 1 >= 64)
                {
                    value = 0;
                    return true;
                }
                mantissa >>= -power2 + 1;
                mantissa += mantissa & 1;
                mantissa >>= 1;
                power2 = mantissa < (1UL << 52) ? 0 : 1;
                value = Assemble(mantissa, power2);
                return true;
            }

            // A product exactly halfway between two doubles: round to even.
            if (lo <= 1 && q >= -4 && q <= 23 && (mantissa & 3) == 1)
            {
                if ((mantissa << shift) == hi) mantissa &= ~1UL;
            }
            mantissa += mantissa & 1;
            mantissa >>= 1;
            if (mantissa >= (2UL << 52))
            {
                mantissa = 1UL << 52;
                power2++;
            }
            mantissa &= ~(1UL << 52);
            if (power2 >= 0x7FF)
            {
                value = double.PositiveInfinity;
                return true;
            }
            value = Assemble(mantissa, power2);
            return true;
        }

        private static double Assemble(ulong mantissa, int biasedExponent)
        {
            return BitConverter.Int64BitsToDouble((long)(((ulong)biasedExponent << 52) | (mantissa & ((1UL << 52) - 1))));
        }

        private static int LeadingZeros(ulong x)
        {
            int n = 0;
            if ((x & 0xFFFFFFFF00000000UL) == 0) { n += 32; x <<= 32; }
            if ((x & 0xFFFF000000000000UL) == 0) { n += 16; x <<= 16; }
            if ((x & 0xFF00000000000000UL) == 0) { n += 8; x <<= 8; }
            if ((x & 0xF000000000000000UL) == 0) { n += 4; x <<= 4; }
            if ((x & 0xC000000000000000UL) == 0) { n += 2; x <<= 2; }
            if ((x & 0x8000000000000000UL) == 0) { n += 1; }
            return n;
        }

        // 64 x 64 -> 128-bit product.
        internal static void Mul64(ulong a, ulong b, out ulong hi, out ulong lo)
        {
            ulong aLo = (uint)a, aHi = a >> 32, bLo = (uint)b, bHi = b >> 32;
            ulong p0 = aLo * bLo, p1 = aLo * bHi, p2 = aHi * bLo, p3 = aHi * bHi;
            ulong mid = (p0 >> 32) + (uint)p1 + (uint)p2;
            lo = (mid << 32) | (uint)p0;
            hi = p3 + (p1 >> 32) + (p2 >> 32) + (mid >> 32);
        }

        // 128-bit approximations of 5^q, q = -342 .. 308, as (high, low) pairs: for q >= 0 the
        // leading 128 bits of 5^q (truncated); for q < 0 those of 2^b / 5^-q, plus one.
        // (fast_float's table, computed here rather than written out.)
        private static readonly ulong[] PowersOfFive = MakePowersOfFive();

        private static ulong[] MakePowersOfFive()
        {
            var t = new ulong[2 * (LargestPowerOfTen - SmallestPowerOfTen + 1)];
            BigInteger two128 = BigInteger.One << 128, two127 = BigInteger.One << 127;
            BigInteger mask64 = (BigInteger.One << 64) - 1;
            int k = 0;
            for (int q = SmallestPowerOfTen; q <= LargestPowerOfTen; q++)
            {
                BigInteger c;
                if (q < 0)
                {
                    BigInteger power5 = BigInteger.Pow(5, -q);
                    int z = 0;
                    while ((BigInteger.One << z) < power5) z++;
                    if (q >= -27)
                    {
                        c = (BigInteger.One << (z + 127)) / power5 + 1;
                    }
                    else
                    {
                        c = (BigInteger.One << (2 * z + 128)) / power5 + 1;
                        while (c >= two128) c >>= 1;
                    }
                }
                else
                {
                    c = BigInteger.Pow(5, q);
                    while (c < two127) c <<= 1;
                    while (c >= two128) c >>= 1;
                }
                t[k++] = (ulong)(c >> 64);
                t[k++] = (ulong)(c & mask64);
            }
            return t;
        }

        // ---------------------------------------------------------------------------------
        // Exact: the digits as a BigInteger ratio, rounded to the nearest double. Slow; for
        // the few inputs Eisel-Lemire can't decide (and as the reference in the tests).

        internal static double Exact(string s, string decimalSeparator)
        {
            // Re-read the digits and exponent (s has already matched the grammar).
            BigInteger digits = BigInteger.Zero;
            int exp10 = 0;
            int p = 0, n = s.Length;
            while (p < n && (s[p] == ' ' || s[p] == '+' || s[p] == '-')) p++;
            bool inFraction = false;
            while (p < n)
            {
                char c = s[p];
                if (c >= '0' && c <= '9')
                {
                    digits = digits * 10 + (c - '0');
                    if (inFraction) exp10--;
                    p++;
                }
                else if (!inFraction && decimalSeparator.Length > 0 && p + decimalSeparator.Length <= n &&
                    string.CompareOrdinal(s, p, decimalSeparator, 0, decimalSeparator.Length) == 0)
                {
                    inFraction = true;
                    p += decimalSeparator.Length;
                }
                else
                {
                    break;
                }
            }
            if (p < n && (s[p] == 'e' || s[p] == 'E'))
            {
                p++;
                bool neg = false;
                if (s[p] == '+' || s[p] == '-') { neg = s[p] == '-'; p++; }
                int e = 0;
                while (p < n && s[p] >= '0' && s[p] <= '9')
                {
                    if (e < 100000) e = e * 10 + (s[p] - '0');
                    p++;
                }
                exp10 += neg ? -e : e;
            }
            return RatioToDouble(digits, exp10);
        }

        // digits * 10^exp10, correctly rounded (ties to even); +Infinity on overflow.
        internal static double RatioToDouble(BigInteger digits, int exp10)
        {
            if (digits.IsZero) return 0;
            if (exp10 > 400) return double.PositiveInfinity;
            if (exp10 < -800) return 0;
            BigInteger num = digits, den = BigInteger.One;
            if (exp10 >= 0) num *= BigInteger.Pow(10, exp10);
            else den = BigInteger.Pow(10, -exp10);

            // Find e with 2^52 <= num / den / 2^e < 2^53 (or e = -1074 for subnormals).
            int e = BitLength(num) - BitLength(den) - 53;
            BigInteger quotient, remainder, scaledDen;
            while (true)
            {
                if (e < -1074) e = -1074;
                Divide(num, den, e, out quotient, out remainder, out scaledDen);
                if (quotient >= (BigInteger.One << 53)) { e++; continue; }
                if (quotient < (BigInteger.One << 52) && e > -1074) { e--; continue; }
                break;
            }
            // Round half to even
            BigInteger twice = remainder * 2;
            int cmp = twice.CompareTo(scaledDen);
            if (cmp > 0 || (cmp == 0 && !quotient.IsEven)) quotient += 1;
            if (quotient == (BigInteger.One << 53))
            {
                quotient = BigInteger.One << 52;
                e++;
            }
            if (e > 971) return double.PositiveInfinity;
            ulong m = (ulong)quotient;
            if (m < (1UL << 52)) return Assemble(m, 0);   // subnormal (e = -1074)
            return Assemble(m, e + 52 + 1023);
        }

        // quotient = floor(num / (den * 2^e)), with the divisor actually used.
        private static void Divide(BigInteger num, BigInteger den, int e, out BigInteger quotient, out BigInteger remainder, out BigInteger scaledDen)
        {
            if (e >= 0)
            {
                scaledDen = den << e;
                quotient = BigInteger.DivRem(num, scaledDen, out remainder);
            }
            else
            {
                scaledDen = den;
                quotient = BigInteger.DivRem(num << -e, den, out remainder);
            }
        }

        private static int BitLength(BigInteger x)
        {
            byte[] bytes = x.ToByteArray();
            int top = bytes.Length - 1;
            while (top > 0 && bytes[top] == 0) top--;
            int bits = top * 8;
            int b = bytes[top];
            while (b != 0) { bits++; b >>= 1; }
            return bits;
        }
    }
}
