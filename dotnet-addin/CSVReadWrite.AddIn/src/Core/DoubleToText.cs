using System;
using System.Numerics;
using System.Text;

namespace CSVReadWrite.AddIn.Core
{
    // A double as the shortest decimal text that reads back as the same double, laid out as
    // CSVWrite has always written it: as VBA's CStr when 15 or fewer significant digits suffice
    // (CStr's 15-digit text is then exactly those digits), otherwise as .NET's "G16" or "G17".
    //
    // The digits come from Schubfach (R. Giulietti, "The Schubfach way to render doubles", 2020),
    // following A. Bolz's C++ implementation (github.com/abolz/Drachennest, Boost licence). Of
    // the decimals that read back as v, it finds one with the fewest digits, the closest to v of
    // those. So for 16 digits it gives v rounded to 16 digits (as G16), and for 17, to 17.
    internal static class DoubleToText
    {
        // Appends the text for d and returns true; false (appending nothing) for zero, NaN and
        // infinities, which the caller writes as CStr does.
        internal static bool TryAppendShortest(StringBuilder sb, double d, string decimalSeparator)
        {
            ulong bits = (ulong)BitConverter.DoubleToInt64Bits(d);
            ulong ieeeSignificand = bits & ((1UL << 52) - 1);
            int ieeeExponent = (int)(bits >> 52) & 0x7FF;
            if (ieeeExponent == 0x7FF || (ieeeExponent == 0 && ieeeSignificand == 0)) return false;

            ulong digits;
            int exponent;
            ToDecimal(ieeeSignificand, ieeeExponent, out digits, out exponent);
            while (digits % 10 == 0)
            {
                digits /= 10;
                exponent++;
            }

            // The digits, most significant first
            var buffer = new char[17];
            int n = 0;
            for (ulong t = digits; t > 0; t /= 10) n++;
            for (int i = n - 1; i >= 0; i--)
            {
                buffer[i] = (char)('0' + (int)(digits % 10));
                digits /= 10;
            }

            // x: the decimal exponent of the leading digit (d.ddd x 10^x)
            int x = n - 1 + exponent;
            bool fixedLayout = n <= 15
                ? x <= 14 && n - 1 - x <= 15     // CStr: at most 15 places after the separator
                : x >= -4 && x < (n == 16 ? 16 : 17);   // .NET "G16"/"G17"

            if ((long)bits < 0) sb.Append('-');
            if (!fixedLayout)
            {
                sb.Append(buffer[0]);
                if (n > 1) sb.Append(decimalSeparator).Append(buffer, 1, n - 1);
                sb.Append('E').Append(x < 0 ? '-' : '+');
                int ax = Math.Abs(x);
                if (ax < 10) sb.Append('0');
                sb.Append(ax);
            }
            else if (x < 0)
            {
                sb.Append('0').Append(decimalSeparator).Append('0', -x - 1).Append(buffer, 0, n);
            }
            else if (n <= x + 1)
            {
                sb.Append(buffer, 0, n).Append('0', x + 1 - n);
            }
            else
            {
                sb.Append(buffer, 0, x + 1).Append(decimalSeparator).Append(buffer, x + 1, n - x - 1);
            }
            return true;
        }

        // Schubfach (Bolz's ToDecimal64): v = digits x 10^exponent, v finite and non-zero.
        // digits may have trailing zeros.
        internal static void ToDecimal(ulong ieeeSignificand, int ieeeExponent, out ulong digits, out int exponent)
        {
            const int exponentBias = 1023 + 52;
            ulong c;
            int q;
            if (ieeeExponent != 0)
            {
                c = (1UL << 52) | ieeeSignificand;
                q = ieeeExponent - exponentBias;
                // An integer: exact
                if (0 <= -q && -q < 53 && (c & ((1UL << -q) - 1)) == 0)
                {
                    digits = c >> -q;
                    exponent = 0;
                    return;
                }
            }
            else
            {
                c = ieeeSignificand;
                q = 1 - exponentBias;
            }

            bool isEven = (c & 1) == 0;
            bool lowerBoundaryIsCloser = ieeeSignificand == 0 && ieeeExponent > 1;

            ulong cbl = 4 * c - 2 + (lowerBoundaryIsCloser ? 1UL : 0UL);
            ulong cb = 4 * c;
            ulong cbr = 4 * c + 2;

            // floor(log10(2^q)), or floor(log10(3/4 2^q)) when the lower boundary is closer
            int k = (q * 1262611 - (lowerBoundaryIsCloser ? 524031 : 0)) >> 22;
            int h = q + FloorLog2Pow10(-k) + 1;   // in [1, 4]

            int index = 2 * (-k - MinPow10);
            ulong gHi = Pow10[index], gLo = Pow10[index + 1];
            ulong vbl = RoundToOdd(gHi, gLo, cbl << h);
            ulong vb = RoundToOdd(gHi, gLo, cb << h);
            ulong vbr = RoundToOdd(gHi, gLo, cbr << h);

            ulong lower = vbl + (isEven ? 0UL : 1UL);
            ulong upper = vbr - (isEven ? 0UL : 1UL);

            ulong s = vb / 4;
            if (s >= 10)
            {
                ulong sp = s / 10;
                ulong sp40 = 40 * sp;
                bool upInside = lower <= sp40;
                bool wpInside = sp40 + 40 <= upper;
                if (upInside != wpInside)   // (at most one of them is inside)
                {
                    digits = sp + (wpInside ? 1UL : 0UL);
                    exponent = k + 1;
                    return;
                }
            }

            bool uInside = lower <= 4 * s;
            bool wInside = 4 * s + 4 <= upper;
            if (uInside != wInside)
            {
                digits = s + (wInside ? 1UL : 0UL);
                exponent = k;
                return;
            }

            ulong mid = 4 * s + 2;
            bool roundUp = vb > mid || (vb == mid && (s & 1) != 0);
            digits = s + (roundUp ? 1UL : 0UL);
            exponent = k;
        }

        // floor(log2(10^e)), for e in [-1650, 1650]
        internal static int FloorLog2Pow10(int e)
        {
            return (e * 1741647) >> 19;
        }

        private static ulong RoundToOdd(ulong gHi, ulong gLo, ulong cp)
        {
            ulong xHi, xLo, yHi, yLo;
            NumberParser.Mul64(gLo, cp, out xHi, out xLo);
            NumberParser.Mul64(gHi, cp, out yHi, out yLo);
            ulong zLo = yLo + xHi;
            ulong zHi = yHi + (zLo < yLo ? 1UL : 0UL);
            return zHi | (zLo > 1 ? 1UL : 0UL);
        }

        internal const int MinPow10 = -292, MaxPow10 = 326;

        // 10^e, e = MinPow10 .. MaxPow10, as 128-bit (high, low) pairs g with 2^127 <= g < 2^128:
        // g = floor(10^e x 2^(127 - floor(log2(10^e)))) + 1, rounded up even when exact.
        // (Bolz's table, computed here like NumberParser's rather than written out.)
        internal static readonly ulong[] Pow10 = MakePow10();

        private static ulong[] MakePow10()
        {
            var t = new ulong[2 * (MaxPow10 - MinPow10 + 1)];
            BigInteger mask64 = (BigInteger.One << 64) - 1;
            int i = 0;
            for (int e = MinPow10; e <= MaxPow10; e++)
            {
                BigInteger g;
                if (e >= 0)
                {
                    BigInteger p = BigInteger.Pow(10, e);
                    int length = BitLength(p);
                    g = (length <= 128 ? p << (128 - length) : p >> (length - 128)) + 1;
                }
                else
                {
                    BigInteger p = BigInteger.Pow(10, -e);
                    g = (BigInteger.One << (127 + BitLength(p))) / p + 1;
                }
                t[i++] = (ulong)(g >> 64);
                t[i++] = (ulong)(g & mask64);
            }
            return t;
        }

        internal static int BitLength(BigInteger x)
        {
            int n = 0;
            while (x > ulong.MaxValue)
            {
                x >>= 64;
                n += 64;
            }
            for (ulong u = (ulong)x; u != 0; u >>= 1) n++;
            return n;
        }
    }
}
