using System;
using CSVReadWrite.AddIn;
using CSVReadWrite.AddIn.Core;

namespace CSVReadWrite.AddIn.TestHarness
{
    // Tests of the core and of the COM-side conversions that need neither Excel nor VBA.
    // Run: dotnet run --project CSVReadWrite.AddIn.TestHarness. Exit code 0 if all pass.
    internal static class Program
    {
        private static int _pass;
        private static int _fail;

        private static int Main(string[] args)
        {
            // "bench [-ct NDB] [-reps n] <file>...": times the core's CSVRead alone (no Excel, no
            // marshalling), with the given ConvertTypes (default FALSE).
            if (args.Length > 0 && args[0] == "bench")
            {
                object ct = false;
                int reps = 5;
                for (int a = 1; a < args.Length; a++)
                {
                    if (args[a] == "-ct") ct = args[++a];
                    else if (args[a] == "-reps") reps = int.Parse(args[++a]);
                    else Bench(args[a], ct, reps);
                }
                return 0;
            }
            SmokeTests();
            NumberParserTests.Run(Check);
            Console.WriteLine();
            Console.WriteLine("Passed " + _pass + ", failed " + _fail);
            return _fail == 0 ? 0 : 1;
        }

        private static void Bench(string file, object convertTypes, int reps)
        {
            double best = double.MaxValue;
            object result = null;
            string phases = "";
            for (int r = 0; r < reps; r++)
            {
                result = null;
                GC.Collect();
                object headerRow = null;
                var sw = System.Diagnostics.Stopwatch.StartNew();
                result = CsvReader.CSVRead(file, convertTypes, null, false, "Y-M-D", "", false, 0, 0, 1, 0, 0,
                    null, null, null, null, null, "", ref headerRow, CallContext.Com);
                double t = sw.Elapsed.TotalSeconds;
                if (t < best)
                {
                    best = t;
                    phases = "read " + CsvReader.DiagRead.ToString("0.000") + ", parse " + CsvReader.DiagParse.ToString("0.000") +
                        ", build result " + CsvReader.DiagAssemble.ToString("0.000");
                }
            }
            var arr = result as Array;
            Console.WriteLine(System.IO.Path.GetFileName(file) + "\tConvertTypes " + convertTypes + "\t" +
                (arr == null ? Describe(result) : arr.GetLength(0) + "x" + arr.GetLength(1)) + "\tcore best of " + reps + ": " +
                best.ToString("0.000") + " s (" + phases + ")");
        }

        private static void SmokeTests()
        {
            var result = SmokeTest.Run(null, "Harness") as object[,];
            Check("SmokeTest returns a 4x2 array", result != null && result.GetLength(0) == 4 && result.GetLength(1) == 2, result);
            Check("SmokeTest reports the caller", result != null && Equals(result[1, 1], "Harness"), result == null ? null : result[1, 1]);

            object error = SmokeTest.Run("error", "Harness");
            Check("SmokeTest error string has VBA's ReThrow format",
                error is string && ((string)error).StartsWith("#CSVReadWriteSmokeTest: ") && ((string)error).EndsWith("!"), error);

            var rebased = ComServer.ForVba(new object[,] { { 1, 2 }, { 3, 4 } }) as Array;
            Check("ForVba rebases to 1-based",
                rebased != null && rebased.GetLowerBound(0) == 1 && rebased.GetLowerBound(1) == 1 && Equals(rebased.GetValue(2, 1), 3), rebased);

            Check("ComServer.IsOmitted recognises early-bound DISP_E_PARAMNOTFOUND",
                ComServer.IsOmitted(unchecked((int)0x80020004)) && ComServer.IsOmitted(System.Reflection.Missing.Value) && !ComServer.IsOmitted(0), null);
        }

        // Failures say what was observed.
        private static void Check(string name, bool ok, object observed)
        {
            if (ok)
            {
                _pass++;
                Console.WriteLine("PASS " + name);
            }
            else
            {
                _fail++;
                Console.WriteLine("FAIL " + name + " - observed: " + Describe(observed));
            }
        }

        private static string Describe(object value)
        {
            if (value == null) return "null";
            var arr = value as Array;
            if (arr == null) return value.GetType().Name + " " + value;
            var parts = new System.Collections.Generic.List<string>();
            foreach (object o in arr) parts.Add(Convert.ToString(o));
            return value.GetType().Name + " rank " + arr.Rank + " {" + string.Join(", ", parts) + "}";
        }
    }
}
