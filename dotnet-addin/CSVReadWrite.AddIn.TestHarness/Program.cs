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
            // "bench [-ct NDB] [-reps n] [-presize 0|1] [-numrows n] [-skip n] [-discard 0|1] <file>...": times the core's CSVRead alone (no Excel, no
            // marshalling), with the given ConvertTypes (default FALSE).
            if (args.Length > 0 && args[0] == "bench")
            {
                object ct = false;
                int reps = 5;
                for (int a = 1; a < args.Length; a++)
                {
                    if (args[a] == "-ct") ct = args[++a];
                    else if (args[a] == "-reps") reps = int.Parse(args[++a]);
                    else if (args[a] == "-presize") Parser.PresizeFieldArrays = args[++a] != "0";
                    else if (args[a] == "-numrows") _benchNumRows = int.Parse(args[++a]);
                    else if (args[a] == "-skip") _benchSkipToRow = int.Parse(args[++a]);
                    else if (args[a] == "-discard") Parser.DiscardSkippedText = args[++a] != "0";
                    else Bench(args[a], ct, reps);
                }
                return 0;
            }
            // "parallelcheck <folder>": CSVRead of every file in folder must give identical results
            // however the field arrays are sized and on however many threads the cells are built.
            if (args.Length > 1 && args[0] == "parallelcheck")
            {
                ParallelCheck(args[1]);
                Console.WriteLine("Passed " + _pass + ", failed " + _fail);
                return _fail == 0 ? 0 : 1;
            }
            // "streamcheck <folder>": CSVRead of every file in folder read whole must equal the same
            // rows read through the streaming path (NumRows = the number of rows returned).
            if (args.Length > 1 && args[0] == "streamcheck")
            {
                StreamCheck(args[1]);
                Console.WriteLine("Passed " + _pass + ", failed " + _fail);
                return _fail == 0 ? 0 : 1;
            }
            // "streamgen <n> <folder>": n generated well-formed files, bigger than the streaming
            // path's 5,000-character chunks, with one- and multi-character delimiters, mixed line
            // endings, quoted fields, comments and empty lines: streamed reads must equal whole ones.
            if (args.Length > 2 && args[0] == "streamgen")
            {
                StreamGen(int.Parse(args[1]), args[2]);
                Console.WriteLine("Passed " + _pass + ", failed " + _fail);
                return _fail == 0 ? 0 : 1;
            }
            // "phases <file>": times reading the file alone, and reading plus parsing (ANSI file).
            if (args.Length > 1 && args[0] == "phases")
            {
                try {
                for (int rep = 0; rep < 3; rep++)
                {
                    GC.Collect();
                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    int origLen;
                    using (var ts = new TextSource(args[1], "windows-1252")) ts.ReadAllTerminated(out origLen);
                    double tRead = sw.Elapsed.TotalSeconds;
                    GC.Collect();
                    sw.Restart();
                    object hr = null;
                    ParseResult pr;
                    using (var ts = new TextSource(args[1], "windows-1252"))
                        pr = Parser.ParseCSVContents(null, ts, Vba.DQ, ",", "", false, false, 1, 0, 0, 0, ref hr);
                    double tParse = sw.Elapsed.TotalSeconds;
                    Console.WriteLine("read " + tRead.ToString("0.000") + " s; read+parse " + tParse.ToString("0.000") +
                        " s; fields " + pr.NumFields);
                }
                } catch (Exception ex) { Console.WriteLine(ex.ToString()); Console.WriteLine("peak " + System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64 / 1e9); }
                return 0;
            }
            // "benchwrite [rows cols]": times the core's CSVWrite of random doubles, and its parts.
            if (args.Length > 0 && args[0] == "benchwrite")
            {
                BenchWrite(args.Length > 2 ? int.Parse(args[1]) : 1000, args.Length > 2 ? int.Parse(args[2]) : 1000, false);
                BenchWrite(args.Length > 2 ? int.Parse(args[1]) : 1000, args.Length > 2 ? int.Parse(args[2]) : 1000, true);
                return 0;
            }
            // "doubletext n": DoubleToText against the algorithm it replaced, n doubles of each kind
            if (args.Length > 1 && args[0] == "doubletext")
            {
                DoubleToTextTests.Run(Check, int.Parse(args[1]));
                Console.WriteLine("Passed " + _pass + ", failed " + _fail);
                return _fail == 0 ? 0 : 1;
            }
            ConversionTests();
            MissingStringsTests();
            HeaderRowTests();
            IntelliSenseFileTests();
            WriteDelimiterTests();
            AnsiCodePageTests();
            ReviewFindingTests();
            ReviewFindingTests2();
            CommaDecimalTests();
            BatchATests();
            Item18Tests();
            Item20Tests();
            VersionTests();
            StreamBoundaryTests();
            NumberParserTests.Run(Check);
            DoubleToTextTests.Run(Check, 100000);
            Console.WriteLine();
            Console.WriteLine("Passed " + _pass + ", failed " + _fail);
            return _fail == 0 ? 0 : 1;
        }

        private static int _benchNumRows;
        private static int _benchSkipToRow;

        private static void Bench(string file, object convertTypes, int reps)
        {
            double best = double.MaxValue;
            object result = null;
            for (int r = 0; r < reps; r++)
            {
                result = null;
                GC.Collect();
                object headerRow = null;
                var sw = System.Diagnostics.Stopwatch.StartNew();
                result = CsvReader.CSVRead(file, convertTypes, null, false, "Y-M-D", "", false, 0, _benchSkipToRow, 1, _benchNumRows, 0,
                    null, null, null, null, null, "", ref headerRow, CallContext.Com);
                double t = sw.Elapsed.TotalSeconds;
                if (t < best) best = t;
            }
            var arr = result as Array;
            Console.WriteLine(System.IO.Path.GetFileName(file) + "\tConvertTypes " + convertTypes + (Parser.PresizeFieldArrays ? "" : " (not presized)") + "\t" +
                (arr == null ? Describe(result) : arr.GetLength(0) + "x" + arr.GetLength(1)) + "\tcore best of " + reps + ": " +
                best.ToString("0.000") + " s; peak working set " +
                (System.Diagnostics.Process.GetCurrentProcess().PeakWorkingSet64 / 1e9).ToString("0.0") + " GB");
        }

        // Reads every file in folder several ways that must agree: the reference (cells built on
        // one thread, field arrays grown as needed, as before presizing) against presized field
        // arrays with the cells built on one thread and in as many chunks as possible.
        private static void ParallelCheck(string folder)
        {
            var contexts = new[]
            {
                CallContext.Com,
                // A short string limit, so that many files fail: the error must be the same one.
                new CallContext { FromWorksheet = true, LowerBound = 0, MaxStringLength = 255 },
            };
            object[] convertTypes = { false, true, "NDBET", "NDBQ", "K", "BEQ", "T" };
            int[] skipToRows = { 0, 3 };
            int savedThreshold = CsvReader.ParallelThreshold, savedChunk = CsvReader.MinChunkSize;
            int compared = 0, errors = 0;
            try
            {
                foreach (string file in System.IO.Directory.GetFiles(folder))
                    foreach (var context in contexts)
                        foreach (object ct in convertTypes)
                            foreach (int skipToRow in skipToRows)
                                foreach (bool commentsAndEmpty in new[] { false, true })
                                {
                                    Func<bool, bool, Tuple<object, object>> read = (presize, parallel) =>
                                    {
                                        Parser.PresizeFieldArrays = presize;
                                        CsvReader.ParallelThreshold = parallel ? 1 : int.MaxValue;
                                        CsvReader.MinChunkSize = parallel ? 1 : savedChunk;
                                        object hr = null;
                                        object data = CsvReader.CSVRead(file, ct, null, false, "Y-M-D", commentsAndEmpty ? "#" : "",
                                            commentsAndEmpty, 0, skipToRow, 1, 0, 0, null, null, null, null, null, "", ref hr, context);
                                        return Tuple.Create(data, hr);
                                    };
                                    var reference = read(false, false);
                                    compared++;
                                    if (reference.Item1 is string && ((string)reference.Item1).StartsWith("#")) errors++;
                                    foreach (var variant in new[] { Tuple.Create(true, false), Tuple.Create(true, true) })
                                    {
                                        var r = read(variant.Item1, variant.Item2);
                                        if (!SameValue(reference.Item1, r.Item1) || !SameValue(reference.Item2, r.Item2))
                                            Check(System.IO.Path.GetFileName(file) + " ConvertTypes " + ct + (context.FromWorksheet ? " worksheet" : " COM") +
                                                " SkipToRow " + skipToRow + (commentsAndEmpty ? " comments" : "") + (variant.Item2 ? " parallel" : " serial") +
                                                ": " + Describe(reference.Item1) + " vs " + Describe(r.Item1), false, null);
                                    }
                                }
            }
            finally
            {
                Parser.PresizeFieldArrays = true;
                CsvReader.ParallelThreshold = savedThreshold;
                CsvReader.MinChunkSize = savedChunk;
            }
            Check("parallelcheck compared " + compared + " reads three ways, " + errors + " of them errors", compared > 0, compared);
        }

        private static void StreamCheck(string folder)
        {
            object[] convertTypes = { false, true, "NDBETQ", "K" };
            int compared = 0, errors = 0;
            foreach (string file in System.IO.Directory.GetFiles(folder))
                foreach (object ct in convertTypes)
                    foreach (bool commentsAndEmpty in new[] { false, true })
                        foreach (int skipToRow in new[] { 0, 3 })
                            foreach (int headerRowNum in new[] { 0, 1 })
                        {
                            Func<int, Tuple<object, object>> read = numRows =>
                            {
                                object hr = null;
                                object data = CsvReader.CSVRead(file, ct, null, false, "Y-M-D", commentsAndEmpty ? "#" : "",
                                    commentsAndEmpty, headerRowNum, skipToRow, 1, numRows, 0, null, null, null, null, null, "", ref hr, CallContext.Com);
                                return Tuple.Create(data, hr);
                            };
                            string what = System.IO.Path.GetFileName(file) + " ConvertTypes " + ct + " SkipToRow " + skipToRow +
                                " HeaderRowNum " + headerRowNum + (commentsAndEmpty ? " comments" : "");
                            var whole = read(0);
                            compared++;
                            var wholeArray = whole.Item1 as Array;
                            if (wholeArray == null) { errors++; continue; }
                            // The rows the whole read returned, read through the streaming path
                            // (NumRows > 0), whose result has exactly NumRows rows: keeping all
                            // the text, as the VBA does, and discarding skipped text after every row.
                            int n = wholeArray.GetLength(0);
                            Parser.DiscardSkippedText = false;
                            var kept = read(n);
                            Parser.DiscardSkippedText = true;
                            int chunk = Parser.DiscardChunk;
                            Parser.DiscardChunk = 1;
                            var discarded = read(n);
                            Parser.DiscardChunk = chunk;
                            if (!SameValue(whole.Item1, kept.Item1) || !SameValue(whole.Item2, kept.Item2))
                                Check(what + ": whole " + Describe(whole.Item1) + " vs streamed " + Describe(kept.Item1), false, null);
                            if (!SameValue(kept.Item1, discarded.Item1) || !SameValue(kept.Item2, discarded.Item2))
                                Check(what + ": DISCARD streamed " + Describe(kept.Item1) + " vs discarding " + Describe(discarded.Item1), false, null);
                        }
            Check("streamcheck compared " + compared + " reads, " + errors + " of them errors (not streamed)", compared > 0, compared);
        }

        // Same type and value; doubles bit for bit; arrays element by element with the same bounds.
        private static void StreamGen(int numFiles, string folder)
        {
            var rnd = new Random(12345);
            string[] delimiters = { ",", "\t", "::", ":-:" };
            string[] lineEndings = { "\r\n", "\n", "\r" };
            const string plain = "abcxyz 0123456789.-é✓";
            System.IO.Directory.CreateDirectory(folder);
            int compared = 0, skipped = 0;
            for (int f = 0; f < numFiles; f++)
            {
                string delimiter = delimiters[f % delimiters.Length];
                bool mixedEndings = rnd.Next(3) == 0;
                string fixedEnding = lineEndings[rnd.Next(lineEndings.Length)];
                var sb = new System.Text.StringBuilder();
                int targetLength = rnd.Next(2000, 60000);
                int numCols = rnd.Next(1, 12);
                while (sb.Length < targetLength)
                {
                    int r = rnd.Next(40);
                    if (r == 0) sb.Append("#comment" + delimiter + "x");
                    else if (r == 1) { /* empty line */ }
                    else
                    {
                        for (int c = 0; c < numCols; c++)
                        {
                            if (c > 0) sb.Append(delimiter);
                            int kind = rnd.Next(10);
                            if (kind == 0) continue; // empty field
                            if (kind == 1)
                            {
                                // Quoted, holding a delimiter, a line ending or a doubled quote
                                string[] inner = { delimiter, "\r\n", "\n", "\r", "\"\"", "x" };
                                sb.Append('"').Append("q").Append(inner[rnd.Next(inner.Length)]).Append("q").Append('"');
                                continue;
                            }
                            int len = rnd.Next(0, kind == 2 ? 300 : 12);
                            for (int k = 0; k < len; k++) sb.Append(plain[rnd.Next(plain.Length)]);
                        }
                    }
                    sb.Append(mixedEndings ? lineEndings[rnd.Next(lineEndings.Length)] : fixedEnding);
                }
                // Sometimes no line ending at the end of the file
                if (rnd.Next(2) == 0) sb.Length -= sb[sb.Length - 1] == '\n' && sb.Length > 1 && sb[sb.Length - 2] == '\r' ? 2 : 1;
                string file = System.IO.Path.Combine(folder, "gen" + f + ".csv");
                System.IO.File.WriteAllText(file, sb.ToString(), new System.Text.UTF8Encoding(rnd.Next(2) == 0));

                foreach (bool commentsAndEmpty in new[] { false, true })
                    foreach (bool ignoreRepeated in new[] { false, true })
                    foreach (int skipToRow in new[] { 0, 1 + rnd.Next(1, 40) })
                        foreach (object ct in new object[] { false, "NDB" })
                        {
                            Func<object, int, Tuple<object, object>> read = (delim, numRows) =>
                            {
                                object hr = null;
                                object data = CsvReader.CSVRead(file, ct, delim, ignoreRepeated, "Y-M-D", commentsAndEmpty ? "#" : "",
                                    commentsAndEmpty, 1, skipToRow, 1, numRows, 0, null, null, null, null, null, "", ref hr, CallContext.Com);
                                return Tuple.Create(data, hr);
                            };
                            string what = "gen" + f + ".csv delimiter " + Escape(delimiter) + " SkipToRow " + skipToRow + " ConvertTypes " + ct +
                                (commentsAndEmpty ? " comments" : "") + (ignoreRepeated ? " IgnoreRepeated" : "");
                            foreach (object delim in new object[] { delimiter, false })
                            {
                                if (delim is bool && (commentsAndEmpty || ignoreRepeated || !(ct is bool))) continue;
                                var whole = read(delim, 0);
                                compared++;
                                var wholeArray = whole.Item1 as Array;
                                if (wholeArray == null) { skipped++; continue; }
                                int n = wholeArray.GetLength(0);
                                var streamed = read(delim, n);
                                int chunk = Parser.DiscardChunk;
                                Parser.DiscardChunk = 1;
                                var discarded = read(delim, n);
                                Parser.DiscardChunk = chunk;
                                string w = what + (delim is bool ? " Delimiter FALSE" : "");
                                if (!SameValue(whole.Item1, streamed.Item1) || !SameValue(whole.Item2, streamed.Item2))
                                    Check(w + ": whole " + Describe(whole.Item1) + " vs streamed " + Describe(streamed.Item1), false, null);
                                if (!SameValue(whole.Item1, discarded.Item1) || !SameValue(whole.Item2, discarded.Item2))
                                    Check(w + ": whole " + Describe(whole.Item1) + " vs streamed, discarding " + Describe(discarded.Item1), false, null);
                            }
                        }
            }
            Check("streamgen compared " + (compared - skipped) + " whole reads with streamed ones (" + skipped + " whole reads were errors, as SkipToRow was beyond the end)", compared > skipped, compared);
        }

        private static string Escape(string s)
        {
            return s.Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");
        }

        private static bool SameValue(object a, object b)
        {
            if (a == null || b == null) return a == null && b == null;
            if (a.GetType() != b.GetType()) return false;
            var aa = a as Array;
            if (aa != null)
            {
                var ab = (Array)b;
                if (aa.Rank != ab.Rank) return false;
                for (int d = 0; d < aa.Rank; d++)
                    if (aa.GetLowerBound(d) != ab.GetLowerBound(d) || aa.GetLength(d) != ab.GetLength(d)) return false;
                var ea = aa.GetEnumerator();
                var eb = ab.GetEnumerator();
                while (ea.MoveNext() && eb.MoveNext())
                    if (!SameValue(ea.Current, eb.Current)) return false;
                return true;
            }
            if (a is double) return BitConverter.DoubleToInt64Bits((double)a) == BitConverter.DoubleToInt64Bits((double)b);
            return a.Equals(b);
        }

        private static void BenchWrite(int rows, int cols, bool round)
        {
            var rng = new Random(1);
            var grid = (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
            for (int i = 1; i <= rows; i++)
                for (int j = 1; j <= cols; j++)
                    grid[i, j] = round ? rng.Next(100000) / 100.0 : rng.NextDouble();
            string file = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "benchwrite.csv");
            Console.WriteLine(rows + "x" + cols + (round ? " 2-decimal doubles" : " random doubles"));
            for (int rep = 0; rep < 3; rep++)
            {
                var sw = System.Diagnostics.Stopwatch.StartNew();
                string r = CsvWriter.CSVWrite(grid, file, true, null, null, null, null, null, null, null, CallContext.Com);
                double tAll = sw.Elapsed.TotalSeconds;

                sw.Restart();
                long len = 0;
                foreach (object x in grid) len += OleAut.CStr((double)x).Length;
                double tCStr = sw.Elapsed.TotalSeconds;

                sw.Restart();
                double v;
                foreach (object x in grid) NumberParser.TryParse(OleAut.CStr((double)x), ".", out v);
                double tCStrParse = sw.Elapsed.TotalSeconds - tCStr;

                sw.Restart();
                foreach (object x in grid) len += ((double)x).ToString("R", System.Globalization.CultureInfo.InvariantCulture).Length;
                double tR = sw.Elapsed.TotalSeconds;

                Console.WriteLine("CSVWrite to file " + tAll.ToString("0.000") + " s; CStr alone " + tCStr.ToString("0.000") +
                    ", parse back " + tCStrParse.ToString("0.000") + ", .NET \"R\" alone " + tR.ToString("0.000") + "  (" + r + ")");
            }
        }

        // The repository's testfiles folder, found from this source file's location at build time.
        private static string TestFilesFolder([System.Runtime.CompilerServices.CallerFilePath] string sourceFile = "")
        {
            return System.IO.Path.GetFullPath(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(sourceFile), "..", "..", "testfiles"));
        }

        // Files built so that the first 5,000-character chunk of a streamed read (NumRows > 0)
        // ends where each of three bugs (fixed in 44b9909, also in modCSVReadWrite.bas) struck. The
        // same files are tested by the workbook's tests 287 to 289.
        private static void StreamBoundaryTests()
        {
            string folder = TestFilesFolder();
            string a4997 = new string('a', 4997), a4986 = new string('a', 4986), a4999 = new string('a', 4999);
            Action<string, string, object, string, bool, object[,]> test = (name, file, delimiter, comment, ignoreRepeated, expected) =>
            {
                foreach (int numRows in new[] { 0, 2 })
                {
                    object hr = null;
                    object observed = CsvReader.CSVRead(System.IO.Path.Combine(folder, file), false, delimiter, ignoreRepeated, "Y-M-D",
                        comment, true, 0, 0, 1, numRows, 0, null, null, null, "", null, "", ref hr, CallContext.Com);
                    // CallContext.Com returns 1-based arrays; expected is written 0-based.
                    var obs = observed as object[,];
                    bool ok = obs != null && obs.GetLength(0) == expected.GetLength(0) && obs.GetLength(1) == expected.GetLength(1);
                    for (int i = 0; ok && i < expected.GetLength(0); i++)
                        for (int j = 0; ok && j < expected.GetLength(1); j++)
                            ok = Equals(obs[i + 1, j + 1], expected[i, j]);
                    Check("Chunk boundary: " + name + (numRows == 0 ? ", whole read" : ", streamed (NumRows 2)"), ok, Describe(observed));
                }
            };
            test("delimiter :: overlapping itself", "test_stream_overlapping_delimiter.csv", "::", "", false,
                new object[,] { { a4997, "", "c" }, { "x", "y", "z" } });
            test("comment line across chunks", "test_stream_comment_across_chunks.csv", ",", "#", false,
                new object[,] { { a4986, "b" }, { "c", "d" } });
            test("IgnoreRepeated, repeated delimiter across chunks", "test_stream_ignorerepeated_across_chunks.csv", ",", "", true,
                new object[,] { { a4999, "b" }, { "c", "d" } });

            // An unmatched quote: the field runs to the end of the file, as it is there (quote
            // included). Streamed reads found no field at all ("SkipToCol (1) exceeds ...").
            test("unmatched quote, field across chunks", "test_stream_unbalanced_quote_across_chunks.csv", ",", "", false,
                new object[,] { { "x", "y" }, { "z", "\"" + new string('q', 6000) + "last" } });
            foreach (var c in new[] { new { File = "Not_RFC_4180_Compliant_29.csv", Expected = new object[,] { { "A", "\"B" } } },
                                      new { File = "Not_RFC_4180_Compliant_30.csv", Expected = new object[,] { { "A", "B\"" } } },
                                      new { File = "Not_RFC_4180_Compliant_31.csv", Expected = new object[,] { { "\"A,B" } } } })
            {
                foreach (int numRows in new[] { 0, 1 })
                {
                    object hr = null;
                    object observed = CsvReader.CSVRead(System.IO.Path.Combine(folder, c.File), false, null, false, "Y-M-D",
                        "", false, 0, 0, 1, numRows, 0, null, null, null, "", null, "", ref hr, CallContext.Com);
                    var obs = observed as object[,];
                    bool ok = obs != null && obs.GetLength(0) == c.Expected.GetLength(0) && obs.GetLength(1) == c.Expected.GetLength(1);
                    for (int i = 0; ok && i < c.Expected.GetLength(0); i++)
                        for (int j = 0; ok && j < c.Expected.GetLength(1); j++)
                            ok = Equals(obs[i + 1, j + 1], c.Expected[i, j]);
                    Check("Unmatched quote: " + c.File + (numRows == 0 ? ", whole read" : ", streamed (NumRows 1)"), ok, Describe(observed));
                }
            }
            // With SkipToRow, the streamed read discards the text before it, so positions move.
            {
                object hr = null;
                object observed = CsvReader.CSVRead(System.IO.Path.Combine(folder, "test_stream_unbalanced_quote_across_chunks.csv"), false, ",",
                    false, "Y-M-D", "", false, 0, 2, 1, 1, 0, null, null, null, "", null, "", ref hr, CallContext.Com);
                var obs = observed as object[,];
                Check("Unmatched quote: streamed with SkipToRow 2", obs != null && obs.GetLength(0) == 1 && obs.GetLength(1) == 2 &&
                    Equals(obs[1, 2], "\"" + new string('q', 6000) + "last"), Describe(observed));
            }
        }

        // MissingStrings applies whatever ConvertTypes is, FALSE included, but never to the header
        // row when it is returned (HeaderRowNum = SkipToRow), and to quoted fields only as Q says.
        private static void MissingStringsTests()
        {
            Action<string, string, object, int, int, object[,]> test = (name, csv, convertTypes, headerRowNum, skipToRow, expected) =>
            {
                foreach (int numRows in new[] { 0, expected.GetLength(0) })
                {
                    object hr = null;
                    object observed = CsvReader.CSVRead(csv, convertTypes, null, false, "Y-M-D", "", false, headerRowNum, skipToRow, 1,
                        numRows, 0, null, null, "NA", "#", null, "", ref hr, CallContext.Com);
                    // CallContext.Com returns 1-based arrays; expected is written 0-based.
                    var obs = observed as object[,];
                    bool ok = obs != null && obs.GetLength(0) == expected.GetLength(0) && obs.GetLength(1) == expected.GetLength(1);
                    for (int i = 0; ok && i < expected.GetLength(0); i++)
                        for (int j = 0; ok && j < expected.GetLength(1); j++)
                            ok = Equals(obs[i + 1, j + 1], expected[i, j]);
                    Check("MissingStrings: " + name + (numRows == 0 ? ", whole read" : ", streamed"), ok, Describe(observed));
                }
            };
            test("ConvertTypes FALSE", "a,NA\nNA,b\n", false, 0, 0, new object[,] { { "a", "#" }, { "#", "b" } });
            test("ConvertTypes T", "a, NA\n", "T", 0, 0, new object[,] { { "a", "#" } });
            test("ConvertTypes N", "1,NA\n", "N", 0, 0, new object[,] { { 1.0, "#" } });
            test("ConvertTypes FALSE, quoted field kept", "a,\"NA\"\n", false, 0, 0, new object[,] { { "a", "NA" } });
            test("ConvertTypes Q, quoted field missing", "a,\"NA\"\n", "NQ", 0, 0, new object[,] { { "a", "#" } });
            test("ConvertTypes FALSE, header row returned unchanged", "h,NA\nx,NA\n", false, 1, 1,
                new object[,] { { "h", "NA" }, { "x", "#" } });
        }

        // With HeaderRowNum = SkipToRow, the header row is returned trimmed and unquoted but not
        // type-converted, nor turned into ShowMissingsAs - also when ConvertTypes is an array.
        private static void HeaderRowTests()
        {
            Func<object[,], object> oneBased = pairs =>
            {
                var a = Array.CreateInstance(typeof(object), new[] { pairs.GetLength(0), pairs.GetLength(1) }, new[] { 1, 1 });
                for (int i = 0; i < pairs.GetLength(0); i++)
                    for (int j = 0; j < pairs.GetLength(1); j++) a.SetValue(pairs[i, j], i + 1, j + 1);
                return a;
            };
            Action<string, string, object, object[,]> test = (name, csv, convertTypes, expected) =>
            {
                foreach (int numRows in new[] { 0, expected.GetLength(0) })
                {
                    object hr = null;
                    object observed = CsvReader.CSVRead(csv, convertTypes, null, false, "Y-M-D", "", false, 1, 1, 1,
                        numRows, 0, null, null, "NA", "#", null, "", ref hr, CallContext.Com);
                    var obs = observed as object[,];
                    bool ok = obs != null && obs.GetLength(0) == expected.GetLength(0) && obs.GetLength(1) == expected.GetLength(1);
                    for (int i = 0; ok && i < expected.GetLength(0); i++)
                        for (int j = 0; ok && j < expected.GetLength(1); j++)
                            ok = Equals(obs[i + 1, j + 1], expected[i, j]);
                    Check("Header row: " + name + (numRows == 0 ? ", whole read" : ", streamed"), ok, Describe(observed));
                }
            };
            test("ConvertTypes N", "h,1\n2,3\n", "N", new object[,] { { "h", "1" }, { 2.0, 3.0 } });
            test("ConvertTypes array, all columns N", "h,1\n2,3\n", oneBased(new object[,] { { 0, "N" } }),
                new object[,] { { "h", "1" }, { 2.0, 3.0 } });
            test("ConvertTypes array, quoted header", "\"h\",\"NA\"\n2,NA\n", oneBased(new object[,] { { 0, "N" } }),
                new object[,] { { "h", "NA" }, { 2.0, "#" } });
            test("ConvertTypes array, column by header", "h,1\n2,3\n", oneBased(new object[,] { { "h", "N" } }),
                new object[,] { { "h", "1" }, { 2.0, "3" } });
        }

        // CSVWrite writes numbers with the Windows decimal separator, so its default delimiter is
        // comma, or semicolon where that separator is a comma, and a delimiter starting with the
        // separator is an error. The separator is faked by setting Files._sysDecimalSeparator.
        private static void WriteDelimiterTests()
        {
            string saved = Files.SystemDecimalSeparator();
            object data = new object[,] { { 1.5, "a" } };
            Func<string, string> write = delimiter => CsvWriter.CSVWrite(data, "", false, null, null, delimiter, null, null, null, null, CallContext.Com);
            try
            {
                Files._sysDecimalSeparator = ".";
                string r = write("");
                Check("CSVWrite, decimal point: default delimiter is comma", r == "1.5,a\n", r);
                r = write(null);
                Check("CSVWrite, decimal point: omitted delimiter is comma", r == "1.5,a\n", r);
                r = write(".");
                Check("CSVWrite, decimal point: delimiter . is an error",
                    r == "#CSVWrite: Delimiter cannot start with '.', the Windows decimal separator, which numbers are written with!", r);
                r = write(".x");
                Check("CSVWrite, decimal point: delimiter starting with . is an error", r.StartsWith("#CSVWrite: Delimiter cannot start with '.'"), r);

                Files._sysDecimalSeparator = ",";
                r = write("");
                Check("CSVWrite, decimal comma: default delimiter is semicolon", r == "1,5;a\n", r);
                r = write(",");
                Check("CSVWrite, decimal comma: delimiter , is an error",
                    r == "#CSVWrite: Delimiter cannot start with ',', the Windows decimal separator, which numbers are written with!", r);
                r = write(";,");
                Check("CSVWrite, decimal comma: delimiter ;, is allowed", r == "1,5;,a\n", r);
                r = write("\t");
                Check("CSVWrite, decimal comma: tab delimiter is allowed", r == "1,5\ta\n", r);
            }
            finally
            {
                Files._sysDecimalSeparator = saved;
            }
        }

        // Encoding "ANSI" is the Windows ANSI code page, for CSVRead as for CSVWrite, so text CSVWrite writes
        // as ANSI reads back with CSVRead's defaults (a file without a byte order mark is read as ANSI).
        // The code page is faked by setting Files._ansiCodePage.
        private static void AnsiCodePageTests()
        {
            string folder = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "CSVReadWrite.TestHarness");
            System.IO.Directory.CreateDirectory(folder);
            string file = System.IO.Path.Combine(folder, "ansi.csv");
            int saved = Files._ansiCodePage;
            Func<string, object> read = numRows =>
            {
                object hr = null;
                return CsvReader.CSVRead(file, false, ",", false, "Y-M-D", "", false, 0, 0, 1, int.Parse(numRows), 0,
                    null, null, null, "", null, "", ref hr, CallContext.Com);
            };
            try
            {
                foreach (var c in new[] { new { CodePage = 1253, Text = "\u03b1\u03b2\u03b3", Name = "Greek (1253)" },
                                          new { CodePage = 932, Text = "\u65e5\u672c", Name = "Japanese (932)" } })
                {
                    Files._ansiCodePage = c.CodePage;
                    object data = new object[,] { { "x", c.Text } };
                    string r = CsvWriter.CSVWrite(data, file, false, null, null, ",", "ANSI", "Unix", null, null, CallContext.Com);
                    byte[] bytes = System.IO.File.ReadAllBytes(file);
                    byte[] expected = System.Text.Encoding.GetEncoding(c.CodePage).GetBytes("x," + c.Text + "\n");
                    Check("ANSI " + c.Name + ": CSVWrite writes the code page", r == file && System.Linq.Enumerable.SequenceEqual(bytes, expected), r);
                    foreach (string numRows in new[] { "0", "1" })
                    {
                        var obs = read(numRows) as object[,];
                        Check("ANSI " + c.Name + ": CSVRead reads it back" + (numRows == "0" ? "" : ", streamed"),
                            obs != null && obs.GetLength(1) == 2 && Equals(obs[1, 2], c.Text), Describe(obs));
                    }
                }
                Files._ansiCodePage = 1252;
                string err = CsvWriter.CSVWrite(new object[,] { { "\u03b1" } }, file, false, null, null, ",", "ANSI", null, null, null, CallContext.Com);
                Check("ANSI 1252: a character the code page lacks is an error that names it",
                    err == "#CSVWrite: Data contains characters that the Windows ANSI code page (1252) lacks (first found is '\u03b1' with unicode character code 945). Try calling CSVWrite with argument Encoding as \"UTF-8\" or \"UTF-16\"!", err);
            }
            finally
            {
                Files._ansiCodePage = saved;
                try { System.IO.File.Delete(file); } catch (Exception) { }
            }
        }

        // The first four findings of the independent review of 2026-12-13, in both readers:
        // 1. Delimiter FALSE with SkipToRow beyond about half the lines: a false error, or blank lines.
        // 2. The default DecimalSeparator must apply before the delimiter is inferred, and a Delimiter
        //    starting with the decimal separator is an error even when that is the system's.
        // 3. ConvertTypes as an array, with TrueStrings and FalseStrings, gave an error.
        // 4. ConvertTypes as an array converted the padding (ShowMissingsAs) again.
        private static void ReviewFindingTests()
        {
            string folder = TestFilesFolder();
            Func<object[,], object> oneBased = pairs =>
            {
                var a = Array.CreateInstance(typeof(object), new[] { pairs.GetLength(0), pairs.GetLength(1) }, new[] { 1, 1 });
                for (int i = 0; i < pairs.GetLength(0); i++)
                    for (int j = 0; j < pairs.GetLength(1); j++) a.SetValue(pairs[i, j], i + 1, j + 1);
                return a;
            };
            Func<object, object[,], bool> same = (observed, expected) =>
            {
                var obs = observed as object[,];
                bool ok = obs != null && obs.GetLength(0) == expected.GetLength(0) && obs.GetLength(1) == expected.GetLength(1);
                for (int i = 0; ok && i < expected.GetLength(0); i++)
                    for (int j = 0; ok && j < expected.GetLength(1); j++)
                        ok = Equals(obs[i + 1, j + 1], expected[i, j]);
                return ok;
            };
            Func<string, object, object, int, int, object, object, object, string, object> read =
                (src, ct, delimiter, skipToRow, numRows, trueStrings, falseStrings, showMissingsAs, decimalSeparator) =>
                {
                    object hr = null;
                    return CsvReader.CSVRead(src, ct, delimiter, false, "Y-M-D", "", false, 0, skipToRow, 1, numRows, 0,
                        trueStrings, falseStrings, null, showMissingsAs, null, decimalSeparator, ref hr, CallContext.Com);
                };
            string lines = System.IO.Path.Combine(folder, "test_not_delimited_skiptorow.txt");

            // 1
            object r = read(lines, false, false, 8, 0, null, null, null, "");
            Check("Review 1: Delimiter FALSE, SkipToRow 8 of 10 lines", same(r, new object[,] { { "line8" }, { "line9" }, { "line10" } }), Describe(r));
            r = read(lines, false, false, 8, 2, null, null, null, "");
            Check("Review 1: Delimiter FALSE, SkipToRow 8, NumRows 2 (streamed)", same(r, new object[,] { { "line8" }, { "line9" } }), Describe(r));
            r = read("1\n2\n3\n4\n", false, false, 3, 0, null, null, null, "");
            Check("Review 1: Delimiter FALSE, text, SkipToRow 3 of 4 lines", same(r, new object[,] { { "3" }, { "4" } }), Describe(r));

            // 2
            string saved = Files.SystemDecimalSeparator();
            try
            {
                Files._sysDecimalSeparator = ",";
                r = read("1,5;2,5\n3,5;4,5\n", "N", null, 0, 0, null, null, null, "");
                Check("Review 2: decimal comma PC, DecimalSeparator omitted: delimiter inferred as ;, not ,",
                    same(r, new object[,] { { 1.5, 2.5 }, { 3.5, 4.5 } }), Describe(r));
                r = read("1,5;2,5\n", "N", ",", 0, 0, null, null, null, "");
                Check("Review 2: decimal comma PC, Delimiter , with DecimalSeparator omitted is an error",
                    Equals(r, "#CSVRead: DecimalSeparator must not be equal to the first character of Delimiter or to a line-feed or carriage-return!"), Describe(r));
                Files._sysDecimalSeparator = ".";
                r = read("1.5.2\n", "N", ".", 0, 0, null, null, null, "");
                Check("Review 2: decimal point PC, Delimiter . with DecimalSeparator omitted is an error",
                    Equals(r, "#CSVRead: DecimalSeparator must not be equal to the first character of Delimiter or to a line-feed or carriage-return!"), Describe(r));
            }
            finally
            {
                Files._sysDecimalSeparator = saved;
            }

            // 3
            r = read("Yes,No\n", oneBased(new object[,] { { 0.0, "B" } }), null, 0, 0, "Yes", "No", null, "");
            Check("Review 3: ConvertTypes array with TrueStrings and FalseStrings", same(r, new object[,] { { true, false } }), Describe(r));

            // 4
            object na = new ErrorValue(2042);
            r = read("a,b\n1\n", oneBased(new object[,] { { 0.0, "N" } }), null, 0, 0, null, null, na, "");
            Check("Review 4: ConvertTypes array, ragged, ShowMissingsAs #N/A", same(r, new object[,] { { "a", "b" }, { 1.0, na } }), Describe(r));
            r = read("a,b\n1,2\n", oneBased(new object[,] { { 0.0, "N" } }), null, 0, 3, null, null, na, "");
            Check("Review 4: ConvertTypes array, NumRows beyond the file, ShowMissingsAs #N/A",
                same(r, new object[,] { { "a", "b" }, { 1.0, 2.0 }, { na, na } }), Describe(r));
            r = read("a,b\nTRUE\n", oneBased(new object[,] { { 0.0, "B" } }), null, 0, 0, null, null, 0.0, "");
            Check("Review 4: ConvertTypes array, ragged, ShowMissingsAs 0 stays a number",
                same(r, new object[,] { { "a", "b" }, { true, 0.0 } }), Describe(r));
        }

        // Findings 5-8 of the independent review of 2026-12-13:
        // 5. IgnoreRepeated: a delimiter ending a line, straight after a quoted field, lost that field's quote count,
        //    so its quotes stayed (and it wasn't converted with Q).
        // 6. A header row beyond the end of the file, returned (HeaderRowNum = SkipToRow, NumRows): Type mismatch.
        // 7. An unmatched quote ended the parse without marking the file ragged, so short rows weren't padded.
        // 8. A wide first line and a large NumRows overflowed the VBA's Long estimate of the field count (the C#
        //    estimates in a long, so this checks it gives the right result).
        private static void ReviewFindingTests2()
        {
            Func<object, object[,], bool> same = (observed, expected) =>
            {
                var obs = observed as object[,];
                bool ok = obs != null && obs.GetLength(0) == expected.GetLength(0) && obs.GetLength(1) == expected.GetLength(1);
                for (int i = 0; ok && i < expected.GetLength(0); i++)
                    for (int j = 0; ok && j < expected.GetLength(1); j++)
                        ok = Equals(obs[i + 1, j + 1], expected[i, j]);
                return ok;
            };
            object hr = null;
            Func<string, object, bool, int, int, int, int, object, object> read =
                (src, ct, ignoreRepeated, headerRowNum, skipToRow, numRows, numCols, showMissingsAs) =>
                {
                    hr = null;
                    return CsvReader.CSVRead(src, ct, ",", ignoreRepeated, "Y-M-D", "", false, headerRowNum, skipToRow, 1, numRows,
                        numCols, null, null, null, showMissingsAs, null, "", ref hr, CallContext.Com);
                };

            // 5
            object r = read("a,\"b\",\nc,\"d\"\n", false, true, 0, 0, 0, 0, null);
            Check("Review 5: IgnoreRepeated, quoted field before a trailing delimiter is unquoted",
                same(r, new object[,] { { "a", "b" }, { "c", "d" } }), Describe(r));
            r = read("1,\"2\",\n", "NQ", true, 0, 0, 0, 0, null);
            Check("Review 5: IgnoreRepeated, quoted number before a trailing delimiter, ConvertTypes NQ",
                same(r, new object[,] { { 1.0, 2.0 } }), Describe(r));
            r = read("\"h1\",\"h2\",\n1,2\n", "N", true, 1, 0, 0, 0, null);
            Check("Review 5: IgnoreRepeated, header row with a trailing delimiter is unquoted",
                same(r, new object[,] { { 1.0, 2.0 } }) && same(hr, new object[,] { { "h1", "h2" } }), Describe(r) + " / header " + Describe(hr));

            // 6
            r = read("a,b\n1,2\n3,4\n", "N", false, 5, 5, 2, 0, "#");
            Check("Review 6: header row beyond the end of the file is padding, not Type mismatch",
                same(r, new object[,] { { "#", "#" }, { "#", "#" } }), Describe(r));

            // 7
            r = read("a,b,c\n\"x", false, false, 0, 0, 0, 0, "NA");
            Check("Review 7: unmatched quote in a short last row: the row is padded",
                same(r, new object[,] { { "a", "b", "c" }, { "\"x", "NA", "NA" } }), Describe(r));
            r = read("a\nb,\"x", false, false, 0, 0, 0, 0, "NA");
            Check("Review 7: unmatched quote in a long last row: earlier rows are padded",
                same(r, new object[,] { { "a", "NA" }, { "b", "\"x" } }), Describe(r));

            // 8
            string wide = string.Join(",", System.Linq.Enumerable.Repeat("1", 5000)) + "\n";
            r = read(wide, false, false, 0, 0, 500000, 1, null);
            var w = r as object[,];
            Check("Review 8: 5,000-column line with NumRows 500,000 and NumCols 1",
                w != null && w.GetLength(0) == 500000 && w.GetLength(1) == 1 && Equals(w[1, 1], "1") && w[2, 1] == null,
                w == null ? Describe(r) : w.GetLength(0) + " x " + w.GetLength(1));
        }

        // Fractional seconds on a PC whose decimal separator is a comma (review of 2026-12-13): they
        // were read with VBA's CDbl, which fails on ".920" there, so the field wasn't converted. The
        // Windows user settings for the decimal and thousands separators are set to comma and point
        // while the reads run (every process sees them meanwhile), and restored in the finally block.
        private static void CommaDecimalTests()
        {
            const double tol = 0.01 / 86400 / 1000; // 10 microseconds
            double day = new DateTime(2021, 8, 23).ToOADate();
            Func<int, int, int, double, double> time = (h, m, sec, frac) => (h * 3600 + m * 60 + sec + frac) / 86400;
            Func<object, double[], bool> sameDates = (observed, expected) =>
            {
                var obs = observed as object[,];
                bool ok = obs != null && obs.GetLength(0) == expected.Length && obs.GetLength(1) == 1;
                for (int i = 0; ok && i < expected.Length; i++)
                    ok = obs[i + 1, 1] is VbaDate && Math.Abs(((VbaDate)obs[i + 1, 1]).Value - expected[i]) < tol;
                return ok;
            };
            Func<string, string, object> read = (src, dateFormat) =>
            {
                object hr = null;
                return CsvReader.CSVRead(src, "D", "\t", false, dateFormat, "", false, 0, 0, 1, 0, 0,
                    null, null, null, null, null, "", ref hr, CallContext.Com);
            };

            object iso, times;
            string oldDecimal, oldThousands;
            LocaleSeparators.Set(",", ".", out oldDecimal, out oldThousands);
            try
            {
                iso = read("2021-08-23T08:47:20.920Z\n2021-08-23T08:47:20.920+05:00\n2021-08-23T08:47:20.920-05:00\n" +
                    "2021-08-23T08:47:20.5Z\n", "ISOZ");
                times = read("2021-08-23 08:47:20.920\n08:47:20.920\n08:47:20.920 pm\n", "Y-M-D");
            }
            finally
            {
                LocaleSeparators.Restore(oldDecimal, oldThousands);
            }
            Check("Comma decimal separator: ISO 8601 (ISOZ) with fractional seconds",
                sameDates(iso, new[] { day + time(8, 47, 20, 0.92), day + time(3, 47, 20, 0.92),
                    day + time(13, 47, 20, 0.92), day + time(8, 47, 20, 0.5) }), Describe(iso));
            Check("Comma decimal separator: times and dates with times (Y-M-D) with fractional seconds",
                sameDates(times, new[] { day + time(8, 47, 20, 0.92), time(8, 47, 20, 0.92), time(20, 47, 20, 0.92) }),
                Describe(times));
        }

        // Batch A of the fixes from the review of 2026-12-13 (the same cases as VBA Tests 312-325). CSVWrite
        // through ComServer, as from VBA: Decimal and Currency both arrive as System.Decimal, a VBA Date as
        // DateTime, and a CVErr or Missing value as an Int32.
        private static void BatchATests()
        {
            string ds = Files.SystemDecimalSeparator();
            object omitted = System.Reflection.Missing.Value;
            var com = new ComServer();
            Func<object, string, string> write = (data, dateTimeFormat) =>
                com.CSVWrite(data, "", omitted, null, dateTimeFormat, "\t", null, "\n", null, null);
            Func<object, object[,], bool> same = (observed, expected) =>
            {
                var obs = observed as object[,];
                bool ok = obs != null && obs.GetLength(0) == expected.GetLength(0) && obs.GetLength(1) == expected.GetLength(1);
                for (int i = 0; ok && i < expected.GetLength(0); i++)
                    for (int j = 0; ok && j < expected.GetLength(1); j++)
                        ok = Equals(obs[i + 1, j + 1], expected[i, j]);
                return ok;
            };
            Func<string, object, object, string, object, object, object, object, string, object> read =
                (src, ct, delimiter, comment, skipToCol, numCols, missingStrings, showMissingsAs, decimalSeparator) =>
                {
                    object hr = null;
                    return CsvReader.CSVRead(src, ct, delimiter, false, "Y-M-D", comment, false, 0, 0, skipToCol, 0, numCols,
                        null, null, missingStrings, showMissingsAs, src.IndexOf('\n') < 0 ? "UTF-8" : null, decimalSeparator,
                        ref hr, CallContext.Com);
                };

            // 1: Decimal
            object[,] decimals = { { 1.23456789m }, { 12345678901234567890m }, { 1.5m }, { 1.50m }, { -12345.6789m },
                { 79228162514264337593543950335m } };
            string r = write(decimals, "ISO");
            Check("Batch A 1: CSVWrite Decimal values in full, without trailing zeros",
                r == ("1.23456789\n12345678901234567890\n1.5\n1.5\n-12345.6789\n79228162514264337593543950335\n").Replace(".", ds), r);

            // 3: SkipToCol / NumCols as a non-ASCII header, UTF-8 file without a BOM, Encoding UTF-8
            string file = System.IO.Path.Combine(TestFilesFolder(), "test_header_utf8_nobom.csv");
            object o = read(file, false, ",", "", "Größe", 0, null, null, "");
            Check("Batch A 3: SkipToCol as a non-ASCII header, UTF-8 without BOM",
                same(o, new object[,] { { "Größe", "Farbe" }, { "1", "rot" }, { "2", "grün" } }), Describe(o));
            o = read(file, false, ",", "", 1, "Größe", null, null, "");
            Check("Batch A 3: NumCols as a non-ASCII header, UTF-8 without BOM",
                same(o, new object[,] { { "Name", "Größe" }, { "A", "1" }, { "B", "2" } }), Describe(o));

            // 8: E with MissingStrings #N/A, ShowMissingsAs omitted
            o = read("a,#N/A\n", "E", ",", "", 1, 0, "#N/A", null, "");
            Check("Batch A 8: E with MissingStrings #N/A says the definitions conflict",
                Equals(o, "#CSVRead: There is a conflicting definition of what the string '#N/A' should be converted to, both the Error value '#N/A' and the Empty value '' have been specified. Please check the TrueStrings, FalseStrings and MissingStrings arguments!"),
                Describe(o));

            // 9
            o = read("1,;2\n", "N", ",;", "", 1, 0, null, null, ",");
            Check("Batch A 9: DecimalSeparator equal to the first character of Delimiter is an error",
                Equals(o, "#CSVRead: DecimalSeparator must not be equal to the first character of Delimiter or to a line-feed or carriage-return!"),
                Describe(o));
            o = read("a,b\n", false, ",", "\r", 1, 0, null, null, "");
            Check("Batch A 9: Comment a carriage return is an error",
                Equals(o, "#CSVRead: Comment must not contain double-quote, line feed or carriage return!"), Describe(o));

            // 10
            o = read("#N/A,x\n", "E", ",", "", 1, 0, "#N/A", new ErrorValue(2042), "");
            Check("Batch A 10: E with MissingStrings #N/A and ShowMissingsAs #N/A",
                same(o, new object[,] { { new ErrorValue(2042), "x" } }), Describe(o));
            o = read("NA,x\n", false, ",", "", 1, 0, "NA,NA", new ErrorValue(2042), "");
            Check("Batch A 10: MissingStrings repeated, ShowMissingsAs #N/A",
                same(o, new object[,] { { new ErrorValue(2042), "x" } }), Describe(o));

            // 12: CVErr(5) and Missing, as VBA passes them (VT_ERROR -> Int32)
            r = write(new object[,] { { unchecked((int)0x800A0005), unchecked((int)0x80020004), unchecked((int)0x800A07FA) } }, "ISO");
            Check("Batch A 12: CSVWrite non-Excel error values as empty fields", r == "\t\t#N/A\n", r);
            r = write(new object[,] { { unchecked((int)0x800A0005), System.Reflection.Missing.Value, unchecked((int)0x800A07FA) } }, "ISO");
            Check("Batch A 12: CSVWrite Missing (as COM delivers it from a VBA array) as an empty field", r == "\t\t#N/A\n", r);

            // 15a
            Check("Batch A 15a: a URL with an upper-case scheme is a URL",
                Files.InferSourceType("HTTPS://example.com/x.csv") == SourceType.URL &&
                Files.InferSourceType("Http://example.com/x.csv") == SourceType.URL, null);

            // 15c
            r = write(new object[0], "ISO");
            Check("Batch A 15c: CSVWrite of an empty array is \"\"", r == "", r);

            // 17: milliseconds. The VBA's Dates arrive as DateTime (to the millisecond); the core is also
            // given them as VbaDate (the full Double), as the worksheet path can.
            double d = new DateTime(2021, 8, 23).ToOADate();
            double t = d + (8 * 3600 + 47 * 60 + 20) / 86400.0;
            double nearMidnight = d;
            for (int i = 0; i < 24; i++) nearMidnight += 1.0 / 24;
            double[] values = { t + 0.92 / 86400, t, t + 0.005 / 86400, t + 0.9996 / 86400, t + 0.0004 / 86400, nearMidnight, d };
            const string expectedMs = "2021-08-23T08:47:20.920\n2021-08-23T08:47:20\n2021-08-23T08:47:20.005\n" +
                "2021-08-23T08:47:21\n2021-08-23T08:47:20\n2021-08-24\n2021-08-23\n";
            var asDateTime = new object[values.Length, 1];
            var asVbaDate = new object[values.Length, 1];
            for (int i = 0; i < values.Length; i++)
            {
                asDateTime[i, 0] = DateTime.FromOADate(values[i]);
                asVbaDate[i, 0] = new VbaDate(values[i]);
            }
            r = write(asDateTime, "ISO");
            Check("Batch A 17: CSVWrite ISO with milliseconds (dates from VBA)", r == expectedMs, r);
            r = CsvWriter.CSVWrite(asVbaDate, "", true, null, "ISO", "\t", null, "\n", null, null, CallContext.Com);
            Check("Batch A 17: CSVWrite ISO with milliseconds (full-precision dates)", r == expectedMs, r);

            string whole = write(new object[,] { { DateTime.FromOADate(t) } }, "ISOZ");
            string offset = whole.Length > 20 ? whole.Substring(19, whole.Length - 20) : whole;
            r = write(new object[,] { { DateTime.FromOADate(t + 0.92 / 86400) } }, "ISOZ");
            Check("Batch A 17: CSVWrite ISOZ with milliseconds before the offset", r == "2021-08-23T08:47:20.920" + offset + "\n", r);

            string oldTimeFormat;
            LocaleSeparators.SetTimeSeparator(".", out oldTimeFormat);
            try
            {
                r = write(new object[,] { { DateTime.FromOADate(t) } }, "ISO") +
                    write(new object[,] { { DateTime.FromOADate(t + 0.92 / 86400) } }, "ISOZ");
            }
            finally
            {
                LocaleSeparators.RestoreTimeFormat(oldTimeFormat);
            }
            Check("Batch A 17: CSVWrite ISO and ISOZ with a point as the Windows time separator",
                r == "2021-08-23T08:47:20\n2021-08-23T08:47:20.920" + offset + "\n", r);
        }

        // Item 18 (the same cases as VBA Tests 326-328): a custom DateTimeFormat whose seconds are
        // followed by .0, .00 or .000 writes fractions of a second; Format$ rounded to the whole second
        // and wrote the zeros as they are. Dates as VBA passes them (DateTime) and at full precision.
        private static void Item18Tests()
        {
            Func<double[], string, string> write = (values, dateTimeFormat) =>
            {
                var asVbaDate = new object[values.Length, 1];
                for (int i = 0; i < values.Length; i++) asVbaDate[i, 0] = new VbaDate(values[i]);
                return CsvWriter.CSVWrite(asVbaDate, "", true, null, dateTimeFormat, "\t", null, "\n", null, null, CallContext.Com);
            };
            Func<double[], string, string> writeCom = (values, dateTimeFormat) =>
            {
                var asDateTime = new object[values.Length, 1];
                for (int i = 0; i < values.Length; i++) asDateTime[i, 0] = DateTime.FromOADate(values[i]);
                return new ComServer().CSVWrite(asDateTime, "", System.Reflection.Missing.Value, null, dateTimeFormat, "\t", null, "\n", null, null);
            };
            double d = new DateTime(2021, 8, 23).ToOADate();
            double t = d + (8 * 3600 + 47 * 60 + 20) / 86400.0;
            double lastSecond = d + (23 * 3600 + 59 * 60 + 59) / 86400.0;

            double[] v326 = { t + 0.92 / 86400, t, t + 0.005 / 86400, t + 0.9996 / 86400, d };
            const string e326 = "2021-08-23 08:47:20.920\n2021-08-23 08:47:20.000\n2021-08-23 08:47:20.005\n2021-08-23 08:47:21.000\n2021-08-23\n";
            string r = write(v326, "yyyy-mm-dd hh:mm:ss.000");
            Check("Item 18: DateTimeFormat with .000 after the seconds", r == e326, r);
            r = writeCom(v326, "yyyy-mm-dd hh:mm:ss.000");
            Check("Item 18: DateTimeFormat with .000 after the seconds (dates from VBA)", r == e326, r);

            r = write(new[] { t + 0.92 / 86400, t + 0.996 / 86400 }, "hh:mm:ss.00") +
                write(new[] { t + 0.94 / 86400, lastSecond + 0.96 / 86400 }, "yyyy-mm-dd hh:mm:ss.0") +
                write(new[] { t + 0.92 / 86400 }, "YYYY-MM-DD HH:MM:SS.000");
            Check("Item 18: DateTimeFormat with .00 or .0, rounding up, upper case",
                r == "08:47:20.92\n08:47:21.00\n2021-08-23 08:47:20.9\n2021-08-24 00:00:00.0\n2021-08-23 08:47:20.920\n", r);

            string minutes;
            OleAut.FormatDate(t, "dd-mmm-yyyy hh:mm", out minutes);
            r = write(new[] { t + 0.92 / 86400, t }, "yyyy-mm-dd hh:mm:ss") + write(new[] { t + 0.92 / 86400 }, "dd-mmm-yyyy hh:mm");
            Check("Item 18: DateTimeFormat without a fraction after the seconds is unchanged",
                r == "2021-08-23 08:47:21\n2021-08-23 08:47:20\n" + minutes + "\n", r);
        }

        // Item 20 (the same cases as VBA Test 329): a date close to half-way between two milliseconds
        // (or hundredths or tenths of a second) is rounded the right way. 46370 + 0.5 ms is stored as
        // 0.49977 ms past midnight, but d * 86400000 rounds to exactly .5 and was then rounded up. At
        // full precision (as from the worksheet, or a Range's Value2) and as VBA's Dates arrive through
        // COM: DateTime.FromOADate has already rounded those to the millisecond, the same wrong way.
        private static void Item20Tests()
        {
            Func<object[], string, string> write = (values, dateTimeFormat) =>
            {
                var data = new object[values.Length, 1];
                for (int i = 0; i < values.Length; i++) data[i, 0] = values[i];
                return CsvWriter.CSVWrite(data, "", true, null, dateTimeFormat, "\t", null, "\n", null, null, CallContext.Com);
            };
            Func<object[], string, string> writeCom = (values, dateTimeFormat) =>
            {
                var data = new object[values.Length, 1];
                for (int i = 0; i < values.Length; i++) data[i, 0] = DateTime.FromOADate(((VbaDate)values[i]).Value);
                return new ComServer().CSVWrite(data, "", System.Reflection.Missing.Value, null, dateTimeFormat, "\t", null, "\n", null, null);
            };
            double t = 44431.0 + 31640.0 / 86400.0; // 2021-08-23 08:47:20
            object[] iso = { new VbaDate(46370.0 + 0.5 / 24 / 60 / 60 / 1000), new VbaDate(t + 0.0075 / 86400) };
            object[] ms = { new VbaDate(t + 0.0185 / 86400) };
            object[] hundredths = { new VbaDate(t + 0.695 / 86400) };
            object[] tenths = { new VbaDate(t + 0.05 / 86400), new VbaDate(t + 0.75 / 86400) };
            const string common = "08:47:20.69\n08:47:20.0\n08:47:20.7\n";

            string r = write(iso, "ISO") + write(ms, "hh:mm:ss.000") + write(hundredths, "hh:mm:ss.00") + write(tenths, "hh:mm:ss.0");
            Check("Item 20: dates near half-way between two milliseconds (full precision)",
                r == "2026-12-14\n2021-08-23T08:47:20.007\n08:47:20.018\n" + common, r);
            r = writeCom(iso, "ISO") + writeCom(ms, "hh:mm:ss.000") + writeCom(hundredths, "hh:mm:ss.00") + writeCom(tenths, "hh:mm:ss.0");
            Check("Item 20: dates near half-way between two milliseconds (dates from VBA, rounded by .NET)",
                r == "2026-12-14T00:00:00.001\n2021-08-23T08:47:20.008\n08:47:20.019\n" + common, r);
        }
        // The Windows user settings for the decimal and thousands separators, as Control Panel > Region
        // sets them. A change takes effect at once, in every process.
        private static class LocaleSeparators
        {
            private const int LOCALE_USER_DEFAULT = 0x400;
            private const int LOCALE_SDECIMAL = 0x0E;
            private const int LOCALE_STHOUSAND = 0x0F;
            private const int LOCALE_STIMEFORMAT = 0x1003;

            [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
            private static extern int GetLocaleInfoW(int locale, int lcType, System.Text.StringBuilder data, int cchData);

            [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
            private static extern bool SetLocaleInfoW(int locale, int lcType, string data);

            internal static void Set(string decimalSep, string thousandsSep, out string oldDecimalSep, out string oldThousandsSep)
            {
                oldDecimalSep = Get(LOCALE_SDECIMAL);
                oldThousandsSep = Get(LOCALE_STHOUSAND);
                Put(LOCALE_STHOUSAND, thousandsSep);
                Put(LOCALE_SDECIMAL, decimalSep);
            }

            // The time separator, by replacing ":" in the time format, from which Windows takes it.
            internal static void SetTimeSeparator(string sep, out string oldTimeFormat)
            {
                oldTimeFormat = Get(LOCALE_STIMEFORMAT);
                Put(LOCALE_STIMEFORMAT, oldTimeFormat.Replace(":", sep));
            }

            internal static void RestoreTimeFormat(string oldTimeFormat)
            {
                Put(LOCALE_STIMEFORMAT, oldTimeFormat);
            }

            internal static void Restore(string oldDecimalSep, string oldThousandsSep)
            {
                Put(LOCALE_SDECIMAL, oldDecimalSep);
                Put(LOCALE_STHOUSAND, oldThousandsSep);
            }

            private static string Get(int lcType)
            {
                var sb = new System.Text.StringBuilder(80);
                if (GetLocaleInfoW(LOCALE_USER_DEFAULT, lcType, sb, sb.Capacity) == 0)
                    throw new InvalidOperationException("GetLocaleInfo failed for LCType " + lcType);
                return sb.ToString();
            }

            private static void Put(int lcType, string value)
            {
                if (!SetLocaleInfoW(LOCALE_USER_DEFAULT, lcType, value))
                    throw new InvalidOperationException("SetLocaleInfo failed for LCType " + lcType);
            }
        }

        // The long IntelliSense descriptions come from the documentation pages docs/src/csvread.md and csvwrite.md.
        private static void IntelliSenseFileTests()
        {
            var undocumented = IntelliSenseFile.Undocumented();
            Check("IntelliSense: the documentation describes every worksheet function and argument",
                undocumented.Count == 0, string.Join(", ", undocumented));
            var functions = IntelliSenseFile.Functions();
            Check("IntelliSense: functions listed under their registered names",
                functions.Count == 2 && functions[0].Name == "CSVRead" && functions[1].Name == "CSVWrite",
                string.Join(", ", functions.ConvertAll(f => f.Name)));
            // The hidden aliases for VBA-CSV's tests: registered, hidden, and taking the same arguments.
            foreach (string name in new[] { "CSVRead", "CSVWrite" })
            {
                var main = typeof(WorksheetFunctions).GetMethod(name);
                var alias = typeof(WorksheetFunctions).GetMethod(name + "_DNA");
                var fa = alias == null ? null : (ExcelDna.Integration.ExcelFunctionAttribute)Attribute.GetCustomAttribute(alias, typeof(ExcelDna.Integration.ExcelFunctionAttribute));
                Check("Hidden alias " + name + "_DNA",
                    fa != null && fa.Name == name + "_DNA" && fa.IsHidden && alias.GetParameters().Length == main.GetParameters().Length,
                    fa == null ? "missing" : fa.Name + " hidden=" + fa.IsHidden);
            }
            var read = functions[0];
            Check("IntelliSense: CSVRead's description from the documentation",
                read.Description == "Returns the contents of a CSV file, a file at a URL, or a string of CSV text, as an array.", read.Description);
            int ct = Array.IndexOf(read.ArgumentNames, "ConvertTypes");
            string ctText = ct < 0 ? "" : read.ArgumentDescriptions[ct];
            Check("IntelliSense: long descriptions, not cut to 255 characters", ctText.Length > 255, ctText.Length);
            Check("IntelliSense: <br/> becomes a line break", ctText.Contains("\n1) N numbers, returned as Doubles."), ctText);
            bool clean = true;
            string bad = null;
            foreach (var f in functions)
                foreach (string d in f.ArgumentDescriptions)
                    if (d.Contains("`") || d.Contains("<br") || d.Contains("](")) { clean = false; bad = d; }
            Check("IntelliSense: no Markdown left in the descriptions", clean, bad);
            var write = functions[1];
            int fn = Array.IndexOf(write.ArgumentNames, "FileName");
            Check("IntelliSense: FileName's description from the documentation",
                fn >= 0 && write.ArgumentDescriptions[fn].Contains("CSVWrite returns the CSV text"), fn < 0 ? null : write.ArgumentDescriptions[fn]);
            string xml = IntelliSenseFile.ToXml(functions);
            Check("IntelliSense: line breaks kept in the XML as &#xA;", xml.Contains("&#xA;1) N numbers"), xml.Substring(0, Math.Min(300, xml.Length)));
            // Help links: the Function Wizard's "Help on this function", and the function's name in
            // the IntelliSense tooltip, open the function's page on the documentation site.
            foreach (string name in new[] { "CSVRead", "CSVWrite" })
            {
                string expected = "https://pgs62.github.io/VBA-CSV/stable/" + name.ToLowerInvariant() + "/!0";
                var fa = (ExcelDna.Integration.ExcelFunctionAttribute)Attribute.GetCustomAttribute(
                    typeof(WorksheetFunctions).GetMethod(name), typeof(ExcelDna.Integration.ExcelFunctionAttribute));
                Check("Help topic of " + name, fa.HelpTopic == expected, fa.HelpTopic);
                Check("IntelliSense: help topic of " + name + " in the XML",
                    xml.Contains("Name=\"" + name + "\"") && xml.Contains("HelpTopic=\"" + expected + "\""), null);
            }
        }

        private static void ConversionTests()
        {
            string error = CsvWriter.CSVWrite(1, "", true, null, null, "\"x", null, null, null, null, CallContext.Com);
            Check("Error string has VBA's ReThrow format",
                error == "#CSVWrite: Delimiter cannot start with a double quote, line feed or carriage return!", error);
            var worksheet = new CallContext { FromWorksheet = true, LowerBound = 0 };
            error = CsvWriter.CSVWrite(1, "", true, null, null, "\"x", null, null, null, null, worksheet);
            Check("Error string from a worksheet names CSVWrite",
                error == "#CSVWrite: Delimiter cannot start with a double quote, line feed or carriage return!", error);

            // In the Function Wizard, as the VBA: invalid arguments give their error, valid ones
            // stop before the file is read.
            var wizard = new CallContext { FromWorksheet = true, LowerBound = 0, InFunctionWizard = true };
            object headerRow = null;
            object valid = CsvReader.CSVRead("no such file.csv", false, null, false, "Y-M-D", "", false, 0, 0, 1, 0, 0,
                null, null, null, null, null, "", ref headerRow, wizard);
            Check("Function Wizard: valid arguments give the message", Equals(valid, "#Disabled in Function Wizard!"), valid);
            object invalid = CsvReader.CSVRead("no such file.csv", false, null, false, "Y-M-D", "", false, 0, 0, 1, -1, 0,
                null, null, null, null, null, "", ref headerRow, wizard);
            Check("Function Wizard: invalid arguments give their error", invalid is string && ((string)invalid).StartsWith("#CSVRead: NumRows"), invalid);

            // Excel's limit on the cells a function returns (53,687,091), checked from a worksheet
            // only. NumRows pads the result, so a two-column string gives any size cheaply.
            Func<int, object, CallContext, object> padded = (numRows, delimiter, context) =>
            {
                object hr = null;
                return CsvReader.CSVRead("a,b\n", false, delimiter, false, "Y-M-D", "", false, 0, 0, 1, numRows, 0,
                    null, null, null, null, null, "", ref hr, context);
            };
            object over = padded(26843546, null, worksheet);
            Check("Worksheet: a result over Excel's cell limit is an error that says so",
                over is string && ((string)over).StartsWith("#CSVRead: The result would have 26,843,546 rows and 2 columns (53,687,092 cells)"), over);
            object at = padded(26843545, null, worksheet);
            Check("Worksheet: a result at Excel's cell limit is returned", at is object[,] && ((object[,])at).Length == 53687090, Describe(at));
            at = null;
            object com = padded(26843546, null, CallContext.Com);
            Check("COM: no cell limit", com is object[,] && ((object[,])com).Length == 53687092, Describe(com));
            com = null;
            object text = padded(53687092, false, worksheet);
            Check("Worksheet, Delimiter FALSE: over Excel's cell limit is an error",
                text is string && ((string)text).StartsWith("#CSVRead: The result would have 53,687,092 rows and 1 column (53,687,092 cells)"), text);

            var rebased = ComServer.ForVba(new object[,] { { 1, 2 }, { 3, 4 } }) as Array;
            Check("ForVba rebases to 1-based",
                rebased != null && rebased.GetLowerBound(0) == 1 && rebased.GetLowerBound(1) == 1 && Equals(rebased.GetValue(2, 1), 3), rebased);

            Check("ComServer.IsOmitted recognises early-bound DISP_E_PARAMNOTFOUND",
                ComServer.IsOmitted(unchecked((int)0x80020004)) && ComServer.IsOmitted(System.Reflection.Missing.Value) && !ComServer.IsOmitted(0), null);
        }

        // CSVRead() and CSVWrite() with no arguments, in a worksheet formula, return a line giving
        // the version and the documentation's address; from VBA, the COM class's Version method
        // gives the same line. (The worksheet functions need Excel: the VBA suite's Test334 and
        // Run-SmokeTest.ps1 test those.) The method is found by reflection, so that this
        // compiles before it exists.
        private static void VersionTests()
        {
            string version = ((System.Reflection.AssemblyInformationalVersionAttribute)Attribute.GetCustomAttribute(
                typeof(ComServer).Assembly, typeof(System.Reflection.AssemblyInformationalVersionAttribute))).InformationalVersion;
            string expected = "CSVReadWrite " + version + " (C# add-in). Documentation: https://pgs62.github.io/VBA-CSV/stable/";
            // A method, not a property: Update-Dist.ps1's type library copies methods only. VBA calls
            // it in the same way, as CSV.Version.
            var method = typeof(ICSVReadWriteComServer).GetMethod("Version", Type.EmptyTypes);
            Check("Version: ICSVReadWriteComServer has a method Version()", method != null, null);
            if (method == null) return;
            var methods = typeof(ICSVReadWriteComServer).GetMethods();
            Array.Sort(methods, (a, b) => a.MetadataToken.CompareTo(b.MetadataToken));
            Check("Version: it is the last member of the COM interface, so the interface stays compatible",
                methods[methods.Length - 1].Name == "Version", methods[methods.Length - 1].Name);
            object observed = method.Invoke(new ComServer(), null);
            Check("Version: ComServer.Version is '" + expected + "'", expected.Equals(observed), observed);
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
