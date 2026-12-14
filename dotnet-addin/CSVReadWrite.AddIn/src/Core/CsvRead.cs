using System;
using System.Collections.Generic;
using System.IO;

namespace CSVReadWrite.AddIn.Core
{
    // Who is calling, which changes a few things, as IsWorksheetCall did in the VBA.
    internal sealed class CallContext
    {
        // A worksheet formula: long strings are an error, as Excel cells can't hold them.
        internal bool FromWorksheet;
        // Lower bound of the returned array: 1 for VBA (modCSVReadWrite.bas's m_LBound), 0 for
        // Excel-DNA, which needs zero-based arrays.
        internal int LowerBound;
        // Longest string a cell can hold (VBA's MaxStringLengthInArray).
        internal int MaxStringLength = 32767;
        // Called by Excel's Function Wizard, which evaluates the formula on every keystroke.
        internal bool InFunctionWizard;
        // Appended to the function name in error strings: the worksheet functions are registered
        // as CSVRead_DNA and CSVWrite_DNA, so their errors read "#CSVRead_DNA: ...!".
        internal string NameSuffix = "";

        internal static readonly CallContext Com = new CallContext { FromWorksheet = false, LowerBound = 1 };

        // The most cells Excel accepts in an array returned by an add-in function: 2^31 / 40
        // (measured: 53,677,296 cells are returned, 53,691,914 give #VALUE!). A limit inside
        // Excel, not Excel-DNA; VBA arrays have no such limit.
        internal const long MaxWorksheetCells = 53687091;

        // Not in the VBA: from a worksheet, a result too big for Excel is an error that says so,
        // before the work of building it, rather than #VALUE! after.
        internal void CheckResultSize(long numRows, long numCols)
        {
            if (FromWorksheet && numRows * numCols > MaxWorksheetCells)
            {
                throw new CsvException("The result would have " + Vba.FormatThousands(numRows) + " rows and " +
                    Vba.FormatThousands(numCols) + (numCols == 1 ? " column (" : " columns (") + Vba.FormatThousands(numRows * numCols) +
                    " cells), but Excel accepts at most " + Vba.FormatThousands(MaxWorksheetCells) +
                    " cells from a function. Use SkipToRow, NumRows, SkipToCol or NumCols to read part of the file");
            }
        }
    }

    // Port of CSVRead (modCSVReadWrite.bas).
    internal static class CsvReader
    {
        internal const string FunctionName = "CSVRead";

        // A file of at least ParallelThreshold fields has the cells of its result built on the
        // thread pool, in chunks of at least MinChunkSize fields; below that, the cost of handing
        // out the work outweighs the gain. (Not constants, so the test harness can force either.)
        internal static int ParallelThreshold = 100000;
        internal static int MinChunkSize = 10000;

        // As the VBA: errors are returned as a string "#CSVRead: <description>!" ("#CSVRead_DNA:"
        // from a worksheet). headerRow is the VBA's ByRef HeaderRow: set only where the VBA sets it.
        internal static object CSVRead(string fileName, object convertTypes, object delimiter, bool ignoreRepeated,
            string dateFormat, string comment, bool ignoreEmptyLines, int headerRowNum, int skipToRow,
            object skipToCol, int numRows, object numCols, object trueStrings, object falseStrings,
            object missingStrings, object showMissingsAs, object encoding, string decimalSeparator,
            ref object headerRow, CallContext context)
        {
            try
            {
                return Read(fileName ?? "", convertTypes, delimiter, ignoreRepeated, dateFormat ?? "Y-M-D", comment ?? "",
                    ignoreEmptyLines, headerRowNum, skipToRow, skipToCol, numRows, numCols, trueStrings, falseStrings,
                    missingStrings, showMissingsAs, encoding, decimalSeparator ?? "", ref headerRow, context);
            }
            catch (Exception ex)
            {
                return Errors.ErrorText(FunctionName + context.NameSuffix, Errors.Describe(ex));
            }
        }

        private static object Read(string fileName, object convertTypes, object delimiter, bool ignoreRepeated,
            string dateFormat, string comment, bool ignoreEmptyLines, int headerRowNum, int skipToRow,
            object skipToCol, int numRows, object numCols, object trueStrings, object falseStrings,
            object missingStrings, object showMissingsAs, object encoding, string decimalSeparator,
            ref object headerRow, CallContext context)
        {
            const string errDelimiter = "Delimiter character must be passed as a string, FALSE for no delimiter. " +
                "Omit to guess from file contents";
            const string errDelimiter2 = "Delimiter must have at least one character and cannot start with a double " +
                "quote, line feed or carriage return";
            const string errFileEmpty = "File is empty";
            const string errNumRows = "NumRows must be positive to read a given number of rows, or zero or omitted to " +
                "read all rows from SkipToRow to the end of the file";
            const string errSeps1 = "DecimalSeparator must be a single character";
            const string errSeps2 = "DecimalSeparator must not be equal to the first character of Delimiter or to a " +
                "line-feed or carriage-return";
            const string errSkipToRow = "SkipToRow must be at least 1";
            const string errComment = "Comment must not contain double-quote, line feed or carriage return";
            const string errHeaderRowNum = "HeaderRowNum must be greater than or equal to zero and less than or equal to SkipToRow";

            SourceType sourceType = Files.InferSourceType(fileName);

            // Download a file from the internet to the local temp folder
            if (sourceType == SourceType.URL)
            {
                string tempFile = Path.Combine(Environment.GetEnvironmentVariable("Temp") ?? Path.GetTempPath(),
                    @"VBA-CSV\Downloads\DownloadedFile.csv");
                fileName = Files.Download(fileName, tempFile);
                sourceType = SourceType.File;
            }

            // Parse and validate inputs...
            string charSet = "";
            int estNumChars = 0;
            if (sourceType != SourceType.String)
            {
                long fileSize = Files.GetFileSize(fileName);
                if (fileSize == 0) throw new CsvException(errFileEmpty);
                charSet = Files.ParseEncoding(fileName, ref encoding);
                estNumChars = Files.EstimateNumChars(fileSize, (string)encoding);
            }

            // DecimalSeparator defaults to the system's before the delimiter is inferred, since
            // InferDelimiter skips it (so that where it is a comma, comma is not taken as the delimiter).
            string sysDecimalSeparator = Files.SystemDecimalSeparator();
            if (decimalSeparator.Length == 0) decimalSeparator = sysDecimalSeparator;

            bool notDelimited = false;
            string strDelimiter = "";
            if (delimiter is bool)
            {
                if (!(bool)delimiter) notDelimited = true;
                else throw new CsvException(errDelimiter);
            }
            else if (delimiter is string)
            {
                string d = (string)delimiter;
                if (d.Length == 0) strDelimiter = InferDelimiter(sourceType, fileName, decimalSeparator, charSet);
                else if (d[0] == '"' || d[0] == '\n' || d[0] == '\r') throw new CsvException(errDelimiter2);
                else strDelimiter = d;
            }
            else if (delimiter == null)
            {
                strDelimiter = InferDelimiter(sourceType, fileName, decimalSeparator, charSet);
            }
            else
            {
                throw new CsvException(errDelimiter);
            }

            if (decimalSeparator != sysDecimalSeparator && decimalSeparator.Length != 1)
            {
                throw new CsvException(errSeps1);
            }
            // Whether or not DecimalSeparator is the system's: numbers in the file could not be told
            // from delimiters.
            if (decimalSeparator == Vba.Left(strDelimiter, 1) || decimalSeparator == "\n" || decimalSeparator == "\r")
            {
                throw new CsvException(errSeps2);
            }

            var ctDict = new Dictionary<object, object>();
            var flags = new CTFlags();
            bool colByColFormatting = Conversion.ParseConvertTypes(convertTypes, ref flags, headerRowNum, ctDict);

            var sentinels = new Dictionary<string, object>(StringComparer.Ordinal);
            int maxSentinelLength;
            bool anySentinels;
            Conversion.MakeSentinels(sentinels, flags.ConvertQuoted, strDelimiter, out maxSentinelLength, out anySentinels,
                flags.ShowBooleansAsBooleans, flags.ShowErrorsAsErrors, ref showMissingsAs, trueStrings, falseStrings, missingStrings);

            // The settings for the conversion of numbers and dates (the rest are set below)
            var baseSettings = new ConvertSettings { DecimalSeparator = decimalSeparator };
            bool tryNumberFirst = flags.ShowNumbersAsNumbers && (!anySentinels || Conversion.SentinelsAreNumericSafe(sentinels, baseSettings));

            if (flags.ShowDatesAsDates)
            {
                Dates.ParseDateFormat(dateFormat, out baseSettings.DateOrder, out baseSettings.DateSeparator, out baseSettings.ISO8601,
                    out baseSettings.AcceptWithoutTimeZone, out baseSettings.AcceptWithTimeZone);
                baseSettings.SysDateSeparator = Dates.SystemDateSeparator();
            }

            if (headerRowNum < 0) throw new CsvException(errHeaderRowNum);
            if (skipToRow == 0) skipToRow = headerRowNum + 1;
            if (headerRowNum > skipToRow) throw new CsvException(errHeaderRowNum);

            if (!IsOneAndZero(skipToCol, numCols))
            {
                AmendSkipToColAndNumCols(fileName, ref skipToCol, ref numCols, delimiter, ignoreRepeated, comment,
                    ignoreEmptyLines, headerRowNum, encoding, context);
            }

            int sk = Vba.CLng(Vba.ToDouble(skipToCol));
            if (sk == 0) sk = 1;
            int nc = Vba.CLng(Vba.ToDouble(numCols));
            if (skipToRow < 1) throw new CsvException(errSkipToRow);
            if (numRows < 0) throw new CsvException(errNumRows);
            if (headerRowNum > skipToRow) throw new CsvException(errHeaderRowNum);
            if (comment.IndexOf('"') >= 0 || comment.IndexOf('\n') >= 0 || comment.IndexOf('\r') >= 0) throw new CsvException(errComment);
            // End of input validation

            // As the VBA: in the Function Wizard, invalid arguments give their error above, but
            // the file isn't read.
            if (context.InFunctionWizard) return "#Disabled in Function Wizard!";

            if (notDelimited)
            {
                headerRow = null;
                if (sourceType == SourceType.String) return Parser.ParseTextFile(fileName, null, skipToRow, numRows, context);
                using (var ts = new TextSource(fileName, charSet))
                {
                    return Parser.ParseTextFile(null, ts, skipToRow, numRows, context);
                }
            }

            ParseResult pr;
            if (sourceType == SourceType.String)
            {
                pr = Parser.ParseCSVContents(fileName, null, Vba.DQ, strDelimiter, comment, ignoreEmptyLines,
                    ignoreRepeated, skipToRow, headerRowNum, numRows, estNumChars, ref headerRow);
            }
            else
            {
                using (var ts = new TextSource(fileName, charSet))
                {
                    if (ts.EmptyFile) throw new CsvException(errFileEmpty);
                    // (The VBA reads the whole file here when SkipToRow = 1 and NumRows = 0;
                    // ParseCSVContents reads it whole whenever NumRows = 0, with the same result.)
                    pr = Parser.ParseCSVContents(null, ts, Vba.DQ, strDelimiter, comment,
                        ignoreEmptyLines, ignoreRepeated, skipToRow, headerRowNum, numRows, estNumChars, ref headerRow);
                }
            }
            string[,] hr = pr.HeaderRow;

            int numColsInReturn;
            if (nc == 0)
            {
                numColsInReturn = pr.NumColsFound - sk + 1;
                if (numColsInReturn <= 0)
                {
                    throw new CsvException("SkipToCol (" + sk + ") exceeds the number of columns in the file (" + pr.NumColsFound + ")");
                }
            }
            else
            {
                numColsInReturn = nc;
            }
            int numRowsInReturn = numRows == 0 ? pr.NumRowsFound : numRows;

            bool anyConversion = flags.ShowNumbersAsNumbers || flags.ShowDatesAsDates || flags.ShowBooleansAsBooleans ||
                flags.ShowErrorsAsErrors || flags.TrimFields;
            var settings = baseSettings.Clone();
            settings.AnyConversion = anyConversion;
            settings.TrimFields = flags.TrimFields;
            settings.ConvertQuoted = flags.ConvertQuoted;
            settings.KeepQuotes = flags.KeepQuotes;
            settings.ShowNumbersAsNumbers = flags.ShowNumbersAsNumbers;
            settings.ShowDatesAsDates = flags.ShowDatesAsDates;
            settings.AnySentinels = anySentinels;
            settings.Sentinels = sentinels;
            settings.MaxSentinelLength = maxSentinelLength;
            settings.ShowMissingsAs = showMissingsAs;
            settings.TryNumberFirst = tryNumberFirst;

            int lb = context.LowerBound;
            int adj = lb - 1;
            if (numRowsInReturn <= 0 || numColsInReturn <= 0) throw new CsvException("Subscript out of range");
            context.CheckResultSize(numRowsInReturn, numColsInReturn);
            var ret = (object[,])Array.CreateInstance(typeof(object), new[] { numRowsInReturn, numColsInReturn }, new[] { lb, lb });
            int mslia = context.MaxStringLength;
            bool showMissingsAsEmpty = showMissingsAs == null;

            Buf buffer = pr.Buffer;
            int[] starts = pr.Starts, lengths = pr.Lengths, rowIndexes = pr.RowIndexes, colIndexes = pr.ColIndexes, quoteCounts = pr.QuoteCounts;
            // With no conversion, trimming, sentinels or special treatment of quotes, ConvertField
            // only unquotes; FieldWithoutConversion does that straight from the buffer.
            bool plain = !colByColFormatting && !anyConversion && !anySentinels && !flags.KeepQuotes && !flags.ConvertQuoted;
            // ConvertField tries an unquoted field as a number first when TryNumberFirst; that
            // can be done straight from the buffer, making a string only for non-numbers. (Its
            // trimming of spaces first can't change the result: the grammar allows spaces.)
            bool numbersFirst = !colByColFormatting && settings.TryNumberFirst;
            char[] chars = buffer.Chars;
            bool keepQuotes = flags.KeepQuotes;
            object missing = showMissingsAs;

            // Fills the cells of fields kFrom to kTo, in order. Returns the error raised by the first
            // field that fails, or null if none does.
            Func<int, int, Exception> fill = (kFrom, kTo) =>
            {
                try
                {
                    double number;
                    for (int k = kFrom; k <= kTo; k++)
                    {
                        int i = rowIndexes[k];
                        int j = colIndexes[k] - sk + 1;
                        if (j >= 1 && j <= numColsInReturn)
                        {
                            if (context.FromWorksheet && lengths[k] > mslia)
                            {
                                int unquotedLength = Conversion.Unquote(buffer.Mid(starts[k], lengths[k]), Vba.DQ, 4, keepQuotes).Length;
                                if (unquotedLength > mslia)
                                {
                                    string err = "The file has a field (row " + (i + skipToRow - 1) + ", column " + (j + sk - 1) +
                                        ") of length " + Vba.FormatThousands(unquotedLength);
                                    err += mslia >= 32767
                                        ? ". Excel cells cannot contain strings longer than " + Vba.FormatThousands(mslia)
                                        : ". An array containing a string longer than " + Vba.FormatThousands(mslia) + " cannot be returned from VBA to an Excel worksheet";
                                    throw new CsvException(err);
                                }
                            }
                            if (plain)
                            {
                                ret[i + adj, j + adj] = FieldWithoutConversion(buffer, starts[k], lengths[k], quoteCounts[k], missing);
                            }
                            else if (colByColFormatting)
                            {
                                ret[i + adj, j + adj] = buffer.Mid(starts[k], lengths[k]);
                            }
                            else if (numbersFirst && quoteCounts[k] == 0 &&
                                Conversion.CastToDouble(chars, starts[k] - 1, lengths[k], settings, out number))
                            {
                                ret[i + adj, j + adj] = number;
                            }
                            else
                            {
                                ret[i + adj, j + adj] = Conversion.ConvertField(buffer.Field(starts[k], lengths[k]), lengths[k], quoteCounts[k], settings);
                            }
                        }
                    }
                    return null;
                }
                catch (Exception ex)
                {
                    return ex;
                }
            };

            // Each field is independent of the others, so a large file's fields are split into
            // chunks filled on the thread pool. The error raised is still that of the first field
            // in the file that fails, as when filling in order.
            int numFields = pr.NumFields;
            Exception failure;
            if (numFields < ParallelThreshold)
            {
                failure = fill(1, numFields);
            }
            else
            {
                int numChunks = Math.Min(Environment.ProcessorCount * 4, (numFields + MinChunkSize - 1) / MinChunkSize);
                int chunkSize = (numFields + numChunks - 1) / numChunks;
                var failures = new Exception[numChunks];
                System.Threading.Tasks.Parallel.For(0, numChunks, c =>
                {
                    int kFrom = 1 + c * chunkSize;
                    failures[c] = fill(kFrom, Math.Min(numFields, kFrom + chunkSize - 1));
                });
                failure = null;
                foreach (var f in failures)
                {
                    if (f != null) { failure = f; break; }
                }
            }
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();

            int numRowsPopulated = pr.NumRowsFound;
            int numColsPopulated = pr.NumColsFound - sk + 1;

            // With ConvertTypes an array, the padding is done after the column-by-column conversion
            // below, so that it isn't converted itself.
            bool padNow = !showMissingsAsEmpty && !colByColFormatting;
            if (pr.Ragged)
            {
                if (padNow)
                {
                    for (int i = 1 + adj; i <= numRowsInReturn + adj; i++)
                        for (int j = 1 + adj; j <= numColsInReturn + adj; j++)
                            if (ret[i, j] == null) ret[i, j] = showMissingsAs;
                }
                if (hr != null && hr.GetLength(1) < numColsInReturn + sk - 1)
                {
                    hr = Widen(hr, numColsInReturn + sk - 1);
                    headerRow = hr;
                }
            }
            else if (padNow)
            {
                if (numColsInReturn > numColsPopulated)
                {
                    for (int i = 1 + adj; i <= numRowsInReturn + adj; i++)
                        for (int j = numColsPopulated + 1 + adj; j <= numColsInReturn + adj; j++)
                            ret[i, j] = showMissingsAs;
                }
                if (numRowsInReturn > numRowsPopulated)
                {
                    for (int i = numRowsPopulated + 1 + adj; i <= numRowsInReturn + adj; i++)
                        for (int j = 1 + adj; j <= numColsInReturn + adj; j++)
                            if (ret[i, j] == null) ret[i, j] = showMissingsAs;
                }
            }

            if (sk > 1 && hr != null)
            {
                var truncated = (string[,])Array.CreateInstance(typeof(string), new[] { 1, numColsInReturn }, new[] { 1, 1 });
                // Columns beyond the file's header line (NumCols too large) are "".
                for (int i = 1; i <= numColsInReturn; i++)
                {
                    truncated[1, i] = i + sk - 1 <= hr.GetLength(1) ? hr[1, i + sk - 1] : "";
                }
                hr = truncated;
                headerRow = hr;
            }

            // No type conversion for the top row of the return in this case
            // (nor should header fields matching MissingStrings become ShowMissingsAs). With
            // ConvertTypes an array the top row holds the raw fields, still quoted, so it is
            // always replaced, and the column-by-column conversion below skips it.
            bool headerReturned = headerRowNum == skipToRow;
            // hr is null if the header row is beyond the end of the file: the top row is then padding,
            // like the rest.
            if (headerReturned && hr != null && (anyConversion || anySentinels || colByColFormatting))
            {
                for (int i = 1; i <= Math.Min(hr.GetLength(1), numColsInReturn); i++)
                {
                    ret[1 + adj, i + adj] = hr[1, i];
                }
            }

            if (colByColFormatting)
            {
                int nr = numRowsInReturn, ncr = numColsInReturn;
                int nch = hr == null ? 0 : hr.GetLength(1);
                for (int j = 1; j <= ncr; j++)
                {
                    // The header row has already been cut to start at SkipToCol.
                    string unquotedHeader = j <= nch ? hr[1, j] : "-1";
                    object ct;
                    if (!ctDict.TryGetValue((double)(j + sk - 1), out ct) &&
                        !ctDict.TryGetValue(unquotedHeader, out ct) &&
                        !ctDict.TryGetValue(0.0, out ct))
                    {
                        ct = "";
                    }
                    Conversion.ParseCTString((string)ct, ref flags);
                    var colSentinels = new Dictionary<string, object>(StringComparer.Ordinal);
                    Conversion.MakeSentinels(colSentinels, flags.ConvertQuoted, strDelimiter, out maxSentinelLength, out anySentinels,
                        flags.ShowBooleansAsBooleans, flags.ShowErrorsAsErrors, ref showMissingsAs, trueStrings, falseStrings, missingStrings);
                    var colSettings = baseSettings.Clone();
                    colSettings.AnyConversion = flags.ShowNumbersAsNumbers || flags.ShowDatesAsDates || flags.ShowBooleansAsBooleans || flags.ShowErrorsAsErrors;
                    colSettings.TrimFields = flags.TrimFields;
                    colSettings.ConvertQuoted = flags.ConvertQuoted;
                    colSettings.KeepQuotes = flags.KeepQuotes;
                    colSettings.ShowNumbersAsNumbers = flags.ShowNumbersAsNumbers;
                    colSettings.ShowDatesAsDates = flags.ShowDatesAsDates;
                    colSettings.AnySentinels = anySentinels;
                    colSettings.Sentinels = colSentinels;
                    colSettings.MaxSentinelLength = maxSentinelLength;
                    colSettings.ShowMissingsAs = showMissingsAs;
                    colSettings.TryNumberFirst = flags.ShowNumbersAsNumbers &&
                        (!anySentinels || Conversion.SentinelsAreNumericSafe(colSentinels, baseSettings));
                    for (int i = headerReturned ? 2 : 1; i <= nr; i++)
                    {
                        object cell = ret[i + adj, j + adj];
                        if (cell != null)
                        {
                            string field = Vba.CStr(cell);
                            ret[i + adj, j + adj] = Conversion.ConvertField(field, field.Length, CountQuotes(field), colSettings);
                        }
                    }
                }
                // The padding, deferred from above: the cells not populated from the file are still null.
                if (!showMissingsAsEmpty)
                {
                    for (int i = 1 + adj; i <= numRowsInReturn + adj; i++)
                        for (int j = 1 + adj; j <= numColsInReturn + adj; j++)
                            if (ret[i, j] == null) ret[i, j] = showMissingsAs;
                }
            }

            return ret;
        }

        // What ConvertField returns when there is no conversion, trimming, sentinel, K or Q: the
        // same result, with one allocation at most.
        private static object FieldWithoutConversion(Buf buffer, int start, int length, int quoteCount, object showMissingsAs)
        {
            if (length == 0) return showMissingsAs;
            if (quoteCount == 0) return buffer.Field(start, length);
            if (buffer.CharAt(start) == '"' && buffer.CharAt(start + length - 1) == '"')
            {
                // VBA's Mid$(Field, 2, FieldLength - 2) fails for the one-character field ".
                if (length == 1) throw new CsvException("Invalid procedure call or argument");
                return quoteCount > 2 ? buffer.Undouble(start + 1, length - 2) : buffer.Mid(start + 1, length - 2);
            }
            return buffer.Field(start, length);
        }

        private static string[,] Widen(string[,] hr, int n)
        {
            var w = (string[,])Array.CreateInstance(typeof(string), new[] { 1, n }, new[] { 1, 1 });
            for (int i = 1; i <= n; i++) w[1, i] = i <= hr.GetLength(1) ? hr[1, i] : "";
            return w;
        }

        private static int CountQuotes(string s)
        {
            int n = 0;
            foreach (char c in s) if (c == '"') n++;
            return n;
        }

        private static bool IsOneAndZero(object a, object b)
        {
            return Vba.IsNumber(a) && Vba.ToDouble(a) == 1 && Vba.IsNumber(b) && Vba.ToDouble(b) == 0;
        }

        // Port of ThrowIfError: an error string returned by a nested call becomes an error.
        private static object ThrowIfError(object data)
        {
            string s = data as string;
            if (s != null && s.StartsWith("#", StringComparison.Ordinal) && s.EndsWith("!", StringComparison.Ordinal)) throw new CsvException(s);
            return data;
        }

        // Port of AmendSkipToColAndNumCols: validates SkipToCol and NumCols, and converts them
        // to numbers when given as strings matching headers in the file (read with the caller's
        // Encoding, else a UTF-8 file without a BOM would be read as ANSI and a non-ASCII header not
        // found).
        private static void AmendSkipToColAndNumCols(string fileName, ref object skipToCol, ref object numCols,
            object delimiter, bool ignoreRepeated, string comment, bool ignoreEmptyLines, int headerRowNum, object encoding,
            CallContext context)
        {
            const string errBadInput = " must be a positive integer or a string matching a header in the file";
            bool readFile = false;

            // Treat Empty (such as a blank cell) as a missing argument would be treated
            if (skipToCol == null) skipToCol = 1;
            if (numCols == null) numCols = 0;

            if (Vba.IsNumber(skipToCol))
            {
                double d = Vba.ToDouble(skipToCol);
                if (d != Vba.CLng(d) || d < 1) throw new CsvException("SkipToCol" + errBadInput);
            }
            else if (skipToCol is string)
            {
                readFile = true;
            }
            else
            {
                throw new CsvException("SkipToCol" + errBadInput);
            }

            if (Vba.IsNumber(numCols))
            {
                double d = Vba.ToDouble(numCols);
                if (d != Vba.CLng(d) || d < 0) throw new CsvException("NumCols" + errBadInput);
            }
            else if (numCols is string)
            {
                readFile = true;
            }
            else
            {
                throw new CsvException("NumCols" + errBadInput);
            }

            if (!readFile) return;

            object unused = null;
            var headers = ThrowIfError(CSVRead(fileName, false, delimiter, ignoreRepeated, "Y-M-D", comment, ignoreEmptyLines, 0,
                headerRowNum, 1, 1, 0, null, null, null, null, encoding, "", ref unused, context)) as Array;
            int realHeaderRowNum = headerRowNum == 0 ? 1 : headerRowNum;
            int n = headers.GetLength(1);
            int lb0 = headers.GetLowerBound(0), lb1 = headers.GetLowerBound(1);

            string s = skipToCol as string;
            if (s != null)
            {
                for (int i = 1; i <= n; i++)
                {
                    if (HeaderEquals(headers.GetValue(lb0, lb1 + i - 1), s))
                    {
                        skipToCol = i;
                        break;
                    }
                }
                if (skipToCol is string)
                {
                    throw new CsvException("Argument SkipToCol was given as the string '" + s +
                        "', but that cannot be found in the header row (row " + realHeaderRowNum + ") of the file.");
                }
            }

            s = numCols as string;
            if (s != null)
            {
                for (int i = 1; i <= n; i++)
                {
                    if (HeaderEquals(headers.GetValue(lb0, lb1 + i - 1), s))
                    {
                        double sk = Vba.ToDouble(skipToCol);
                        if (i >= sk)
                        {
                            numCols = (int)(i - sk + 1);
                        }
                        else
                        {
                            numCols = (int)(sk - i + 1);
                            skipToCol = i;
                        }
                        break;
                    }
                }
                if (numCols is string)
                {
                    throw new CsvException("Argument NumCols was given as the string '" + s +
                        "', but that cannot be found in the header row (row " + realHeaderRowNum + ") of the file.");
                }
            }
        }

        // VBA's Headers(1, i) = s for a Variant header: Empty compares as "".
        private static bool HeaderEquals(object header, string s)
        {
            if (header == null) return s.Length == 0;
            string h = header as string;
            return h != null && string.Equals(h, s, StringComparison.Ordinal);
        }

        // Port of InferDelimiter: the first comma, tab, pipe, semi-colon or colon outside quotes
        // in the first 10,000 or so characters.
        private static string InferDelimiter(SourceType st, string fileNameOrContents, string decimalSeparator, string charSet)
        {
            const int chunkSize = 1000;
            const int maxChunks = 10;
            bool evenQuotes = true;

            if (st == SourceType.File)
            {
                using (var stream = new TextSource(fileNameOrContents, charSet))
                {
                    if (stream.EmptyFile) throw new CsvException("File is empty");
                    int j = 0;
                    while (!stream.EOS && j <= maxChunks)
                    {
                        j++;
                        string contents = stream.ReadText(chunkSize);
                        foreach (char c in contents)
                        {
                            if (c == '"')
                            {
                                evenQuotes = !evenQuotes;
                            }
                            else if ((c == ',' || c == '\t' || c == '|' || c == ';' || c == ':') && evenQuotes &&
                                c.ToString() != decimalSeparator)
                            {
                                string result = c.ToString();
                                if (result == ":" && j == 1) result = AmendDelimiterIfFirstFieldIsDateTime(contents, result);
                                return result;
                            }
                        }
                    }
                }
            }
            else if (st == SourceType.String)
            {
                string contents = fileNameOrContents;
                int maxChars = Math.Min(maxChunks * chunkSize, contents.Length);
                for (int i = 1; i <= maxChars; i++)
                {
                    char c = contents[i - 1];
                    if (c == '"')
                    {
                        evenQuotes = !evenQuotes;
                    }
                    else if ((c == ',' || c == '\t' || c == '|' || c == ';' || c == ':') && evenQuotes &&
                        c.ToString() != decimalSeparator)
                    {
                        string result = c.ToString();
                        if (result == ":" && i < 100) result = AmendDelimiterIfFirstFieldIsDateTime(contents, result);
                        return result;
                    }
                }
            }
            else
            {
                throw new CsvException("Cannot infer delimiter directly from URL");
            }

            // No common delimiter outside quotes: assume comma, unless that's the decimal separator.
            return decimalSeparator == "," ? ";" : ",";
        }

        // Port of AmendDelimiterIfFirstFieldIsDateTime: avoids taking the colons in a first field
        // that is a date-with-time as the delimiter.
        private static string AmendDelimiterIfFirstFieldIsDateTime(string firstChunk, string delimiter)
        {
            foreach (string trialDelim in new[] { ",", "\t", "|", ";", "\r", "\n" })
            {
                int delimAt = firstChunk.IndexOf(trialDelim, StringComparison.Ordinal) + 1;
                if (delimAt > 0)
                {
                    string firstField = firstChunk.Substring(0, delimAt - 1);
                    if (firstField.IndexOf('-') >= 0 || firstField.IndexOf('/') >= 0 || firstField.IndexOf(' ') >= 0)
                    {
                        string sysDateSeparator = Dates.SystemDateSeparator();
                        foreach (string dateSeparator in new[] { "/", "-", " " })
                        {
                            for (int dateOrder = 0; dateOrder <= 2; dateOrder++)
                            {
                                double dt;
                                if (Dates.CastToDate(firstField, dateOrder, dateSeparator, sysDateSeparator, out dt) ||
                                    Dates.CastISO8601(firstField, out dt, true, true))
                                {
                                    return trialDelim == "\r" || trialDelim == "\n" ? "," : trialDelim;
                                }
                            }
                        }
                    }
                }
            }
            return delimiter;
        }
    }
}
