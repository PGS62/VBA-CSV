using System;

namespace CSVReadWrite.AddIn.Core
{
    // The text being parsed, with VBA string semantics: 1-based positions, and a length that
    // may include padding beyond the part filled from the file (see GetMoreFromStream).
    internal abstract class Buf
    {
        internal abstract int Length { get; }
        // VBA's InStr(start1, Buffer, what): 1-based, 0 if not found.
        internal abstract int InStr(int start1, string what);
        // VBA's Mid$(Buffer, start1, length).
        internal abstract string Mid(int start1, int length);

        // VBA's Mid$(Buffer, start1, Len(what)) = what, without making a string.
        internal abstract bool MidEquals(int start1, string what);

        // As Mid, for a field of the result: a field of one ASCII character is a shared string,
        // saving an allocation per field in files of short fields.
        internal virtual string Field(int start1, int length)
        {
            return Mid(start1, length);
        }

        // A quoted field's contents: the length characters from start1, with each "" as ".
        // (As VBA's Replace(s, """""", """"): non-overlapping, left to right.)
        internal virtual string Undouble(int start1, int length)
        {
            return Mid(start1, length).Replace("\"\"", "\"");
        }

        internal abstract char CharAt(int pos1);

        // The characters, for reading a field without making a string of it (position p is
        // Chars[p - 1]).
        internal abstract char[] Chars { get; }

        protected static readonly string[] OneCharStrings = MakeOneCharStrings();

        private static string[] MakeOneCharStrings()
        {
            var a = new string[128];
            for (int c = 0; c < 128; c++) a[c] = ((char)c).ToString();
            return a;
        }
    }

    // The whole text in one array: when reading all of a file, or CSV text passed in. Already
    // ends with the line ending VBA appends (see Terminate).
    internal sealed class TextBuf : Buf
    {
        private readonly char[] _a;
        private readonly int _len;

        internal TextBuf(char[] a, int len)
        {
            _a = a;
            _len = len;
        }

        // A copy of s, with the line ending VBA appends.
        internal static TextBuf FromString(string s)
        {
            var a = new char[s.Length + 2];
            s.CopyTo(0, a, 0, s.Length);
            return new TextBuf(a, Terminate(a, s.Length));
        }

        // Ensures the first len characters of a end with a line ending, as the VBA does: it
        // appends vbCrLf, or vbLf after a final vbCr. a needs room for two more characters.
        // Returns the new length.
        internal static int Terminate(char[] a, int len)
        {
            if (len == 0 || (a[len - 1] != '\r' && a[len - 1] != '\n'))
            {
                a[len] = '\r';
                a[len + 1] = '\n';
                return len + 2;
            }
            if (a[len - 1] == '\r')
            {
                a[len] = '\n';
                return len + 1;
            }
            return len;
        }

        internal override int Length { get { return _len; } }

        internal override char[] Chars { get { return _a; } }

        internal override int InStr(int start1, string what)
        {
            if (start1 > _len) return 0;
            if (what.Length == 0) return start1;
            char first = what[0];
            int last = _len - what.Length;
            for (int p = start1 - 1; p <= last; p++)
            {
                if (_a[p] != first) continue;
                int k = 1;
                while (k < what.Length && _a[p + k] == what[k]) k++;
                if (k == what.Length) return p + 1;
            }
            return 0;
        }

        // The position (1-based) of the first delimiter, line feed, carriage return or quote at
        // or after start1, with which = 1, 2, 3 or 4 respectively (as Min4 of the four InStr
        // results in the VBA: they can't start with the same character, so the first found is
        // the minimum); Length + 1 if there's none.
        internal int NextSpecial(int start1, string delimiter, char quote, out int which)
        {
            char d0 = delimiter[0];
            int dl = delimiter.Length;
            char[] a = _a;
            int len = _len;
            for (int p = start1 - 1; p < len; p++)
            {
                char c = a[p];
                if (c == d0)
                {
                    if (dl == 1 || MidEquals(p + 1, delimiter))
                    {
                        which = 1;
                        return p + 1;
                    }
                }
                else if (c == '\n')
                {
                    which = 2;
                    return p + 1;
                }
                else if (c == '\r')
                {
                    which = 3;
                    return p + 1;
                }
                else if (c == quote)
                {
                    which = 4;
                    return p + 1;
                }
            }
            which = 0;
            return len + 1;
        }

        // An upper bound on the number of fields in the text from position start1 on: each field
        // but the last ends at a
        // delimiter or a line ending, and each of those starts with the delimiter's first
        // character, a line feed, or a carriage return not followed by a line feed. (Counts too
        // many where those are inside quotes or comment lines, or delimiters are repeated.) A
        // large text is counted in chunks on the thread pool.
        internal long CountFieldsUpperBound(char d0, int start1)
        {
            char[] a = _a;
            int len = _len;
            Func<int, int, long> count = (from, to) =>
            {
                long n = 0;
                for (int p = from; p < to; p++)
                {
                    char c = a[p];
                    if (c == d0 || c == '\n' || (c == '\r' && (p + 1 >= len || a[p + 1] != '\n'))) n++;
                }
                return n;
            };
            const int chunkSize = 1 << 20;
            int first = Math.Max(0, start1 - 1);
            if (len - first < 4 * chunkSize) return 1 + count(first, len);
            int numChunks = (len - first + chunkSize - 1) / chunkSize;
            var counts = new long[numChunks];
            System.Threading.Tasks.Parallel.For(0, numChunks, c =>
                counts[c] = count(first + c * chunkSize, (int)Math.Min(len, first + (long)(c + 1) * chunkSize)));
            long total = 1;
            foreach (long n in counts) total += n;
            return total;
        }

        // InStr(start1, Buffer, c): 1-based, 0 if not found.
        internal int IndexOf(int start1, char c)
        {
            if (start1 > _len) return 0;
            return Array.IndexOf(_a, c, start1 - 1, _len - start1 + 1) + 1;
        }

        internal override string Mid(int start1, int length)
        {
            if (length < 0 || start1 < 1) throw new CsvException("Invalid procedure call or argument");
            if (start1 > _len || length == 0) return "";
            if (start1 - 1 + length > _len) length = _len - start1 + 1;
            return new string(_a, start1 - 1, length);
        }

        internal override char CharAt(int pos1)
        {
            if (pos1 < 1 || pos1 > _len) throw new IndexOutOfRangeException();
            return _a[pos1 - 1];
        }

        // One allocation: the characters are gathered in a reused scratch array, one per thread
        // as CsvReader builds the cells of the result on several threads.
        [ThreadStatic] private static char[] t_scratch;

        internal override string Undouble(int start1, int length)
        {
            if (start1 < 1 || length < 0) throw new CsvException("Invalid procedure call or argument");
            if (start1 - 1 + length > _len) length = Math.Max(0, _len - start1 + 1);
            char[] scratch = t_scratch;
            if (scratch == null || scratch.Length < length)
                t_scratch = scratch = new char[Math.Max(length, scratch == null ? 256 : 2 * scratch.Length)];
            int n = 0, end = start1 - 1 + length;
            for (int p = start1 - 1; p < end; p++)
            {
                char c = _a[p];
                scratch[n++] = c;
                if (c == '"' && p + 1 < end && _a[p + 1] == '"') p++;
            }
            return new string(scratch, 0, n);
        }

        internal override string Field(int start1, int length)
        {
            if (length == 1 && start1 >= 1 && start1 <= _len)
            {
                char c = _a[start1 - 1];
                if (c < 128) return OneCharStrings[c];
            }
            return Mid(start1, length);
        }

        internal override bool MidEquals(int start1, string what)
        {
            if (start1 < 1 || start1 - 1 + what.Length > _len) return false;
            for (int k = 0; k < what.Length; k++)
            {
                if (_a[start1 - 1 + k] != what[k]) return false;
            }
            return true;
        }
    }

    // A buffer filled from a file chunk by chunk (VBA's "streaming" mode, used when only
    // NumRows rows are wanted). Grows as VBA's Buffer string does, padded with "?".
    internal sealed class StreamBuf : Buf
    {
        private char[] _a = new char[0];
        private int _len;

        internal override int Length { get { return _len; } }

        internal override char[] Chars { get { return _a; } }

        internal override char CharAt(int pos1)
        {
            if (pos1 < 1 || pos1 > _len) throw new IndexOutOfRangeException();
            return _a[pos1 - 1];
        }

        // The longest char array .NET Framework allocates without gcAllowVeryLargeObjects
        // (which an add-in cannot set): measured.
        internal const int MaxChars = 1073741795;

        // Buffer = Buffer & String(n, "?"); _len + n must not exceed MaxChars.
        internal void Expand(int n)
        {
            if (_len + n > _a.Length)
            {
                var b = new char[Math.Max(_len + n, (int)Math.Min(2L * _a.Length, MaxChars))];
                Array.Copy(_a, b, _len);
                _a = b;
            }
            if (n > 0)
            {
                // Fill with "?" by copying what's filled so far, doubling each time
                _a[_len] = '?';
                for (int filled = 1; filled < n; filled *= 2)
                {
                    Array.Copy(_a, _len, _a, _len + filled, Math.Min(filled, n - filled));
                }
            }
            _len += n;
        }

        // Drops the first n characters, so that position p becomes p - n. (Not in the VBA,
        // whose buffer keeps the rows before SkipToRow: a memory saving only.)
        internal void DiscardFirst(int n)
        {
            Array.Copy(_a, n, _a, 0, _len - n);
            _len -= n;
        }

        internal override int InStr(int start1, string what)
        {
            if (start1 > _len) return 0;
            if (what.Length == 0) return start1;
            char first = what[0];
            int last = _len - what.Length;
            for (int p = start1 - 1; p <= last; p++)
            {
                if (_a[p] != first) continue;
                int k = 1;
                while (k < what.Length && _a[p + k] == what[k]) k++;
                if (k == what.Length) return p + 1;
            }
            return 0;
        }

        internal override string Mid(int start1, int length)
        {
            if (length < 0 || start1 < 1) throw new CsvException("Invalid procedure call or argument");
            if (start1 > _len || length == 0) return "";
            if (start1 - 1 + length > _len) length = _len - start1 + 1;
            return new string(_a, start1 - 1, length);
        }

        internal override bool MidEquals(int start1, string what)
        {
            if (start1 < 1 || start1 - 1 + what.Length > _len) return false;
            for (int k = 0; k < what.Length; k++)
            {
                if (_a[start1 - 1 + k] != what[k]) return false;
            }
            return true;
        }
    }

    // What ParseCSVContents returns: the buffer, and for field k (1 to NumFields) where it
    // starts and its length in the buffer, its row and column in the return, and how many
    // quote characters it contains. Arrays are 1-based, as in the VBA (element 0 unused).
    internal sealed class ParseResult
    {
        internal Buf Buffer;
        internal int NumRowsFound;
        internal int NumColsFound;
        internal int NumFields;
        internal bool Ragged;
        internal int[] Starts;
        internal int[] Lengths;
        internal int[] RowIndexes;
        internal int[] ColIndexes;
        internal int[] QuoteCounts;
        // The header row, 1-based (1 To 1, 1 To n), or null (VBA's Empty).
        internal string[,] HeaderRow;
    }

    // Port of ParseCSVContents and its sub-routines (modCSVReadWrite.bas). The logic, and
    // its 1-based positions, follow the VBA line by line, so that results are identical,
    // including for malformed files.
    internal sealed class Parser
    {
        private const int StreamChunkSize = 5000;
        // When streaming, the parsed text before SkipToRow is discarded in chunks of at least
        // this many characters (each discard copies the rest of the buffer down).
        internal static int DiscardChunk = 1 << 20;
        // false keeps all the text, as the VBA does (for tests).
        internal static bool DiscardSkippedText = true;

        private Buf _buffer;
        private StreamBuf _streamBuf;   // = _buffer when streaming
        private TextSource _stream;
        private bool _streaming;
        private int _bufferUpdatedTo;
        // When streaming, the number of characters of line ending that GetMoreFromStream added
        // at the end of the text (0, 1 or 2), so not part of the file.
        private int _terminatorLen;

        private readonly string _quoteChar;
        private readonly string _delimiter;
        private readonly string _comment;
        private readonly bool _ignoreEmptyLines;

        private Parser(string quoteChar, string delimiter, string comment, bool ignoreEmptyLines)
        {
            _quoteChar = quoteChar;
            _delimiter = delimiter;
            _comment = comment;
            _ignoreEmptyLines = ignoreEmptyLines;
        }

        // contents is the CSV text, or null to read from stream. headerRow is the VBA's ByRef
        // HeaderRow, set as soon as the header row is parsed (so even if parsing then fails).
        internal static ParseResult ParseCSVContents(string contents, TextSource stream, string quoteChar,
            string delimiter, string comment, bool ignoreEmptyLines, bool ignoreRepeated, int skipToRow,
            int headerRowNum, int numRows, int estNumChars, ref object headerRow)
        {
            var p = new Parser(quoteChar, delimiter, comment, ignoreEmptyLines);
            return p.Parse(contents, stream, ignoreRepeated, skipToRow, headerRowNum, numRows, estNumChars, ref headerRow);
        }

        // Capacity for the field arrays when all the text is in memory: an upper bound on the
        // fields from position start1 on, so the arrays are never enlarged (enlarging very large
        // arrays forces full garbage collections). Beyond 2^26 fields they are, as before.
        // (Not a constant, so the test harness can compare with the arrays grown as needed.)
        internal static bool PresizeFieldArrays = true;

        private int UpperBoundCapacity(TextBuf text, int start1)
        {
            return (int)Math.Max(8, Math.Min(text.CountFieldsUpperBound(_delimiter[0], start1), 1 << 26));
        }

        private ParseResult Parse(string contents, TextSource stream, bool ignoreRepeated, int skipToRow,
            int headerRowNum, int numRows, int estNumChars, ref object headerRowOut)
        {
            var r = new ParseResult();
            headerRowOut = null;
            TextBuf text = null;
            int origLen = 0;
            if (contents != null)
            {
                origLen = contents.Length;
                text = TextBuf.FromString(contents);
            }
            else
            {
                _stream = stream;
                if (numRows == 0)
                {
                    text = stream.ReadAllTerminated(out origLen);
                }
                else
                {
                    _streaming = true;
                    _streamBuf = new StreamBuf();
                    _buffer = _streamBuf;
                    GetMoreFromStream();
                }
            }

            int lComment = _comment.Length;
            bool doSkipping = lComment > 0 || _ignoreEmptyLines;

            string[] searchFor = null;
            string[] quoteArray = null;
            if (_streaming)
            {
                searchFor = new[] { null, _delimiter, "\n", "\r", _quoteChar };
                quoteArray = new[] { null, _quoteChar };
                _specialChars = searchFor;
                _quoteOnly = quoteArray;
            }

            int lDlm = _delimiter.Length;
            if (lDlm == 0) throw new CsvException("Delimiter must not be the null string");

            if (!_streaming)
            {
                _buffer = text;
                _bufferUpdatedTo = _buffer.Length;
            }
            else
            {
                origLen = _buffer.Length;
            }
            char quote = _quoteChar[0];

            // Initial capacity only: a poor estimate costs reallocations, not correctness.
            int initialSize = 8;
            if (!_streaming && skipToRow == 1 && PresizeFieldArrays)
            {
                initialSize = UpperBoundCapacity(text, 1);
            }
            else if (skipToRow == 1)
            {
                int total = _streaming ? estNumChars : _buffer.Length;
                if (total <= 0) total = 10000;
                int firstLineEnd = _buffer.InStr(1, "\n");
                if (firstLineEnd == 0) firstLineEnd = _buffer.InStr(1, "\r");
                if (firstLineEnd < 1 || firstLineEnd > _buffer.Length) firstLineEnd = Math.Max(1, _buffer.Length);
                int estCols = 1, pos = 0;
                while ((pos = _buffer.InStr(pos + 1, _delimiter)) > 0 && pos <= firstLineEnd) estCols++;
                long estRows = numRows > 0 ? numRows : total / firstLineEnd;
                if (estRows < 1) estRows = 1;
                long est = estCols * estRows;
                if (est > total) est = total;
                if (est < 8) est = 8;
                initialSize = (int)Math.Min(est, 1 << 26);
            }

            int[] starts = new int[initialSize + 1];
            int[] lengths = new int[initialSize + 1];
            int[] rowIndexes = new int[initialSize + 1];
            int[] colIndexes = new int[initialSize + 1];
            int[] quoteCounts = new int[initialSize + 1];
            int ubound = initialSize;

            int i = 0, j = 1;
            // (posLF and posCR stay 0: the main loop no longer caches them, so SkipLines, which
            // takes them ByVal, always searches afresh, with the same result.)
            int posLF = 0, posCR = 0, posQC = 0;
            int which = 0;
            int quoteCount = 0;
            int numFields = 0, numColsFound = 0;
            bool ragged = false;
            string[,] headerRow = null;

            if (doSkipping) SkipLines(lComment, ref i, posLF, posCR);

            if (ignoreRepeated)
            {
                // Repeated delimiters at the start of the first line. i is the position before
                // the next field, so a delimiter there starts at i + 1.
                while (DelimiterAt(i + 1)) i += lDlm;
            }

            int colNum = 1, rowNum = 1;
            bool evenQuotes = true;
            starts[1] = i + 1;
            bool haveReachedSkipToRow = skipToRow == 1;

            while (true)
            {
                if (evenQuotes)
                {
                    if (!_streaming)
                    {
                        // The VBA's four cached InStr calls and Min4, as one scan
                        i = text.NextSpecial(i + 1, _delimiter, quote, out which);
                    }
                    else
                    {
                        i = SearchInBuffer(searchFor, i + 1, ref which);
                    }

                    if (i >= _bufferUpdatedTo + 1) break;

                    if (j + 1 > ubound)
                    {
                        ubound *= 2;
                        Array.Resize(ref starts, ubound + 1);
                        Array.Resize(ref lengths, ubound + 1);
                        Array.Resize(ref rowIndexes, ubound + 1);
                        Array.Resize(ref colIndexes, ubound + 1);
                        Array.Resize(ref quoteCounts, ubound + 1);
                    }

                    switch (which)
                    {
                        case 1: // Found Delimiter
                            lengths[j] = i - starts[j];
                            if (ignoreRepeated)
                            {
                                while (DelimiterAt(i + lDlm)) i += lDlm;
                            }
                            starts[j + 1] = i + lDlm;
                            colIndexes[j] = colNum; rowIndexes[j] = rowNum;
                            colNum++;
                            quoteCounts[j] = quoteCount; quoteCount = 0;
                            j++;
                            numFields++;
                            i = i + lDlm - 1;
                            break;

                        case 2:
                        case 3: // Found line ending
                            lengths[j] = i - starts[j];
                            if (which == 3)
                            {
                                // Windows rather than Mac or Unix line ending
                                if (_buffer.MidEquals(i + 1, "\n")) i++;
                            }

                            if (doSkipping) SkipLines(lComment, ref i, posLF, posCR);

                            bool droppedField = false;
                            if (ignoreRepeated)
                            {
                                // Repeated delimiters at the end of the line: all but one are
                                // already handled.
                                if (lengths[j] == 0 && colNum > 1)
                                {
                                    j--;
                                    colNum--;
                                    numFields--;
                                    droppedField = true;
                                }
                                // Delimiters at the start of the next line (i is its last
                                // character before it, the line ending)
                                while (DelimiterAt(i + 1)) i += lDlm;
                            }
                            starts[j + 1] = i + 1;

                            if (colNum > numColsFound)
                            {
                                if (numColsFound > 0) ragged = true;
                                numColsFound = colNum;
                            }
                            else if (colNum < numColsFound)
                            {
                                ragged = true;
                            }

                            colIndexes[j] = colNum; rowIndexes[j] = rowNum;
                            // If the empty last field was dropped, field j is the one before it, whose
                            // quote count was stored at its delimiter; the dropped field's (zero) must
                            // not replace it.
                            if (!droppedField) quoteCounts[j] = quoteCount;
                            quoteCount = 0;

                            if (haveReachedSkipToRow ? rowNum + skipToRow - 1 == headerRowNum : rowNum == headerRowNum)
                            {
                                headerRow = GetLastParsedRow(starts, lengths, colIndexes, quoteCounts, j, false);
                                headerRowOut = headerRow;
                            }

                            colNum = 1; rowNum++;
                            j++;
                            numFields++;

                            if (haveReachedSkipToRow)
                            {
                                if (rowNum == numRows + 1) goto Done;
                            }
                            else if (rowNum == skipToRow)
                            {
                                haveReachedSkipToRow = true;
                                int tmp = starts[j];
                                ubound = _streaming || !PresizeFieldArrays ? 8 : UpperBoundCapacity(text, tmp);
                                starts = new int[ubound + 1]; lengths = new int[ubound + 1]; rowIndexes = new int[ubound + 1];
                                colIndexes = new int[ubound + 1]; quoteCounts = new int[ubound + 1];
                                rowNum = 1; j = 1; numFields = 0;
                                starts[1] = tmp;
                            }

                            // When streaming, the text of the rows before SkipToRow is not needed
                            // once parsed (a header row among them is held as strings), so it is
                            // discarded: as it goes in chunks of at least DiscardChunk characters,
                            // and once more on reaching SkipToRow. Positions shift down to match.
                            if (_streaming && DiscardSkippedText && (!haveReachedSkipToRow || (rowNum == 1 && j == 1)))
                            {
                                int d = starts[j] - 1;
                                if (d >= DiscardChunk || (haveReachedSkipToRow && d > 0))
                                {
                                    _streamBuf.DiscardFirst(d);
                                    _bufferUpdatedTo -= d;
                                    origLen -= d;
                                    i -= d;
                                    posQC -= d;
                                    starts[1] = starts[j] - d;
                                    j = 1;
                                    numFields = 0;
                                }
                            }
                            break;

                        case 4: // Found QuoteChar
                            evenQuotes = false;
                            quoteCount++;
                            break;
                    }
                }
                else
                {
                    if (!_streaming)
                    {
                        posQC = text.IndexOf(i + 1, quote);
                    }
                    else
                    {
                        int unused = 0;
                        if (posQC <= i) posQC = SearchInBuffer(quoteArray, i + 1, ref unused);
                        // SearchInBuffer gives _bufferUpdatedTo + 1, not 0, for none before the
                        // end of the text.
                        if (posQC > _bufferUpdatedTo) posQC = 0;
                    }

                    if (posQC == 0)
                    {
                        // Malformed (not RFC4180 compliant): an odd number of quotes. The field
                        // with the unmatched quote runs to the end of the file, and is the last
                        // field of the last line. When streaming, the file's text ends before the
                        // line ending GetMoreFromStream added (origLen is not maintained then).
                        int textEnd = _streaming ? _bufferUpdatedTo - _terminatorLen : origLen;
                        lengths[j] = textEnd - starts[j] + 1;
                        colIndexes[j] = colNum; rowIndexes[j] = rowNum;
                        rowNum++;
                        // As at the end of any other line: so that short rows are padded with ShowMissingsAs
                        if (colNum > numColsFound)
                        {
                            if (numColsFound > 0) ragged = true;
                            numColsFound = colNum;
                        }
                        else if (colNum < numColsFound)
                        {
                            ragged = true;
                        }
                        numFields++;
                        goto Done;
                    }
                    i = posQC;
                    evenQuotes = true;
                    quoteCount++;
                }
            }
        Done:

            r.NumRowsFound = rowNum - 1;
            int numRowsInFile = haveReachedSkipToRow ? skipToRow - 1 + rowNum - 1 : rowNum - 1;

            if (skipToRow > numRowsInFile)
            {
                if (numRows == 0)
                {
                    // Reading from SkipToRow to the end of the file would be no rows at all.
                    string rowDescription = "";
                    if (_ignoreEmptyLines && _comment.Length > 0) rowDescription = "not commented, not empty ";
                    else if (_ignoreEmptyLines) rowDescription = "not empty ";
                    else if (_comment.Length > 0) rowDescription = "not commented ";
                    throw new CsvException("SkipToRow (" + skipToRow + ") exceeds the number of " + rowDescription +
                        "rows in the file (" + numRowsInFile + ")");
                }
                // A set number of rows was asked for: CSVRead returns an array of Empty values.
                numFields = 0;
                r.NumRowsFound = 0;
            }

            r.Buffer = _buffer;
            r.NumColsFound = numColsFound;
            r.NumFields = numFields;
            r.Ragged = ragged;
            r.Starts = starts;
            r.Lengths = lengths;
            r.RowIndexes = rowIndexes;
            r.ColIndexes = colIndexes;
            r.QuoteCounts = quoteCounts;
            r.HeaderRow = headerRow;
            return r;
        }

        // Port of GetLastParsedRow: the row just parsed, ending at field j, trimmed and unquoted.
        private string[,] GetLastParsedRow(int[] starts, int[] lengths, int[] colIndexes, int[] quoteCounts, int j, bool keepQuotes)
        {
            int nc = colIndexes[j];
            var res = (string[,])Array.CreateInstance(typeof(string), new[] { 1, nc }, new[] { 1, 1 });
            for (int i = j; i >= j - nc + 1; i--)
            {
                string field = _buffer.Mid(starts[i], lengths[i]);
                res[1, nc + i - j] = Conversion.Unquote(Vba.Trim(field), Vba.DQ, quoteCounts[i], keepQuotes);
            }
            return res;
        }

        // Port of SkipLines: moves i to the end of the line before the next line that is not
        // commented (or empty, if IgnoreEmptyLines). posLF and posCR are VBA ByVal arguments.
        private void SkipLines(int lComment, ref int i, int posLF, int posCR)
        {
            while (true)
            {
                if (_streaming)
                {
                    int lookAheadBy = Math.Max(lComment, 2);
                    if (i + lookAheadBy > _bufferUpdatedTo && !_stream.EOS) GetMoreFromStream();
                    // At the end of the text: what follows is the vbCrLf written after it, not an
                    // empty line (as for the whole text, where nothing follows).
                    if (i >= _bufferUpdatedTo) return;
                }

                bool skipThisLine = false;
                if (lComment > 0 && _buffer.MidEquals(i + 1, _comment)) skipThisLine = true;
                if (_ignoreEmptyLines && (_buffer.MidEquals(i + 1, "\n") || _buffer.MidEquals(i + 1, "\r"))) skipThisLine = true;

                if (!skipThisLine) return;

                if (_streaming)
                {
                    // Not as the VBA, whose InStr can find the vbCrLf written after the text read
                    // so far (when the skipped line goes on beyond it), so that i lands where the
                    // next read puts text: read on to the line's real end. A CR LF is never split
                    // between reads.
                    int whichEnd = 0;
                    int pos = SearchInBuffer(_lineEnds, i + 1, ref whichEnd);
                    if (whichEnd == 2 && _buffer.MidEquals(pos + 1, "\n")) pos++;
                    i = pos;
                    continue;
                }

                if (posLF <= i) { posLF = _buffer.InStr(i + 1, "\n"); if (posLF == 0) posLF = _bufferUpdatedTo + 1; }
                if (posCR <= i) { posCR = _buffer.InStr(i + 1, "\r"); if (posCR == 0) posCR = _bufferUpdatedTo + 1; }
                if (posLF < posCR) i = posLF;
                else if (posLF == posCR + 1) i = posLF;
                else i = posCR;
            }
        }

        // Port of SearchInBuffer: the position of the first of searchFor (1-based array) at or
        // after startingAt, reading more from the stream as needed; _bufferUpdatedTo + 1 if none.
        private int SearchInBuffer(string[] searchFor, int startingAt, ref int which)
        {
            int res = Search(searchFor, startingAt, _bufferUpdatedTo, ref which);
            if (res > 0 && res <= _bufferUpdatedTo) return res;
            if (_stream.EOS) return _bufferUpdatedTo + 1;

            while (true)
            {
                int prev = _bufferUpdatedTo;
                GetMoreFromStream();
                // Not in the VBA, which searches again from prev + 1: a multi-character
                // delimiter can start before prev and end after it. GetMoreFromStream doesn't stop
                // part-way through a delimiter, but for one that overlaps itself (such as :: in
                // :::) it can't tell where the delimiters fall, and before the read those
                // characters were followed by the sentinels, not the rest of the delimiter. (A
                // quote, line feed or carriage return there would already have been found.)
                int from = prev + 1;
                if (searchFor == _specialChars) from = Math.Max(startingAt, prev + 2 - _delimiter.Length);
                res = Search(searchFor, from, _bufferUpdatedTo, ref which);
                if (res > 0 && res <= _bufferUpdatedTo) return res;
                if (_stream.EOS) return _bufferUpdatedTo + 1;
            }
        }

        // InStrMulti, with tight scans for the two searches of the main loop, which take most
        // of a streamed read's time: the delimiter, line feed, carriage return or quote; and the
        // quote alone. Same results: the delimiter can't start with a quote, line feed or
        // carriage return, so at most one of the four starts at any position.
        private int Search(string[] searchFor, int startingAt, int endingAt, ref int which)
        {
            if (searchFor == _specialChars) return ScanSpecial(startingAt, endingAt, ref which);
            if (searchFor == _quoteOnly)
            {
                int last = Math.Min(endingAt, _buffer.Length);
                if (startingAt > last) return 0;
                which = 1;
                return Array.IndexOf(_buffer.Chars, _quoteChar[0], startingAt - 1, last - startingAt + 1) + 1;
            }
            return InStrMulti(searchFor, startingAt, endingAt, ref which);
        }

        private string[] _specialChars, _quoteOnly;
        private readonly string[] _lineEnds = { null, "\n", "\r" };

        // Whether the delimiter starts at pos1: for IgnoreRepeated. When streaming, reads more
        // first if the delimiter could go on beyond the text read so far (not in the VBA, which
        // compared with the characters written after the text, and so missed a repeated
        // delimiter that a read split).
        private bool DelimiterAt(int pos1)
        {
            if (_streaming)
            {
                while (pos1 + _delimiter.Length - 1 > _bufferUpdatedTo && !_stream.EOS) GetMoreFromStream();
                if (pos1 + _delimiter.Length - 1 > _bufferUpdatedTo) return false;
            }
            return _buffer.MidEquals(pos1, _delimiter);
        }

        private int ScanSpecial(int startingAt, int endingAt, ref int which)
        {
            char[] a = _buffer.Chars;
            int len = _buffer.Length;
            int last = Math.Min(endingAt, len);
            string delimiter = _delimiter;
            char d0 = delimiter[0];
            int dl = delimiter.Length;
            char quote = _quoteChar[0];
            for (int p = startingAt - 1; p < last; p++)
            {
                char c = a[p];
                if (c == d0)
                {
                    if (dl == 1) { which = 1; return p + 1; }
                    if (p <= len - dl)
                    {
                        int m = 1;
                        while (m < dl && a[p + m] == delimiter[m]) m++;
                        if (m == dl) { which = 1; return p + 1; }
                    }
                }
                else if (c == '\n') { which = 2; return p + 1; }
                else if (c == '\r') { which = 3; return p + 1; }
                else if (c == quote) { which = 4; return p + 1; }
            }
            return 0;
        }

        // Port of InStrMulti: the first position from startingAt to endingAt at which one of
        // searchFor(1 To ...) starts (the first of them, if several start there), with which set
        // to its index; 0 if none. As the minimum of an InStr for each, but in one scan: an InStr
        // for a string that's absent (a quote, or a carriage return in a file of line feeds)
        // scanned to the end of the buffer for every field.
        private int InStrMulti(string[] searchFor, int startingAt, int endingAt, ref int which)
        {
            char[] a = _buffer.Chars;
            int len = _buffer.Length;
            int last = Math.Min(endingAt, len);
            for (int p = startingAt - 1; p < last; p++)
            {
                char c = a[p];
                for (int k = 1; k < searchFor.Length; k++)
                {
                    string what = searchFor[k];
                    if (what[0] != c || p > len - what.Length) continue;
                    int m = 1;
                    while (m < what.Length && a[p + m] == what[m]) m++;
                    if (m == what.Length)
                    {
                        which = k;
                        return p + 1;
                    }
                }
            }
            return 0;
        }

        // Port of GetMoreFromStream: appends a chunk of the stream to the buffer, never
        // stopping part-way through a CR LF pair or a multi-character delimiter, then writes
        // vbCrLf, the quote character and the delimiter just beyond the filled part, so that
        // searches for them stop there.
        private void GetMoreFromStream()
        {
            // Read straight into the buffer, rather than as the VBA (ReadText to a string,
            // Terminate, Mid$ statement): the same text, without copying each character three times.
            bool firstPass = true;
            int ld = _delimiter.Length;
            while (true)
            {
                int want = firstPass ? StreamChunkSize : 1;
                firstPass = false;

                // Room for the chunk, the line ending Terminate may add, and the sentinels
                int nChars = want + 2 + ld + 3;
                if (_bufferUpdatedTo + nChars > _streamBuf.Length)
                {
                    // Doubles, as the VBA does, but not beyond the longest possible array.
                    int room = StreamBuf.MaxChars - _streamBuf.Length;
                    if (room < _bufferUpdatedTo + nChars - _streamBuf.Length)
                    {
                        throw new CsvException("The rows to read are too long: the text of NumRows rows " +
                            "can be at most about 1,073,000,000 characters");
                    }
                    _streamBuf.Expand(Math.Min(Math.Max(_streamBuf.Length, nChars), room));
                }
                char[] a = _streamBuf.Chars;
                int start = _bufferUpdatedTo;
                int end = start + _stream.ReadInto(a, start, want);
                if (_stream.EOS)
                {
                    // Terminate: the text ends with a line ending, CR LF if it had none
                    int beforeTerminate = end;
                    if (end == start || (a[end - 1] != '\r' && a[end - 1] != '\n'))
                    {
                        a[end++] = '\r';
                        a[end++] = '\n';
                    }
                    else if (a[end - 1] == '\r')
                    {
                        a[end++] = '\n';
                    }
                    _terminatorLen = end - beforeTerminate;
                }
                _bufferUpdatedTo = end;

                bool okToExit = !(end > start && a[end - 1] == '\r');
                if (ld > 1)
                {
                    // Each test only when the buffer holds enough characters for it (a whole file
                    // shorter than the delimiter).
                    for (int k = 1; k <= ld - 1; k++)
                    {
                        if (k <= end && EndsWithDelimiterStart(a, end, k))
                        {
                            okToExit = false;
                            break;
                        }
                    }
                    if (end >= ld && EndsWithDelimiterStart(a, end, ld)) okToExit = true;
                }
                if (okToExit) break;
            }
            // vbCrLf & QuoteChar & Delimiter, just beyond the text (room was made above)
            char[] b = _streamBuf.Chars;
            int q = _bufferUpdatedTo;
            b[q++] = '\r';
            b[q++] = '\n';
            foreach (char c in _quoteChar) b[q++] = c;
            foreach (char c in _delimiter) b[q++] = c;
        }

        // Whether the k characters before position end (0-based, exclusive) are the first k of
        // the delimiter.
        private bool EndsWithDelimiterStart(char[] a, int end, int k)
        {
            for (int m = 0; m < k; m++)
            {
                if (a[end - k + m] != _delimiter[m]) return false;
            }
            return true;
        }

        // Port of ParseTextFile: each line of the text as one element of a (1 To n, 1 To 1)
        // String array. contents is the text, or null to read from stream.
        internal static string[,] ParseTextFile(string contents, TextSource stream, int skipToLine,
            int numLinesToReturn, CallContext context)
        {
            var p = new Parser("", "", "", false);
            return p.ParseLines(contents, stream, skipToLine, numLinesToReturn, context);
        }

        private string[,] ParseLines(string contents, TextSource stream, int skipToLine, int numLinesToReturn, CallContext context)
        {
            if (contents != null)
            {
                _buffer = TextBuf.FromString(contents);
            }
            else
            {
                _stream = stream;
                if (stream.EmptyFile) throw new CsvException("File is empty");
                if (numLinesToReturn == 0)
                {
                    int unused;
                    _buffer = stream.ReadAllTerminated(out unused);
                }
                else
                {
                    _streaming = true;
                    _streamBuf = new StreamBuf();
                    _buffer = _streamBuf;
                    GetMoreFromStream();
                }
            }

            string[] searchFor = _streaming ? new[] { null, "\n", "\r" } : null;
            if (!_streaming) _bufferUpdatedTo = _buffer.Length;

            int ub = 8;
            int[] starts = new int[ub + 1];
            int[] lengths = new int[ub + 1];
            int numLinesFound = 0;
            int i = 0, j = 1;
            int posLF = 0, posCR = 0;
            bool foundCR;
            starts[1] = i + 1;
            bool haveReachedSkipToLine = skipToLine == 1;

            while (true)
            {
                if (!_streaming)
                {
                    if (posLF <= i) { posLF = _buffer.InStr(i + 1, "\n"); if (posLF == 0) posLF = _bufferUpdatedTo + 1; }
                    if (posCR <= i) { posCR = _buffer.InStr(i + 1, "\r"); if (posCR == 0) posCR = _bufferUpdatedTo + 1; }
                    if (posCR < posLF) { foundCR = true; i = posCR; }
                    else { foundCR = false; i = posLF; }
                }
                else
                {
                    int which = 0;
                    i = SearchInBuffer(searchFor, i + 1, ref which);
                    foundCR = which == 2;
                }

                if (i >= _bufferUpdatedTo + 1) break;

                if (j + 1 > ub)
                {
                    ub *= 2;
                    Array.Resize(ref starts, ub + 1);
                    Array.Resize(ref lengths, ub + 1);
                }

                lengths[j] = i - starts[j];
                if (foundCR && _buffer.MidEquals(i + 1, "\n")) i++;
                starts[j + 1] = i + 1;
                j++;
                numLinesFound++;
                if (!haveReachedSkipToLine)
                {
                    if (numLinesFound == skipToLine - 1)
                    {
                        haveReachedSkipToLine = true;
                        int tmp = starts[j];
                        ub = 8;
                        starts = new int[ub + 1]; lengths = new int[ub + 1];
                        j = 1; numLinesFound = 0;
                        starts[1] = tmp;
                    }
                }
                else if (numLinesToReturn > 0 && numLinesFound == numLinesToReturn)
                {
                    break;
                }
            }

            // Once SkipToLine is reached, numLinesFound counts only the lines from there on.
            int numLinesInFile = haveReachedSkipToLine ? skipToLine - 1 + numLinesFound : numLinesFound;
            if (skipToLine > numLinesInFile)
            {
                if (numLinesToReturn == 0)
                {
                    throw new CsvException("SkipToLine (" + skipToLine + ") exceeds the number of lines in the file (" +
                        numLinesInFile + ")");
                }
                numLinesFound = 0;
            }
            if (numLinesToReturn == 0) numLinesToReturn = numLinesFound;
            context.CheckResultSize(numLinesToReturn, 1);

            var result = (string[,])Array.CreateInstance(typeof(string), new[] { numLinesToReturn, 1 }, new[] { 1, 1 });
            // VBA's String array starts as null strings.
            for (int k = 1; k <= numLinesToReturn; k++) result[k, 1] = "";
            int maxLen = context.MaxStringLength;
            for (int k = 1; k <= Math.Min(numLinesToReturn, numLinesFound); k++)
            {
                if (context.FromWorksheet && lengths[k] > maxLen)
                {
                    string err = "Line " + Vba.FormatThousands(k) + " of the file is of length " + Vba.FormatThousands(lengths[k]);
                    err += maxLen >= 32767
                        ? ". Excel cells cannot contain strings longer than " + Vba.FormatThousands(maxLen)
                        : ". An array containing a string longer than " + Vba.FormatThousands(maxLen) + " cannot be returned from VBA to an Excel worksheet";
                    throw new CsvException(err);
                }
                result[k, 1] = _buffer.Mid(starts[k], lengths[k]);
            }
            return result;
        }
    }
}
