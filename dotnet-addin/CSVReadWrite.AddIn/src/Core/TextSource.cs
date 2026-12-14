using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace CSVReadWrite.AddIn.Core
{
    // Reads a file as text, as modCSVReadWrite.bas does with an ADODB.Stream whose CharSet is
    // "us-ascii", the Windows ANSI code page's ("ansi" here), "utf-8" or "utf-16". As ADODB does,
    // the utf-8 and utf-16 character sets skip a byte order mark; the others decode every byte.
    internal sealed class TextSource : IDisposable
    {
        private readonly FileStream _file;
        private readonly StreamReader _reader;
        private readonly int _bomLength;
        private readonly string _charSet;

        // A file of zero bytes. (CSVRead reports an empty file before opening it; the VBA's
        // checks of Stream.EOS after LoadFromFile are kept for parity.)
        internal readonly bool EmptyFile;

        internal TextSource(string fileName, string charSet)
        {
            _file = new FileStream(fileName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536);
            EmptyFile = _file.Length == 0;
            Encoding encoding;
            int bomLength = 0;
            byte[] head = new byte[3];
            int n = _file.Read(head, 0, 3);
            switch (charSet)
            {
                case "us-ascii":
                    // ADODB's us-ascii clears the high bit of each byte; .NET's ASCII gives "?".
                    encoding = new SevenBitEncoding();
                    break;
                case "ansi":
                    encoding = Files.AnsiEncoding();
                    break;
                case "utf-8":
                    encoding = new UTF8Encoding(false);
                    if (n >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF) bomLength = 3;
                    break;
                case "utf-16":
                    // Not .NET's UnicodeEncoding, which replaces an unpaired surrogate with
                    // U+FFFD: ADODB passes it through.
                    encoding = new RawUtf16Encoding(false);
                    if (n >= 2 && head[0] == 0xFF && head[1] == 0xFE) bomLength = 2;
                    else if (n >= 2 && head[0] == 0xFE && head[1] == 0xFF)
                    {
                        encoding = new RawUtf16Encoding(true);
                        bomLength = 2;
                    }
                    break;
                default:
                    throw new CsvException("Unrecognised character set '" + charSet + "'");
            }
            _file.Position = bomLength;
            _bomLength = bomLength;
            _charSet = charSet;
            _reader = new StreamReader(_file, encoding, false, 65536);
        }

        // ADODB.Stream.EOS: no more characters to read.
        // Known, accepted (2026-12-14): .NET Framework's Peek also returns -1 when its buffer is
        // empty and its last read from the file was short, so a streamed read (NumRows given) could
        // stop early if a read mid-file were short (possible on a network share, never seen). Judged
        // not worth the fix (EOS when a read returns fewer characters than asked) and its test.
        internal bool EOS
        {
            get { return _reader.Peek() < 0; }
        }

        // ADODB.Stream.ReadText(n): up to n characters.
        internal string ReadText(int n)
        {
            var chars = new char[n];
            int total = 0;
            while (total < n)
            {
                int got = _reader.Read(chars, total, n - total);
                if (got == 0) break;
                total += got;
            }
            return new string(chars, 0, total);
        }

        // ReadText(n), into a from position offset (0-based): the number of characters read.
        internal int ReadInto(char[] a, int offset, int n)
        {
            int total = 0;
            while (total < n)
            {
                int got = _reader.Read(a, offset + total, n - total);
                if (got == 0) break;
                total += got;
            }
            return total;
        }

        // Everything not yet read, straight into one array with room for the line ending VBA
        // appends (added here, see TextBuf.Terminate): no intermediate string, and no copy to
        // append the line ending. origLength is the length before that line ending.
        internal TextBuf ReadAllTerminated(out int origLength)
        {
            // The number of characters, or (for UTF-8) an upper bound
            long remaining = _file.Length - _bomLength;
            long estimate = _charSet == "utf-16" ? remaining / 2 : remaining;
            char[] a;
            try
            {
                a = new char[Math.Max(16, estimate + 2)];
            }
            catch (OutOfMemoryException) when (estimate > TooLargeThreshold)
            {
                throw FileTooLarge(estimate);
            }
            int n = 0;
            while (true)
            {
                // Full (as it always is at the end of a file in a single-byte encoding): enlarge
                // only if there is more to read. (Enlarging needlessly doubled the memory used,
                // and failed for files over half the largest possible array.)
                if (a.Length - 2 - n <= 0)
                {
                    if (_reader.Peek() < 0) break;
                    try
                    {
                        Array.Resize(ref a, a.Length * 2);
                    }
                    catch (OutOfMemoryException) when ((long)a.Length * 2 > TooLargeThreshold)
                    {
                        throw FileTooLarge(estimate);
                    }
                }
                int got = _reader.Read(a, n, a.Length - 2 - n);
                if (got == 0) break;
                n += got;
            }
            origLength = n;
            return new TextBuf(a, TextBuf.Terminate(a, n));
        }

        // .NET Framework's largest array is 2 GB (Excel can't be configured otherwise from an
        // add-in), so the text of a file read whole is at most about 1,073 million characters
        // (1,073,741,795 measured). An out-of-memory failure for a text of more than this many
        // characters is reported as the file being too large, not as memory being short.
        private const long TooLargeThreshold = 1000000000;

        private static CsvException FileTooLarge(long numChars)
        {
            return new CsvException("The file is too large to read: it has up to " + Vba.FormatThousands(numChars) +
                " characters, but at most about 1,073,000,000 can be read (a file of about 1 GB in ANSI or UTF-8, 2 GB in UTF-16)." +
                " Use NumRows to read the start of the file");
        }

        public void Dispose()
        {
            _reader.Dispose();
            _file.Dispose();
        }
    }

    // ADODB.Stream's "us-ascii": each byte with its high bit cleared. (Decoding only.)
    internal sealed class SevenBitEncoding : Encoding
    {
        public override int GetByteCount(char[] chars, int index, int count) { return count; }

        public override int GetBytes(char[] chars, int charIndex, int charCount, byte[] bytes, int byteIndex)
        {
            for (int k = 0; k < charCount; k++) bytes[byteIndex + k] = (byte)(chars[charIndex + k] & 0x7F);
            return charCount;
        }

        public override int GetCharCount(byte[] bytes, int index, int count) { return count; }

        public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex)
        {
            for (int k = 0; k < byteCount; k++) chars[charIndex + k] = (char)(bytes[byteIndex + k] & 0x7F);
            return byteCount;
        }

        public override int GetMaxByteCount(int charCount) { return charCount; }
        public override int GetMaxCharCount(int byteCount) { return byteCount; }
    }

    // UTF-16 that turns each pair of bytes into a char with no validation, so an unpaired
    // surrogate passes through as ADODB.Stream's "utf-16" passes it. (Decoding only.)
    internal sealed class RawUtf16Encoding : Encoding
    {
        private readonly bool _bigEndian;

        internal RawUtf16Encoding(bool bigEndian)
        {
            _bigEndian = bigEndian;
        }

        public override int GetByteCount(char[] chars, int index, int count) { return 2 * count; }

        public override int GetBytes(char[] chars, int charIndex, int charCount, byte[] bytes, int byteIndex)
        {
            throw new NotSupportedException();
        }

        public override int GetCharCount(byte[] bytes, int index, int count) { return count / 2; }

        public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex)
        {
            return Decode(bytes, byteIndex, byteCount / 2 * 2, chars, charIndex, _bigEndian);
        }

        public override int GetMaxByteCount(int charCount) { return 2 * charCount; }
        public override int GetMaxCharCount(int byteCount) { return byteCount / 2 + 1; }

        public override Decoder GetDecoder()
        {
            return new PairDecoder(_bigEndian);
        }

        private static int Decode(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex, bool bigEndian)
        {
            int n = byteCount / 2;
            for (int k = 0; k < n; k++)
            {
                byte b0 = bytes[byteIndex + 2 * k], b1 = bytes[byteIndex + 2 * k + 1];
                chars[charIndex + k] = bigEndian ? (char)((b0 << 8) | b1) : (char)((b1 << 8) | b0);
            }
            return n;
        }

        // Keeps a byte left over at the end of one buffer for the start of the next. (An odd
        // byte at the end of the file is dropped.)
        private sealed class PairDecoder : Decoder
        {
            private readonly bool _bigEndian;
            private bool _hasPending;
            private byte _pending;

            internal PairDecoder(bool bigEndian)
            {
                _bigEndian = bigEndian;
            }

            public override int GetCharCount(byte[] bytes, int index, int count)
            {
                return (count + (_hasPending ? 1 : 0)) / 2;
            }

            public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex)
            {
                int written = 0;
                if (_hasPending && byteCount > 0)
                {
                    byte b0 = _pending, b1 = bytes[byteIndex];
                    chars[charIndex] = _bigEndian ? (char)((b0 << 8) | b1) : (char)((b1 << 8) | b0);
                    written = 1;
                    _hasPending = false;
                    byteIndex++;
                    byteCount--;
                }
                int even = byteCount / 2 * 2;
                written += Decode(bytes, byteIndex, even, chars, charIndex + written, _bigEndian);
                if (byteCount > even)
                {
                    _pending = bytes[byteIndex + even];
                    _hasPending = true;
                }
                return written;
            }
        }
    }

    internal enum SourceType
    {
        File = 0,
        URL = 1,
        String = 2,
    }

    internal static class Files
    {
        // Port of InferSourceType: whether FileName is a file, a URL or CSV text.
        internal static SourceType InferSourceType(string fileName)
        {
            if (fileName.IndexOf('\n') >= 0) return SourceType.String;
            if (fileName.IndexOf('\r') >= 0) return SourceType.String;
            if (Vba.Mid(fileName, 2, 2) == ":\\") return SourceType.File;
            if (Vba.Left(fileName, 2) == "\\\\") return SourceType.File;
            // A URL's scheme is case-insensitive
            if (fileName.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) return SourceType.URL;
            if (fileName.StartsWith("http://", StringComparison.OrdinalIgnoreCase)) return SourceType.URL;
            // Neither a file with a path, a URL nor CSV text: a file in the current directory?
            if (fileName.Length < 1000 && FileExists(fileName)) return SourceType.File;
            return SourceType.String;
        }

        internal static bool FileExists(string fileName)
        {
            try
            {
                return File.Exists(fileName);
            }
            catch (Exception)
            {
                return false;
            }
        }

        // Port of GetFileSize.
        internal static long GetFileSize(string filePath)
        {
            long size;
            try
            {
                var info = new FileInfo(filePath);
                size = info.Length;
            }
            catch (Exception)
            {
                throw new CsvException("Could not find file '" + filePath + "'");
            }
            if (size >= 2147483648L)
            {
                throw new CsvException("File is too large. It is " + Vba.FormatThousands(size) +
                    " bytes, which exceeds the maximum allowed size of " + Vba.FormatThousands(2147483647L));
            }
            return size;
        }

        // Port of DetectEncoding: from the byte order mark, else ANSI.
        internal static string DetectEncoding(string filePath)
        {
            var head = new byte[3];
            int n;
            using (var f = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                n = f.Read(head, 0, 3);
            }
            if (n < 2) return "ANSI";
            if (head[0] == 255 && head[1] == 254) return "UTF-16";
            if (head[0] == 254 && head[1] == 255) return "UTF-16";
            if (n < 3) return "ANSI";
            if (head[0] == 239 && head[1] == 187 && head[2] == 191) return "UTF-8";
            return "ANSI";
        }

        // Port of ParseEncoding: standardises Encoding (detecting it if omitted) and returns
        // the matching character set.
        internal static string ParseEncoding(string fileName, ref object encoding)
        {
            const string errEncoding = "Encoding argument can usually be omitted, but otherwise Encoding must be " +
                "either \"ASCII\", \"ANSI\", \"UTF-8\", \"UTF-16\", \"UTF-8NOBOM\" or \"UTF-16NOBOM\"";
            if (encoding == null) encoding = DetectEncoding(fileName);
            string s = encoding as string;
            if (s == null) throw new CsvException(errEncoding);
            switch (s.Replace("-", "").Replace(" ", "").ToUpperInvariant())
            {
                case "ASCII":
                    encoding = "ASCII";
                    return "us-ascii";
                case "ANSI":
                    // The Windows ANSI code page, as CSVWrite writes it (and as Notepad and Excel's
                    // CSV export mean by ANSI): Windows-1252 on Western-locale PCs.
                    encoding = "ANSI";
                    return "ansi";
                case "UTF8":
                case "UTF8NOBOM":
                    encoding = "UTF-8";
                    return "utf-8";
                case "UTF16":
                case "UTF16NOBOM":
                    encoding = "UTF-16";
                    return "utf-16";
                default:
                    throw new CsvException(errEncoding);
            }
        }

        // Port of EstimateNumChars: only sizes buffers (a negative estimate, for a UTF-8 file of
        // fewer than 3 bytes, is treated as no estimate).
        internal static int EstimateNumChars(long fileSize, string encoding)
        {
            switch (encoding)
            {
                case "UTF-16": return Vba.CLng((fileSize - 2) / 2.0);
                case "UTF-8": return (int)(fileSize - 3);
                default: return (int)fileSize;
            }
        }

        [DllImport("urlmon.dll", CharSet = CharSet.Unicode, EntryPoint = "URLDownloadToFileW")]
        private static extern int URLDownloadToFile(IntPtr pCaller, string szURL, string szFileName, int dwReserved, IntPtr lpfnCB);

        // Port of Download: fetches URLAddress to FileName with the same Windows API the VBA uses.
        internal static string Download(string urlAddress, string fileName)
        {
            string folder = Path.GetDirectoryName(fileName);
            Directory.CreateDirectory(folder);
            if (File.Exists(fileName))
            {
                try
                {
                    File.Delete(fileName);
                }
                catch (Exception)
                {
                    throw new CsvException("Cannot download from URL '" + urlAddress + "' because target file '" + fileName +
                        "' already exists and cannot be deleted. Is the target file open in a program such as Excel?");
                }
            }
            int res = URLDownloadToFile(IntPtr.Zero, urlAddress, fileName, 0, IntPtr.Zero);
            if (res != 0)
            {
                throw new CsvException("Windows API function URLDownloadToFile returned error code " + res +
                    " with description '" + ParseDownloadError(res) + "'");
            }
            if (!File.Exists(fileName))
            {
                throw new CsvException("Windows API function URLDownloadToFile did not report an error, " +
                    "but appears to have not successfuly downloaded a file from " + urlAddress + " to " + fileName);
            }
            return fileName;
        }

        private static string ParseDownloadError(int errNum)
        {
            switch (unchecked((uint)errNum))
            {
                case 0x80004004: return "Aborted";
                case 0x800C0001: return "Destination File Exists";
                case 0x800C0002: return "Invalid Url";
                case 0x800C0003: return "No Session";
                case 0x800C0004: return "Cannot Connect";
                case 0x800C0005: return "Resource Not Found";
                case 0x800C0006: return "Object Not Found";
                case 0x800C0007: return "Data Not Available";
                case 0x800C0008: return "Download Failure";
                case 0x800C0009: return "Authentication Required";
                case 0x800C000A: return "No Valid Media";
                case 0x800C000B: return "Connection Timeout";
                case 0x800C000C: return "Invalid Request";
                case 0x800C000D: return "Unknown Protocol";
                case 0x800C000E: return "Security Problem";
                case 0x800C000F: return "Cannot Load Data";
                case 0x800C0010: return "Cannot Instantiate Object";
                case 0x800C0014: return "Redirect Failed";
                case 0x800C0015: return "Redirect To Dir";
                case 0x800C0016: return "Cannot Lock Request";
                default: return "Unknown";
            }
        }

        // The Windows ANSI code page (Encoding.Default is that on .NET Framework), for CSVRead and
        // CSVWrite's Encoding "ANSI". The test harness can set _ansiCodePage to fake another.
        internal static int _ansiCodePage;
        internal static int AnsiCodePage()
        {
            return _ansiCodePage != 0 ? _ansiCodePage : Encoding.Default.CodePage;
        }
        internal static Encoding AnsiEncoding()
        {
            return Encoding.GetEncoding(AnsiCodePage());
        }

        // The system's decimal separator, read from the registry as modCSVReadWrite.bas does.
        // Internal so that the test harness can set it.
        internal static string _sysDecimalSeparator;
        internal static string SystemDecimalSeparator()
        {
            if (_sysDecimalSeparator == null)
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Control Panel\International"))
                {
                    _sysDecimalSeparator = key == null ? "." : Convert.ToString(key.GetValue("sDecimal", "."));
                }
            }
            return _sysDecimalSeparator;
        }
    }
}
