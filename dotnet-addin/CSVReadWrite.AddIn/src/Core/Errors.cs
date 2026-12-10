namespace CSVReadWrite.AddIn.Core
{
    // Errors are returned as strings, not raised, from both worksheet functions and COM
    // methods, as modCSVReadWrite.bas does with m_ErrorStyle = es_ReturnString. The format is
    // that of its ReThrow: "#<FunctionName>: <description>!". Every error string is built here,
    // so the format can't drift between the two paths.
    internal static class Errors
    {
        internal static string ErrorText(string functionName, string description)
        {
            return "#" + functionName + ": " + description + "!";
        }

        // The description of a failure, in VBA's words where VBA would have failed the same way.
        internal static string Describe(System.Exception ex)
        {
            if (ex is CsvException) return ex.Message;
            if (ex is System.IndexOutOfRangeException) return "Subscript out of range";
            if (ex is System.OutOfMemoryException) return "Out of memory";
            return ex.Message;
        }
    }

    // An error to report to the caller. Thrown inside the core; the outermost function
    // catches it and returns ErrorText(its own name, Message).
    internal sealed class CsvException : System.Exception
    {
        internal CsvException(string message) : base(message) { }
    }
}
