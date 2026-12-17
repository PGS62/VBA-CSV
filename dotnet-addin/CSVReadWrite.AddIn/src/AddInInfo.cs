using System;
using System.Reflection;

namespace CSVReadWrite.AddIn
{
    // The line that says which version this is: what CSVRead() and CSVWrite() return in a
    // worksheet formula when called with no arguments, and what ComServer.Version returns.
    // modCSVReadWrite.bas returns the same line, with "(VBA module)".
    internal static class AddInInfo
    {
        // The documentation site; /stable/ is the latest release's documentation.
        internal const string DocumentationUrl = "https://pgs62.github.io/VBA-CSV/stable/";

        // AssemblyInformationalVersion, in AssemblyInfo.cs.
        internal static readonly string Version = ((AssemblyInformationalVersionAttribute)Attribute.GetCustomAttribute(
            typeof(AddInInfo).Assembly, typeof(AssemblyInformationalVersionAttribute))).InformationalVersion;

        internal static readonly string VersionLine =
            "CSVReadWrite " + Version + " (C# add-in). Documentation: " + DocumentationUrl;
    }
}
