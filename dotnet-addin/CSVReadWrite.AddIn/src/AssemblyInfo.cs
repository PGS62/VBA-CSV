using System.Reflection;
using System.Runtime.InteropServices;

[assembly: AssemblyTitle("CSVReadWrite.AddIn")]
[assembly: ComVisible(false)]
// The core stays internal; the test harness calls it directly.
[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("CSVReadWrite.AddIn.TestHarness")]
// Also the type library's GUID (installer\Install.ps1 registers it under this GUID).
[assembly: Guid("d85ebf58-dede-433e-ad43-c40752fce507")]

// The product version, shown by Settings > Apps and written to version.txt by the installer.
[assembly: AssemblyInformationalVersion("0.34-DEV")]
