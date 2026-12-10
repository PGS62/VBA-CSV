namespace CSVReadWrite.AddIn.Core
{
    // TEMPORARY (Phase 1 of the port): proves the toolchain end to end - one function in the
    // Excel-DNA-free core, called from a worksheet and from VBA (late- and early-bound). It
    // returns a 2-D array, so the COM path's 1-based rebase is exercised, and returns an error
    // string when Data is "error", so the error format is too. Remove before release.
    internal static class SmokeTest
    {
        internal const string FunctionName = "CSVReadWriteSmokeTest";

        // Data has already been converted to plain .NET values by the caller's wrapper:
        // null for omitted or empty, a 2-D array for a range or array.
        internal static object Run(object data, string caller)
        {
            try
            {
                if (data is string && (string)data == "error")
                {
                    throw new CsvException("Data was \"error\", so this returns an error string");
                }
                var result = new object[4, 2];
                result[0, 0] = "Version";
                result[0, 1] = Version.Product;
                result[1, 0] = "Caller";
                result[1, 1] = caller;
                result[2, 0] = "DataType";
                result[2, 1] = data == null ? "(none)" : data.GetType().FullName;
                result[3, 0] = "DataShape";
                result[3, 1] = Shape(data);
                return result;
            }
            catch (CsvException ex)
            {
                return Errors.ErrorText(FunctionName, ex.Message);
            }
        }

        private static string Shape(object data)
        {
            var arr = data as System.Array;
            if (arr == null) return "scalar";
            var parts = new string[arr.Rank];
            for (int d = 0; d < arr.Rank; d++)
            {
                parts[d] = arr.GetLowerBound(d) + " To " + arr.GetUpperBound(d);
            }
            return "(" + string.Join(", ", parts) + ")";
        }
    }

    internal static class Version
    {
        internal static readonly string Product =
            ((System.Reflection.AssemblyInformationalVersionAttribute)System.Attribute.GetCustomAttribute(
                typeof(Version).Assembly, typeof(System.Reflection.AssemblyInformationalVersionAttribute))).InformationalVersion;
    }
}
