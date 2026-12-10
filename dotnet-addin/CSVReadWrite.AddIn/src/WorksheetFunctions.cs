using ExcelDna.Integration;

namespace CSVReadWrite.AddIn
{
    // The worksheet functions (the XLL entry point). Each converts Excel-DNA's argument types to
    // plain .NET values, calls the core (which has no Excel-DNA types, because the COM server
    // runs in a separate copy of this assembly where ExcelDna.Integration may not load), and
    // converts the result back.
    //
    // IsThreadSafe = false throughout: VBA UDFs were always single-threaded, and a thread-safe
    // function must not touch Excel's object model or shared state.
    public static class WorksheetFunctions
    {
        // The Function Wizard evaluates a function on every keystroke; CSVRead would reread
        // its file each time.
        private const string FunctionWizardMessage = "#Function Wizard active!";

        // TEMPORARY (Phase 1): see Core\SmokeTest.cs.
        [ExcelFunction(Name = Core.SmokeTest.FunctionName, Description = "Temporary toolchain test for the CSVReadWrite port.", IsHidden = true, IsThreadSafe = false)]
        public static object CSVReadWriteSmokeTest(
            [ExcelArgument(Name = "Data", Description = "Any value, range or array. \"error\" returns an error string.")] object Data)
        {
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            // An error value passed in is returned unchanged, as Excel's own functions do.
            if (Data is ExcelError) return Data;
            return ToExcelDna(Core.SmokeTest.Run(FromExcelDna(Data), "Worksheet"));
        }

        // A blank cell (ExcelEmpty) means the same as an omitted argument (ExcelMissing).
        internal static bool IsOmitted(object arg)
        {
            return arg is ExcelMissing || arg is ExcelEmpty;
        }

        // Excel-DNA types to plain .NET values: omitted arguments and blank cells to null.
        // Excel-DNA passes a range or array as a zero-based object[,], converted in place.
        internal static object FromExcelDna(object value)
        {
            var matrix = value as object[,];
            if (matrix != null)
            {
                int nr = matrix.GetLength(0), nc = matrix.GetLength(1);
                for (int i = 0; i < nr; i++)
                    for (int j = 0; j < nc; j++)
                        if (IsOmitted(matrix[i, j])) matrix[i, j] = null;
                return matrix;
            }
            return IsOmitted(value) ? null : value;
        }

        // Back to Excel-DNA: Excel shows a null as #NUM!, so it becomes an empty cell.
        internal static object ToExcelDna(object value)
        {
            var matrix = value as object[,];
            if (matrix != null)
            {
                int nr = matrix.GetLength(0), nc = matrix.GetLength(1);
                for (int i = 0; i < nr; i++)
                    for (int j = 0; j < nc; j++)
                        if (matrix[i, j] == null) matrix[i, j] = ExcelEmpty.Value;
                return matrix;
            }
            return value ?? ExcelEmpty.Value;
        }
    }
}
