using ExcelDna.Integration;
using ExcelDna.IntelliSense;

namespace CSVReadWrite.AddIn
{
    // Embeds the IntelliSense display server in this add-in's own .xll, so the formula bar
    // shows the functions' descriptions without a separately installed IntelliSense add-in.
    // Its tooltips show the long descriptions written by IntelliSenseFile.
    // Only one display server is active per Excel instance (the newest version wins).
    public class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            // Read once here, not on every call. Excel 2013 (version 15) and earlier can't take an
            // array holding a string longer than 255 characters from a UDF.
            WorksheetFunctions.Context.MaxStringLength = ExcelDnaUtil.ExcelVersion <= 15 ? 255 : 32767;
            // Before Install: IntelliSense reads the file only if it exists when it starts.
            IntelliSenseFile.Write();
            IntelliSenseServer.Install();
        }

        public void AutoClose()
        {
            IntelliSenseServer.Uninstall();
        }
    }
}
