using ExcelDna.Integration;
using ExcelDna.IntelliSense;

namespace CSVReadWrite.AddIn
{
    // Embeds the IntelliSense display server in this add-in's own .xll, so the formula bar
    // shows the functions' descriptions without a separately installed IntelliSense add-in.
    // Only one display server is active per Excel instance (the newest version wins).
    public class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            IntelliSenseServer.Install();
        }

        public void AutoClose()
        {
            IntelliSenseServer.Uninstall();
        }
    }
}
