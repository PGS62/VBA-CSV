using System.Runtime.InteropServices;

namespace CSVReadWrite.AddIn
{
    // The COM class VBA uses (the second entry point; WorksheetFunctions.cs is the first).
    // Late-bound:  Set csv = CreateObject("CSVReadWrite.ComServer")
    // Early-bound: Tools > References > CSVReadWrite, then Dim csv As New CSVReadWrite.ComServer
    //
    // Each method behaves as its worksheet namesake and runs the same core code. Like
    // modCSVReadWrite.bas (m_ErrorStyle = es_ReturnString), errors are returned as strings
    // "#<FunctionName>: <description>!", not raised. Arrays are returned 1-based.
    //
    // Once anyone compiles against this interface it is frozen: add methods only at the end
    // and never change an existing signature (add a new method instead). Update-Dist.ps1
    // regenerates the type library from it.
    [ComVisible(true)]
    [Guid("cc09a941-b3cc-453c-a5b0-80d18d38d346")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICSVReadWriteComServer
    {
        // TEMPORARY (Phase 1): see Core\SmokeTest.cs.
        object CSVReadWriteSmokeTest([Optional] object Data);
    }

    [ComVisible(true)]
    [Guid("ec7e0c5e-5b80-472e-b6f9-5ae6df450855")]
    [ProgId("CSVReadWrite.ComServer")]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(ICSVReadWriteComServer))]
    public class ComServer : ICSVReadWriteComServer
    {
        public object CSVReadWriteSmokeTest(object Data)
        {
            return ForVba(Core.SmokeTest.Run(FromVba(Data), "COM"));
        }

        // An omitted optional argument arrives as System.Reflection.Missing when called
        // late-bound, but early-bound as the VT_ERROR DISP_E_PARAMNOTFOUND, which .NET boxes as
        // an Int32 (a CVErr from VBA arrives the same way, as 0x800A0000 | code).
        private const int DISP_E_PARAMNOTFOUND = unchecked((int)0x80020004);

        internal static bool IsOmitted(object arg)
        {
            return arg == null || arg is System.Reflection.Missing
                || (arg is int && (int)arg == DISP_E_PARAMNOTFOUND);
        }

        // VBA values to the core's plain .NET values: omitted to null, a Range to its Value2.
        // Arrays are passed on with their own bounds (VBA's are usually 1-based).
        internal static object FromVba(object value)
        {
            if (IsOmitted(value)) return null;
            return RangeToValue(value);
        }

        // A Range arrives as a COM object; use its Value2. Other COM objects (with no Value2
        // property) are returned unchanged.
        private static object RangeToValue(object value)
        {
            if (!value.GetType().IsCOMObject) return value;
            try
            {
                return value.GetType().InvokeMember("Value2", System.Reflection.BindingFlags.GetProperty, null, value, null);
            }
            catch (COMException)
            {
                return value;
            }
            catch (System.MissingMethodException)
            {
                return value;
            }
        }

        // The core's zero-based arrays rebased to 1-based, as modCSVReadWrite.bas returns them
        // (m_LBound = 1), so existing loops keep working.
        internal static object ForVba(object value)
        {
            var arr = value as System.Array;
            if (arr == null) return value;
            int rank = arr.Rank;
            var lengths = new int[rank];
            var lowerBounds = new int[rank];
            for (int d = 0; d < rank; d++)
            {
                if (arr.GetLowerBound(d) != 0) return value;
                lengths[d] = arr.GetLength(d);
                lowerBounds[d] = 1;
            }
            System.Array rebased = System.Array.CreateInstance(arr.GetType().GetElementType(), lengths, lowerBounds);
            // The same linear order for both, so element (i, j) lands at (i+1, j+1).
            System.Array.Copy(arr, rebased, arr.Length);
            return rebased;
        }
    }
}
