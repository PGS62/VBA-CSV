# New-TimeSeriesCsv.ps1
# Writes the test files for the documentation's Performance page: time-series CSV files whose
# first column, "Date", holds consecutive days from 2000-01-01 (as yyyy-mm-dd), and whose other
# columns, "Col_1" to "Col_<Cols>", hold random numbers between 0 and 1, each written with the
# fewest digits that read back as the same number (about 17 significant digits). Lines end in
# CRLF; the file is UTF-8 without a byte order mark (it is pure ASCII).
#
# The random numbers come from .NET's System.Random with a fixed seed, so the same arguments
# always give the same file.
#
#   New-TimeSeriesCsv.ps1 -Rows 100000 -Cols 10 -Path C:\Temp\ts_100000x10.csv

param(
    [Parameter(Mandatory)][int]$Rows,
    [Parameter(Mandatory)][int]$Cols,
    [Parameter(Mandatory)][string]$Path,
    [int]$Seed = 1
)
$ErrorActionPreference = 'Stop'

if (-not ('TimeSeriesCsv' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Globalization;
using System.IO;
using System.Text;

public static class TimeSeriesCsv
{
    public static void Write(int rows, int cols, string path, int seed)
    {
        var random = new Random(seed);
        var inv = CultureInfo.InvariantCulture;
        var firstDate = new DateTime(2000, 1, 1);
        using (var w = new StreamWriter(path, false, new UTF8Encoding(false), 1 << 20))
        {
            w.NewLine = "\r\n";
            var header = new StringBuilder("Date");
            for (int c = 1; c <= cols; c++) header.Append(",Col_").Append(c);
            w.WriteLine(header.ToString());
            for (int r = 0; r < rows; r++)
            {
                w.Write(firstDate.AddDays(r).ToString("yyyy-MM-dd", inv));
                for (int c = 0; c < cols; c++)
                {
                    w.Write(',');
                    w.Write(random.NextDouble().ToString("R", inv));
                }
                w.WriteLine();
            }
        }
    }
}
'@
}

$full = [IO.Path]::GetFullPath($Path)
[TimeSeriesCsv]::Write($Rows, $Cols, $full, $Seed)
Get-Item $full
