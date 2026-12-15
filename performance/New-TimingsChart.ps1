# New-TimingsChart.ps1
# Draws the Performance page's chart from Run-Timings.ps1's results: two panels, seconds against
# rows (10 columns) and seconds against columns (1,000 rows), log scales on both axes, the best
# of the runs for each method and file. Writes an SVG.
#
#   New-TimingsChart.ps1 [-ResultsFile results.csv] [-OutFile ..\images\Performance.svg]

param(
    [string]$ResultsFile = (Join-Path $PSScriptRoot 'results.csv'),
    [string]$OutFile = (Join-Path (Split-Path $PSScriptRoot) 'images\Performance.svg')
)
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture

$results = Import-Csv $ResultsFile | Where-Object { [double]$_.Seconds -ge 0 }
$best = $results | Group-Object Method, Rows, Cols | ForEach-Object {
    [pscustomobject]@{
        Method  = $_.Group[0].Method
        Rows    = [int]$_.Group[0].Rows
        Cols    = [int]$_.Group[0].Cols
        Seconds = ($_.Group | ForEach-Object { [double]$_.Seconds } | Measure-Object -Minimum).Minimum
    }
}

# Fixed series order and colours (reference palette, categorical slots 1-3; dark-theme steps too).
$series = @(
    @{ Method = 'Add-in';    Label = 'CSVRead, add-in'; Var = '--series-1' },
    @{ Method = 'VBA';       Label = 'CSVRead, VBA';    Var = '--series-2' },
    @{ Method = 'IMPORTCSV'; Label = 'IMPORTCSV';       Var = '--series-3' }
)

$panels = @(
    @{ Title = '10 columns, rows varying';  X = 'Rows'; Filter = { $_.Cols -eq 10 };   XLabel = 'Rows' },
    @{ Title = '1,000 rows, columns varying'; X = 'Cols'; Filter = { $_.Rows -eq 1000 }; XLabel = 'Columns' }
)

$W = 820; $H = 380
$panelW = 340; $left = [double[]]@(70, 470); $top = 50; $plotH = 250
$allSec = $best | ForEach-Object { $_.Seconds }
$yMin = [math]::Pow(10, [math]::Floor([math]::Log10(($allSec | Measure-Object -Minimum).Minimum)))
$yMax = [math]::Pow(10, [math]::Ceiling([math]::Log10(($allSec | Measure-Object -Maximum).Maximum)))
function Y([double]$s) { $top + $plotH * (1 - ([math]::Log10($s) - [math]::Log10($yMin)) / ([math]::Log10($yMax) - [math]::Log10($yMin))) }
function F([double]$v) { $v.ToString('0.##', $inv) }
function Secs([double]$s) { if ($s -lt 1) { $s.ToString('0.00', $inv) + ' s' } else { $s.ToString('0.0', $inv) + ' s' } }
function Count([int]$n) { $n.ToString('#,0', $inv) }

$sb = New-Object Text.StringBuilder
[void]$sb.AppendLine(@"
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 $W $H" width="$W" height="$H" role="img" aria-labelledby="perf-title perf-desc" font-family="Segoe UI, Helvetica, Arial, sans-serif" font-size="12">
<title id="perf-title">Time to read a CSV file into a worksheet</title>
<desc id="perf-desc">Best of several runs, in seconds, log scales. The table below the chart gives the same figures.</desc>
<style>
  svg { --surface-1:#ffffff; --text-primary:#191919; --text-secondary:#666666; --grid:#e6e6e6; --axis:#bdbdbd;
        --series-1:#257de0; --series-2:#f47230; --series-3:#00b894; }
  @media (prefers-color-scheme: dark) {
    svg { --surface-1:#191919; --text-primary:#efefef; --text-secondary:#9c9c9c; --grid:#333333; --axis:#555555;
          --series-1:#338ced; --series-2:#e76624; --series-3:#00a888; } }
  .bg { fill: var(--surface-1); }
  .t1 { fill: var(--text-primary); } .t2 { fill: var(--text-secondary); }
  .grid { stroke: var(--grid); stroke-width: 1; } .axis { stroke: var(--axis); stroke-width: 1; }
</style>
<rect class="bg" x="0" y="0" width="$W" height="$H" rx="6"/>
"@)

for ($p = 0; $p -lt 2; $p++) {
    $panel = $panels[$p]
    $pts = $best | Where-Object $panel.Filter
    $xs = $pts | ForEach-Object { [int]$_.($panel.X) } | Sort-Object -Unique
    $xMin = [math]::Log10(($xs | Measure-Object -Minimum).Minimum); $xMax = [math]::Log10(($xs | Measure-Object -Maximum).Maximum)
    $x0 = $left[$p]
    $X = { param($v) $x0 + 10 + ($panelW - 110) * ([math]::Log10($v) - $xMin) / ($xMax - $xMin) }.GetNewClosure()

    [void]$sb.AppendLine("<text class='t1' x='$(F $x0)' y='30' font-size='13' font-weight='600'>$($panel.Title)</text>")
    # y grid and labels (each power of ten)
    for ($e = [math]::Log10($yMin); $e -le [math]::Log10($yMax) + 1e-9; $e++) {
        $v = [math]::Pow(10, $e); $yy = F (Y $v)
        [void]$sb.AppendLine("<line class='grid' x1='$(F $x0)' x2='$(F ($x0 + $panelW - 90))' y1='$yy' y2='$yy'/>")
        $lab = if ($v -lt 1) { $v.ToString('0.###', $inv) } else { $v.ToString('#,0', $inv) }
        [void]$sb.AppendLine("<text class='t2' x='$(F ($x0 - 6))' y='$yy' dy='4' text-anchor='end'>$lab s</text>")
    }
    # x axis and labels
    $yAxis = F ($top + $plotH)
    [void]$sb.AppendLine("<line class='axis' x1='$(F $x0)' x2='$(F ($x0 + $panelW - 90))' y1='$yAxis' y2='$yAxis'/>")
    foreach ($v in $xs) {
        [void]$sb.AppendLine("<text class='t2' x='$(F (& $X $v))' y='$(F ($top + $plotH + 18))' text-anchor='middle'>$(Count $v)</text>")
    }
    [void]$sb.AppendLine("<text class='t2' x='$(F ($x0 + ($panelW - 90) / 2))' y='$(F ($top + $plotH + 38))' text-anchor='middle'>$($panel.XLabel)</text>")

    # lines, markers, end labels
    $ends = @()
    foreach ($s in $series) {
        $sp = $pts | Where-Object Method -eq $s.Method | Sort-Object { [int]$_.($panel.X) }
        if (-not $sp) { continue }
        $coords = ($sp | ForEach-Object { "$(F (& $X ([int]$_.($panel.X)))),$(F (Y $_.Seconds))" }) -join ' '
        [void]$sb.AppendLine("<polyline points='$coords' fill='none' stroke='var($($s.Var))' stroke-width='2' stroke-linejoin='round'/>")
        foreach ($pt in $sp) {
            $cx = F (& $X ([int]$pt.($panel.X))); $cy = F (Y $pt.Seconds)
            [void]$sb.AppendLine("<circle cx='$cx' cy='$cy' r='4' fill='var($($s.Var))' stroke='var(--surface-1)' stroke-width='2'><title>$($s.Label): $(Count ([int]$pt.Rows)) rows x $(Count ([int]$pt.Cols)) columns, $(Secs $pt.Seconds)</title></circle>")
        }
        $lastPt = $sp[-1]
        $ends += [pscustomobject]@{ Label = $s.Label; Var = $s.Var; X = (& $X ([int]$lastPt.($panel.X))) + 8; Y = (Y $lastPt.Seconds) }
    }
    # keep end labels at least 14px apart
    $ends = $ends | Sort-Object Y
    for ($i = 1; $i -lt $ends.Count; $i++) { if ($ends[$i].Y - $ends[$i - 1].Y -lt 14) { $ends[$i].Y = $ends[$i - 1].Y + 14 } }
    foreach ($e in $ends) {
        [void]$sb.AppendLine("<text class='t1' x='$(F $e.X)' y='$(F $e.Y)' dy='4'>$($e.Label)</text>")
    }
}
[void]$sb.AppendLine('</svg>')
[IO.File]::WriteAllText([IO.Path]::GetFullPath($OutFile), $sb.ToString(), (New-Object Text.UTF8Encoding $false))
"Wrote $OutFile"
$best | Sort-Object Rows, Cols, Method | Format-Table -AutoSize | Out-String
