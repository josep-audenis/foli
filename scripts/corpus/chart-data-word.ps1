# A chart's data as Word has it (Phase 45, ADR-0025): opens each *-data.docx of -In in Microsoft
# Word through COM and writes <name>.charts.json to -Out: whether Word opened it, and for each
# chart of the main text (in-line ones, then floating ones) its title and series (name, values,
# categories) as Word draws them, then as Edit Data reads them again from the embedded workbook
# (`ChartData.Activate`), with the workbook's sheet cells (its used range).
#
#   powershell -ExecutionPolicy Bypass -File scripts/corpus/chart-data-word.ps1 -In <dir>/foli -Out <dir>/word
#
# Documents (Foli's exports: no macros) are opened read-only and closed without saving; Word quits
# (`Quit()` with no arguments, or a hidden WINWORD stays).

param(
  [Parameter(Mandatory = $true)][string]$In,
  [Parameter(Mandatory = $true)][string]$Out
)

$ErrorActionPreference = "Stop"
$In = [string](Resolve-Path $In)
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = [string](Resolve-Path $Out)
$utf8 = New-Object System.Text.UTF8Encoding($false)

# A value as text, numbers in the invariant culture (Word answers in the computer's: 2,5).
function Text($v) {
  if ($null -eq $v) { return $null }
  if ($v -is [double] -or $v -is [int]) { return $v.ToString([Globalization.CultureInfo]::InvariantCulture) }
  return [string]$v
}

function Values($list) {
  $out = @()
  if ($null -eq $list) { return ,$out }
  foreach ($v in $list) { $out += , (Text $v) }
  return ,$out
}

function ChartOf($chart) {
  $series = @()
  # By index: enumerating the collection gives series whose properties are empty.
  for ($i = 1; $i -le $chart.SeriesCollection().Count; $i++) {
    $s = $chart.SeriesCollection($i)
    $series += [ordered]@{ name = [string]$s.Name; values = (Values $s.Values); categories = (Values $s.XValues) }
  }
  return [ordered]@{
    title = $(if ($chart.HasTitle) { [string]$chart.ChartTitle.Text } else { $null })
    series = $series
  }
}

$word = New-Object -ComObject Word.Application
$failed = 0
try {
  # Not ForceDisable: with it, Edit Data's workbook never opens (Excel waits on it). Foli's own
  # exports only: they hold no macros.
  $word.Visible = $false
  $word.DisplayAlerts = 0
  foreach ($file in @(Get-ChildItem -Path $In -Filter *-data.docx -File | Sort-Object Name)) {
    $result = [ordered]@{ document = $file.Name; word = [string]$word.Build; opened = $false; error = $null; charts = @() }
    $doc = $null
    try {
      $doc = $word.Documents.Open([string]$file.FullName, $false, $true, $false, "foli-no-password")
      $result.opened = $true
      $holders = @()
      foreach ($s in $doc.InlineShapes) { if ($s.HasChart) { $holders += $s } }
      foreach ($s in $doc.Shapes) { if ($s.HasChart) { $holders += $s } }
      $charts = @()
      foreach ($holder in $holders) {
        $chart = $holder.Chart
        Write-Host "  chart $($charts.Count + 1)" 
        $drawn = ChartOf $chart
        Write-Host "    drawn read" 
        $cells = @()
        $edit = $null
        try {
          # The small data window: Activate (the whole workbook in Excel) stops answering in a hidden Word.
          $chart.ChartData.ActivateChartDataWindow()
          $book = $chart.ChartData.Workbook
          $book.Application.Visible = $false
          $sheet = $book.Worksheets.Item(1)
          $used = $sheet.UsedRange
          for ($r = 1; $r -le $used.Rows.Count; $r++) {
            $row = @()
            for ($c = 1; $c -le $used.Columns.Count; $c++) {
              $v = $used.Cells.Item($r, $c).Value2
              $row += , (Text $v)
            }
            $cells += , $row
          }
          $edit = ChartOf $chart
          $book.Close()
        } catch {
          $edit = [ordered]@{ error = $_.Exception.Message }
        }
        $charts += [ordered]@{ drawn = $drawn; editData = $edit; cells = $cells }
      }
      $result.charts = $charts
    } catch {
      $result.error = $_.Exception.Message
    } finally {
      if ($doc) { try { $doc.Close(0) } catch {} }
    }
    if ($result.opened -and $result.error) { $failed++ }
    $json = ($result | ConvertTo-Json -Depth 8) -replace "`r`n", "`n"
    [System.IO.File]::WriteAllText([string](Join-Path $Out ($file.BaseName + ".charts.json")), $json + "`n", $utf8)
    Write-Output "$($file.Name): $(if ($result.opened) { "opened, $($result.charts.Count) charts" } else { "NOT opened: $($result.error)" })"
  }
}
finally {
  try {
    if ($word.Documents.Count -eq 0) { $word.Quit() }
    else { $word.Visible = $true; Write-Warning "Word left open: it holds documents this script did not open" }
  } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
if ($failed -gt 0) { exit 1 }
