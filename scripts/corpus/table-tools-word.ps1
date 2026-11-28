# What Word 16 reads of the first table of each .docx in -In (36.6): its style, Table Style
# Options, alignment, preferred width, the first row's height and rule, the first cell's top
# border and text orientation, and how many tables and rows the document has. Windows with
# desktop Word; documents opened read-only with macros off, closed without saving.
#
#   powershell -ExecutionPolicy Bypass -File scripts/corpus/table-tools-word.ps1 -In <dir> -Out <file.json>

param([Parameter(Mandatory = $true)][string]$In, [Parameter(Mandatory = $true)][string]$Out)

$ErrorActionPreference = "Stop"
$In = [string](Resolve-Path $In)
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3   # msoAutomationSecurityForceDisable
$results = [ordered]@{}
try {
  foreach ($file in Get-ChildItem $In -Filter *.docx | Sort-Object Name) {
    $entry = [ordered]@{ opened = $false }
    try {
      $doc = $word.Documents.Open([string]$file.FullName, $false, $true, $false)
      $entry.opened = $true
      $entry.tables = $doc.Tables.Count
      if ($doc.Tables.Count -gt 0) {
        $table = $doc.Tables.Item(1)
        $entry.rows = $table.Rows.Count
        $entry.style = [string]$table.Style.NameLocal
        $entry.headerRow = [bool]$table.ApplyStyleHeadingRows
        $entry.totalRow = [bool]$table.ApplyStyleLastRow
        $entry.firstColumn = [bool]$table.ApplyStyleFirstColumn
        $entry.bandedColumns = [bool]$table.ApplyStyleColumnBands
        $entry.alignment = [int]$table.Rows.Alignment
        $entry.preferredWidthType = [int]$table.PreferredWidthType
        $entry.preferredWidth = [double]$table.PreferredWidth
        # The first cell's (Word refuses a row of a table with vertically merged cells).
        $cell = $table.Range.Cells.Item(1)
        $entry.heightRule = [int]$cell.HeightRule
        $entry.height = [double]$cell.Height
        $entry.cellWidthType = [int]$cell.PreferredWidthType
        $top = $cell.Borders.Item(-1)          # wdBorderTop
        $entry.topLine = [int]$top.LineStyle
        $entry.topColor = [int]$top.Color
        $entry.orientation = [int]$cell.Range.Orientation
      }
      $doc.Close(0)
    } catch {
      $entry.error = [string]$_.Exception.Message
    }
    $results[$file.Name] = $entry
  }
} finally {
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
$json = $results | ConvertTo-Json -Depth 4
[System.IO.File]::WriteAllText($Out, $json, (New-Object System.Text.UTF8Encoding($false)))
