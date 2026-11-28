# Word's table style gallery, from Microsoft Word itself through COM automation (36.2): a new
# document with one table per built-in table style Word lists (each a header row, five body rows
# and a total row, every Table Style Option on), saved as a .docx (its styles.xml then holds
# each style's definition as Word writes it) and as Word's own PDF (the previews' reference).
# Windows with desktop Word only.
#
#   powershell -ExecutionPolicy Bypass -File scripts/corpus/table-styles-word.ps1 -Out <folder>
#
# Writes <Out>/table-styles.docx, <Out>/table-styles.pdf and <Out>/table-styles.json (the
# styles in Word's order: their English name as styles.xml has it, and the table's page).

param([Parameter(Mandatory = $true)][string]$Out)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = [string](Resolve-Path $Out)
$FORMAT_DOCX = 16
$FORMAT_PDF = 17
$STYLE_TABLE = 3          # wdStyleTypeTable
$LANG_EN_US = 1033

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Add()
  $doc.Content.LanguageID = $LANG_EN_US
  # Letter, one-inch margins: Word's own default page.
  $setup = $doc.Sections.Item(1).PageSetup
  $setup.PageWidth = 612; $setup.PageHeight = 792
  $setup.TopMargin = 72; $setup.BottomMargin = 72; $setup.LeftMargin = 72; $setup.RightMargin = 72

  # The gallery's styles: the built-in table styles but the old (Word 2007–2010) ones Word hides
  # from it, in Word's order (Plain, Grid, List, by number then accent).
  $names = @()
  foreach ($style in $doc.Styles) {
    if ($style.Type -ne $STYLE_TABLE -or -not $style.BuiltIn) { continue }
    $names += [string]$style.NameLocal
  }
  $gallery = $names | Where-Object { $_ -match '^(Table Grid|Table Grid Light|Plain Table \d|(Grid|List) Table \d.*)$' }
  $key = {
    param($n)
    $family = if ($n -match '^Table Grid Light') { 1 } elseif ($n -match '^Table Grid') { 0 } elseif ($n -match '^Plain') { 2 } elseif ($n -match '^Grid') { 3 } else { 4 }
    $number = if ($n -match 'Table (\d)') { [int]$Matches[1] } else { 0 }
    $accent = if ($n -match 'Accent (\d)') { [int]$Matches[1] } else { 0 }
    return $family * 10000 + $number * 100 + $accent
  }
  $gallery = $gallery | Sort-Object { & $key $_ }

  $list = @()
  $first = $true
  foreach ($name in $gallery) {
    $range = $doc.Content
    $range.Collapse(0)
    if (-not $first) {
      $range.InsertParagraphAfter()
      $range = $doc.Content
      $range.Collapse(0)
      $range.InsertBreak(7)
      $range = $doc.Content
      $range.Collapse(0)
    }
    $first = $false
    $range.Text = $name
    $range = $doc.Content
    $range.Collapse(0)
    $range.InsertParagraphAfter()
    $range = $doc.Paragraphs.Last.Range
    $table = $doc.Tables.Add($range, 7, 5)
    $table.Style = $name
    $table.ApplyStyleHeadingRows = $true
    $table.ApplyStyleLastRow = $true
    $table.ApplyStyleFirstColumn = $true
    $table.ApplyStyleLastColumn = $true
    $table.ApplyStyleRowBands = $true
    $table.ApplyStyleColumnBands = $true
    for ($r = 1; $r -le 7; $r++) {
      for ($c = 1; $c -le 5; $c++) {
        $table.Cell($r, $c).Range.Text = "R$r C$c"
      }
    }
    $page = $table.Range.Information(3)  # wdActiveEndPageNumber
    $list += [ordered]@{ name = $name; page = $page }
  }
  $doc.SaveAs2([string](Join-Path $Out "table-styles.docx"), $FORMAT_DOCX)
  $doc.ExportAsFixedFormat([string](Join-Path $Out "table-styles.pdf"), $FORMAT_PDF)
  $json = $list | ConvertTo-Json -Depth 3
  [System.IO.File]::WriteAllText([string](Join-Path $Out "table-styles.json"), $json, (New-Object System.Text.UTF8Encoding($false)))
  $doc.Close(0)
} finally {
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
