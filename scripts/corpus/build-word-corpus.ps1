# Builds the synthetic Word corpus (corpus/word/*.docx) with Microsoft Word itself, through COM
# automation, so the files carry what real Word documents carry (full styles, numbering
# definitions, theme, revision ids, settings). Windows with desktop Word only.
#
#   powershell -ExecutionPolicy Bypass -File scripts/corpus/build-word-corpus.ps1 [-PdfDir <folder>] [-Only "06 07"]
#
# -PdfDir also exports Word's own PDF of each document there (to look at, or compare with).
#
# Built-in styles are addressed by their WdBuiltinStyle number, never by name: Word localizes
# style names ("Heading 1" is "Titulo 1" in a Spanish Word). Word's user name is changed to
# author tracked changes and comments, and restored at the end.

param([string]$PdfDir = "", [string]$Only = "")

# Only the documents whose numbers are in -Only ("06", "07"…), when given: the others are left as
# they are, so their reference data stays valid.
$wanted = @($Only -split "[,\s]+" | Where-Object { $_ })
$known = @("01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12", "13", "14", "15")
foreach ($number in $wanted) {
  if ($known -notcontains $number) { throw "-Only: no document $number (the documents are $($known -join ', '))" }
}
function Want([string]$number) { return $wanted.Count -eq 0 -or $wanted -contains $number }

$ErrorActionPreference = "Stop"
# Paths go to Word as [string]: PowerShell 5.1 passes a Join-Path result as a wrapped object,
# and Word then waits forever in SaveAs2, ExportAsFixedFormat and AddPicture.
$root = [string](Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
$out = [string](Join-Path $root "corpus\word")
New-Item -ItemType Directory -Force $out | Out-Null
$missing = [Type]::Missing

# WdBuiltinStyle
$S_NORMAL = -1; $S_H1 = -2; $S_H2 = -3; $S_H3 = -4; $S_TITLE = -63; $S_SUBTITLE = -75
$S_LIST_BULLET = -49; $S_LIST_NUMBER = -50; $S_CAPTION = -35; $S_QUOTE = -181
# Other constants
$FORMAT_DOCX = 16          # wdFormatDocumentDefault
$FIELD_EMPTY = -1
$SECTION_CONTINUOUS = 3; $SECTION_NEXT_PAGE = 2; $SECTION_ODD_PAGE = 5
$COLUMN_BREAK = 8
$PAGE_BREAK = 7
$ALIGN_LEFT = 0; $ALIGN_CENTER = 1; $ALIGN_RIGHT = 2; $ALIGN_JUSTIFY = 3
$TAB_RIGHT = 2; $LEADER_DOTS = 1
$NUM_ARABIC = 0; $NUM_LOWER_LETTER = 4; $NUM_LOWER_ROMAN = 2
$HF_PRIMARY = 1; $HF_FIRST = 2; $HF_EVEN = 3
$CC_RICH = 0; $CC_TEXT = 1; $CC_DROPDOWN = 4; $CC_DATE = 6; $CC_CHECKBOX = 8
$ORIENT_LANDSCAPE = 1
$COLOR_LIGHT_GRAY = 15132390   # BGR
$COLOR_DARK_BLUE = 6299648     # RGB(0, 32, 96) as BGR
$LANG_EN_GB = 2057              # wdEnglishUK

# Progress log (Word automation can stall on a dialog; the log shows where).
$logFile = Join-Path ([System.IO.Path]::GetTempPath()) "foli-corpus.log"
Set-Content $logFile "" -Encoding UTF8
function Log([string]$message) {
  try { Add-Content $logFile ("{0:HH:mm:ss} {1}" -f (Get-Date), $message) -Encoding UTF8 -ErrorAction Stop } catch {}
}

function Set-Author([string]$name, [string]$initials) {
  $word.UserName = $name
  $word.UserInitials = $initials
}

function New-Doc {
  $doc = $word.Documents.Add()
  $doc.Content.Style = $doc.Styles.Item($S_NORMAL)
  # English (UK) text, whatever the language of the Word that generates the corpus.
  $doc.Styles.Item($S_NORMAL).LanguageID = $LANG_EN_GB
  $doc.Content.LanguageID = $LANG_EN_GB
  # A4, 2.54 cm margins (72 pt = 1 inch).
  $setup = $doc.Sections.Item(1).PageSetup
  $setup.PageWidth = 595.3; $setup.PageHeight = 841.9
  $setup.TopMargin = 72; $setup.BottomMargin = 72; $setup.LeftMargin = 72; $setup.RightMargin = 72
  return $doc
}

# Appends a paragraph at the end of the document and returns its range.
function Add-Para($doc, [string]$text, $style = $S_NORMAL) {
  Log ("para: " + $text.Substring(0, [Math]::Min(40, $text.Length)))
  $end = $doc.Content
  $last = $doc.Paragraphs.Last.Range
  if ($last.Text.Trim().Length -gt 0 -or $doc.Paragraphs.Count -gt 1) {
    $end.InsertParagraphAfter()
  }
  $para = $doc.Paragraphs.Last
  $para.Range.Text = $text
  $para = $doc.Paragraphs.Last
  $para.Style = $doc.Styles.Item($style)
  return $para.Range
}

# Bolds every occurrence of $text inside $range (one plain paragraph: its text offsets are
# document positions; Word's Find keeps state between calls and can stall a loop).
function Set-Bold($range, [string]$text) {
  $content = $range.Text
  $at = $content.IndexOf($text)
  while ($at -ge 0) {
    $range.Document.Range($range.Start + $at, $range.Start + $at + $text.Length).Font.Bold = $true
    $at = $content.IndexOf($text, $at + $text.Length)
  }
}

function Find-Range($doc, [string]$text) {
  Log ("find: " + $text)
  $r = $doc.Content
  $r.Find.ClearFormatting()
  $r.Find.Wrap = 0
  $r.Find.Forward = $true
  if ($r.Find.Execute($text)) { return $r }
  throw "Text not found: $text"
}

# Legal clause numbering: level 1 linked to Heading 1 ("1."), level 2 to a "Clause" style
# ("1.1"), level 3 to a "Sub-clause" style ("(a)"), level 4 ("(i)").
function Add-ClauseNumbering($doc) {
  $clause = $doc.Styles.Add("Clause", 1)
  $clause.BaseStyle = $doc.Styles.Item($S_NORMAL).NameLocal
  $clause.ParagraphFormat.SpaceAfter = 6
  $clause.ParagraphFormat.Alignment = $ALIGN_JUSTIFY
  $sub = $doc.Styles.Add("Sub-clause", 1)
  $sub.BaseStyle = "Clause"
  $roman = $doc.Styles.Add("Sub-sub-clause", 1)
  $roman.BaseStyle = "Clause"
  $h1 = $doc.Styles.Item($S_H1)
  $h1.Font.Size = 12; $h1.Font.Bold = $true; $h1.Font.AllCaps = $true
  $h1.ParagraphFormat.SpaceBefore = 12; $h1.ParagraphFormat.SpaceAfter = 6

  $template = $doc.ListTemplates.Add($true, "ContractClauses")
  $levels = @(
    @{ Format = "%1."; Style = $NUM_ARABIC; Linked = $h1.NameLocal; Indent = 0; Text = 36 },
    @{ Format = "%1.%2"; Style = $NUM_ARABIC; Linked = "Clause"; Indent = 0; Text = 36 },
    @{ Format = "(%3)"; Style = $NUM_LOWER_LETTER; Linked = "Sub-clause"; Indent = 36; Text = 72 },
    @{ Format = "(%4)"; Style = $NUM_LOWER_ROMAN; Linked = "Sub-sub-clause"; Indent = 72; Text = 108 }
  )
  for ($i = 0; $i -lt $levels.Count; $i++) {
    $level = $template.ListLevels.Item($i + 1)
    $level.NumberFormat = $levels[$i].Format
    $level.NumberStyle = $levels[$i].Style
    $level.NumberPosition = $levels[$i].Indent
    $level.TextPosition = $levels[$i].Text
    $level.TabPosition = $levels[$i].Text
    $level.StartAt = 1
    $level.LinkedStyle = $levels[$i].Linked
    if ($i -eq 1) { $level.ResetOnHigher = 1 }
  }
  return $template
}

# "Page X of Y" in the primary footer of every section.
function Add-PageXofY($doc) {
  Log "page x of y"
  foreach ($section in $doc.Sections) {
    $footer = $section.Footers.Item($HF_PRIMARY).Range
    $footer.Text = "Page "
    $footer.ParagraphFormat.Alignment = $ALIGN_CENTER
    $r = $section.Footers.Item($HF_PRIMARY).Range
    $r.Collapse(0)
    $doc.Fields.Add($r, $FIELD_EMPTY, "PAGE", $false) | Out-Null
    $r = $section.Footers.Item($HF_PRIMARY).Range
    $r.Collapse(0)
    $r.InsertAfter(" of ")
    $r = $section.Footers.Item($HF_PRIMARY).Range
    $r.Collapse(0)
    $doc.Fields.Add($r, $FIELD_EMPTY, "NUMPAGES", $false) | Out-Null
  }
}

function Save-Doc($doc, [string]$name) {
  Log "save $name"
  $path = [string](Join-Path $out $name)
  if (Test-Path $path) { Remove-Item $path }
  $doc.Repaginate()
  $doc.Fields.Update() | Out-Null
  Log "fields updated"
  $doc.SaveAs2($path, $FORMAT_DOCX)
  if ($PdfDir) {
    New-Item -ItemType Directory -Force $PdfDir | Out-Null
    $doc.ExportAsFixedFormat([string](Join-Path $PdfDir ($name -replace "\.docx$", ".pdf")), 17)
  }
  Log "saved"
  $doc.Close(0)
  Write-Output "wrote $name"
}

# Writes into a saved .docx the column widths (twips) of some of its tables (by their order in the
# file, from 0): the grid and each cell's preferred width, the table autofit, of no own width.
# $widths: table index -> widths. The tables have no merged cells.
function Set-WideGrid([string]$path, $widths) {
  Add-Type -AssemblyName System.IO.Compression
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::Open($path, "Update")
  try {
    $entry = $zip.GetEntry("word/document.xml")
    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $stream = $entry.Open(); $xml.Load($stream); $stream.Close()
    $w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    $ns = New-Object System.Xml.XmlNamespaceManager $xml.NameTable
    $ns.AddNamespace("w", $w)
    $tables = $xml.SelectNodes("//w:tbl", $ns)
    foreach ($index in $widths.Keys) {
      $table = $tables.Item($index)
      $own = $table.SelectSingleNode("w:tblPr/w:tblW", $ns)
      $own.SetAttribute("w", $w, "0") | Out-Null; $own.SetAttribute("type", $w, "auto") | Out-Null
      $fixed = $table.SelectSingleNode("w:tblPr/w:tblLayout", $ns)
      if ($fixed) { $fixed.ParentNode.RemoveChild($fixed) | Out-Null }
      $columns = $table.SelectNodes("w:tblGrid/w:gridCol", $ns)
      for ($c = 0; $c -lt $columns.Count; $c++) { $columns.Item($c).SetAttribute("w", $w, [string]$widths[$index][$c]) | Out-Null }
      foreach ($row in $table.SelectNodes("w:tr", $ns)) {
        $cells = $row.SelectNodes("w:tc/w:tcPr/w:tcW", $ns)
        for ($c = 0; $c -lt $cells.Count; $c++) {
          $cells.Item($c).SetAttribute("w", $w, [string]$widths[$index][$c]) | Out-Null
          $cells.Item($c).SetAttribute("type", $w, "dxa") | Out-Null
        }
      }
    }
    $entry.Delete()
    $stream = $zip.CreateEntry("word/document.xml").Open()
    $xml.Save($stream); $stream.Close()
  } finally { $zip.Dispose() }
}

# A small PNG "logo" and "chart" for the documents that need images (drawn with .NET).
function New-Png([string]$path, [int]$w, [int]$h, [scriptblock]$draw) {
  Add-Type -AssemblyName System.Drawing
  $bmp = New-Object System.Drawing.Bitmap $w, $h
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = "AntiAlias"
  $g.Clear([System.Drawing.Color]::White)
  & $draw $g
  $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
}

$tmp = [string](Join-Path ([System.IO.Path]::GetTempPath()) "foli-corpus")
New-Item -ItemType Directory -Force $tmp | Out-Null
$logo = [string](Join-Path $tmp "logo.png")
New-Png $logo 320 80 {
  param($g)
  $brush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(0, 32, 96))
  $g.FillEllipse($brush, 8, 8, 64, 64)
  $font = New-Object System.Drawing.Font "Arial", 20, ([System.Drawing.FontStyle]::Bold)
  $g.DrawString("NORTHWIND", $font, $brush, 80, 22)
}
$chart = [string](Join-Path $tmp "chart.png")
New-Png $chart 480 280 {
  param($g)
  $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::Gray), 2
  $g.DrawLine($pen, 40, 250, 460, 250); $g.DrawLine($pen, 40, 250, 40, 20)
  $values = @(120, 150, 135, 190, 210, 240)
  $brush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(68, 114, 196))
  for ($i = 0; $i -lt $values.Count; $i++) { $g.FillRectangle($brush, 60 + $i * 66, 250 - $values[$i], 44, $values[$i]) }
}

$word = New-Object -ComObject Word.Application
# Everything after Word starts runs inside try/finally: Word always quits and the user's settings
# are always restored, whatever fails.
$savedUser = $null
$addedCaptionLabel = $false
try {
  $word.Visible = $false
  $word.DisplayAlerts = 0
  # The user's own name and initials, restored at the end. Kept in a file too: if a run is killed
  # before it restores them, the next run restores the original, not the last corpus author.
  $userFile = Join-Path ([System.IO.Path]::GetTempPath()) "foli-corpus-word-user.txt"
  if (Test-Path $userFile) {
    $savedUser, $savedInitials, $savedUseLocal = Get-Content $userFile -Encoding UTF8
    $savedUseLocal = $savedUseLocal -eq "True"
  } else {
    $savedUser = $word.UserName
    $savedInitials = $word.UserInitials
    $savedUseLocal = [bool]$word.Options.UseLocalUserInfo
    Set-Content $userFile @($savedUser, $savedInitials, "$savedUseLocal") -Encoding UTF8
  }
  # Signed in to Office, Word authors changes and comments with the account's name unless "Always
  # use these values regardless of sign in" is on: on for the run (no real names in the corpus),
  # restored at the end.
  $word.Options.UseLocalUserInfo = $true
  # InsertCaption with a label Word does not know ("Table" in a non-English Word) adds it to the
  # user's caption labels: removed again at the end if this run added it.
  $knownLabels = @($word.CaptionLabels | ForEach-Object { $_.Name })
  if ($knownLabels -notcontains "Table") {
    $word.CaptionLabels.Add("Table") | Out-Null
    $addedCaptionLabel = $true
  }

  Set-Author "Legal Department" "LD"

  # ---------------------------------------------------------------------------------------
  # 01: Mutual NDA. Legal clause numbering linked to styles, defined terms, a cross-reference,
  # a confidential header from page 2 (different first page), Page X of Y, a signature table.
  if (Want "01") {
  $doc = New-Doc
  $template = Add-ClauseNumbering $doc
  $r = Add-Para $doc "MUTUAL NON-DISCLOSURE AGREEMENT" $S_TITLE
  $r.ParagraphFormat.Alignment = $ALIGN_CENTER
  $r = Add-Para $doc "This Mutual Non-Disclosure Agreement (the ""Agreement"") is made on 3 March 2026 between:"
  $r = Add-Para $doc "Northwind Traders Limited, a company incorporated in England and Wales with company number 01234567, whose registered office is at 1 Harbour Street, London E14 5AB (""Northwind""); and"
  $r.ParagraphFormat.LeftIndent = 36
  Set-Bold $r "Northwind Traders Limited"
  $r = Add-Para $doc "Contoso Pharmaceuticals S.L., a company incorporated in Spain with tax number B12345678, whose registered office is at Calle Mayor 10, 28013 Madrid (""Contoso""),"
  $r.ParagraphFormat.LeftIndent = 36
  Set-Bold $r "Contoso Pharmaceuticals S.L."
  Add-Para $doc "each a ""Party"" and together the ""Parties""." | Out-Null

  $h = Add-Para $doc "Definitions and interpretation" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 0, $missing, 1) | Out-Null
  $c = Add-Para $doc "In this Agreement the following definitions apply:" "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  foreach ($def in @(
      """Confidential Information"" means all information of a confidential nature disclosed by a Party to the other Party, whether in writing, orally or by any other means, including the information described in clause 2.2;",
      """Purpose"" means the evaluation of a possible supply and distribution arrangement between the Parties;",
      """Representatives"" means a Party's employees, officers, professional advisers and contractors who need to know the Confidential Information for the Purpose.")) {
    $d = Add-Para $doc $def "Sub-clause"
    $d.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 3) | Out-Null
    Set-Bold $d ($def.Split('"')[1])
  }
  $c = Add-Para $doc "Clause headings do not affect the interpretation of this Agreement. Words in the singular include the plural and vice versa." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null

  $h = Add-Para $doc "Obligations of confidentiality" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 1) | Out-Null
  $c = Add-Para $doc "Each Party shall keep the other Party's Confidential Information confidential and shall not use it except for the Purpose." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  $c = Add-Para $doc "Confidential Information includes, without limitation:" "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  foreach ($item in @("technical data, formulae, specifications and know-how;", "commercial information, including pricing, customers and suppliers; and", "the existence and terms of the discussions between the Parties.")) {
    $s = Add-Para $doc $item "Sub-clause"
    $s.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 3) | Out-Null
  }
  $c = Add-Para $doc "The obligations in this clause do not apply to information that:" "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  foreach ($item in @("is or becomes generally available to the public other than through a breach of this Agreement;", "was lawfully in the possession of the receiving Party before disclosure; or", "is required to be disclosed by law, provided that the receiving Party:")) {
    $s = Add-Para $doc $item "Sub-clause"
    $s.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 3) | Out-Null
  }
  foreach ($item in @("gives the disclosing Party prompt written notice; and", "discloses only the minimum information required.")) {
    $s = Add-Para $doc $item "Sub-sub-clause"
    $s.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 4) | Out-Null
  }

  $h = Add-Para $doc "Term and return of information" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 1) | Out-Null
  $c = Add-Para $doc "This Agreement continues for a period of three (3) years from its date. On request, each Party shall return or destroy the other Party's Confidential Information, subject to the exceptions in clause " "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  # Cross-reference to the numbered item "The obligations in this clause do not apply..." (clause 2.3).
  $items = $doc.GetCrossReferenceItems(0)
  $target = 0
  # Word returns a 1-based array: enumerate it instead of indexing.
  $i = 0
  foreach ($item in $items) { $i++; if ($item -like "*do not apply*") { $target = $i; break } }
  if ($target -eq 0) { throw "Cross-reference target not found" }
  $ref = $doc.Paragraphs.Last.Range
  $ref.MoveEnd(1, -1) | Out-Null
  $ref.Collapse(0)
  $ref.InsertCrossReference(0, -4, $target, $true, $false, $false, " ")
  $ref = $doc.Paragraphs.Last.Range
  $ref.MoveEnd(1, -1) | Out-Null
  $ref.InsertAfter(".")

  $h = Add-Para $doc "Governing law" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 1) | Out-Null
  $c = Add-Para $doc "This Agreement and any dispute arising out of it are governed by the law of England and Wales, and the courts of England have exclusive jurisdiction." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null

  $r = Add-Para $doc "Signed by the Parties on the date stated above."
  $r.ParagraphFormat.SpaceBefore = 18
  $r.ParagraphFormat.KeepWithNext = $true
  Add-Para $doc "" | Out-Null
  Log "table"
  $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, 4, 2)
  Log "table added"
  $table.Borders.Enable = $false
  $labels = @(@("For and on behalf of Northwind Traders Limited", "For and on behalf of Contoso Pharmaceuticals S.L."), @("Signature: ____________________", "Signature: ____________________"), @("Name: Jane Ellis", "Name: Carlos Ruiz"), @("Title: Chief Executive Officer", "Title: Director General"))
  for ($row = 1; $row -le 4; $row++) { for ($col = 1; $col -le 2; $col++) { $table.Cell($row, $col).Range.Text = $labels[$row - 1][$col - 1] } }
  $table.Rows.Item(1).Range.Font.Bold = $true

  $section = $doc.Sections.Item(1)
  Log "first page header"
  $section.PageSetup.DifferentFirstPageHeaderFooter = -1
  $header = $section.Headers.Item($HF_PRIMARY).Range
  $header.Text = "CONFIDENTIAL - Mutual NDA - Northwind / Contoso"
  $header.ParagraphFormat.Alignment = $ALIGN_RIGHT
  $header.Font.Size = 8
  Add-PageXofY $doc
  $first = $section.Footers.Item($HF_FIRST).Range
  $first.Text = "Northwind Traders Limited - Registered in England and Wales No. 01234567"
  $first.Font.Size = 8
  $first.ParagraphFormat.Alignment = $ALIGN_CENTER
  Save-Doc $doc "01-mutual-nda.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 02: Services agreement under negotiation: a fee table (merged header, shading, repeated
  # header row), a bulleted list, then tracked changes by two authors (insertions, deletions,
  # a formatting change, a new clause) and comments with a reply and a resolved one.
  if (Want "02") {
  $doc = New-Doc
  $template = Add-ClauseNumbering $doc
  $r = Add-Para $doc "MASTER SERVICES AGREEMENT" $S_TITLE
  $r.ParagraphFormat.Alignment = $ALIGN_CENTER
  Add-Para $doc "Between Northwind Traders Limited (the ""Customer"") and Fabrikam Consulting LLP (the ""Supplier"")." | Out-Null
  $h = Add-Para $doc "Services" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 0, $missing, 1) | Out-Null
  $c = Add-Para $doc "The Supplier shall provide the following services (the ""Services""):" "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  foreach ($item in @("design and implementation of the Customer's data platform;", "training of up to twenty (20) members of the Customer's staff;", "second-line support during business hours.")) {
    Add-Para $doc $item $S_LIST_BULLET | Out-Null
  }
  $c = Add-Para $doc "The Supplier shall perform the Services with reasonable skill and care and in accordance with good industry practice." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  $h = Add-Para $doc "Fees and payment" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 1) | Out-Null
  $c = Add-Para $doc "The Customer shall pay the fees set out in the table below. Invoices are payable within thirty (30) days of receipt." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  Add-Para $doc "" | Out-Null
  $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, 5, 3)
  $table.Borders.Enable = $true
  $cells = @(@("Fee schedule", "", ""), @("Milestone", "Due", "Amount (EUR)"), @("Platform design", "On signature", "40,000"), @("Implementation", "On acceptance", "85,000"))
  # Monthly support for two years: the table crosses a page, so its header rows repeat.
  $months = @("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
  foreach ($year in @(2026, 2027)) { foreach ($month in $months) { $cells += , @("Support and training, $month $year", "End of month", "6,500") } }
  while ($table.Rows.Count -lt $cells.Count) { $table.Rows.Add() | Out-Null }
  for ($row = 1; $row -le $cells.Count; $row++) { for ($col = 1; $col -le 3; $col++) { $table.Cell($row, $col).Range.Text = $cells[$row - 1][$col - 1] } }
  $table.Cell(1, 1).Merge($table.Cell(1, 3))
  $table.Rows.Item(1).Range.Font.Bold = $true
  $table.Rows.Item(1).Range.ParagraphFormat.Alignment = $ALIGN_CENTER
  $table.Rows.Item(1).Shading.BackgroundPatternColor = $COLOR_DARK_BLUE
  $table.Rows.Item(1).Range.Font.Color = 16777215
  $table.Rows.Item(2).Range.Font.Bold = $true
  $table.Rows.Item(2).Shading.BackgroundPatternColor = $COLOR_LIGHT_GRAY
  $table.Rows.Item(1).HeadingFormat = -1
  $table.Rows.Item(2).HeadingFormat = -1
  for ($row = 3; $row -le $cells.Count; $row++) { $table.Cell($row, 3).Range.ParagraphFormat.Alignment = $ALIGN_RIGHT }
  $h = Add-Para $doc "Liability" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 1) | Out-Null
  $c = Add-Para $doc "Each Party's total liability under this Agreement is limited to the fees paid in the twelve (12) months before the claim. Neither Party is liable for indirect or consequential loss." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  $h = Add-Para $doc "Termination" $S_H1
  $h.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 1) | Out-Null
  $c = Add-Para $doc "Either Party may terminate this Agreement on ninety (90) days' written notice." "Clause"
  $c.ListFormat.ApplyListTemplateWithLevel($template, $true, 2, $missing, 2) | Out-Null
  Add-PageXofY $doc

  # Negotiation round 1: the Supplier's lawyer.
  $doc.TrackRevisions = $true
  Set-Author "Alice Martin" "AM"
  (Find-Range $doc "thirty (30) days").Text = "forty-five (45) days"
  (Find-Range $doc "Neither Party is liable for indirect or consequential loss.").Delete() | Out-Null
  $r = Find-Range $doc "with reasonable skill and care"
  $r.Font.Bold = $true
  $r = Find-Range $doc "on ninety (90) days' written notice."
  $r.InsertParagraphAfter()
  $new = $r.Paragraphs.Item(1).Next(1).Range
  $new.InsertBefore("The Supplier may suspend the Services if any invoice remains unpaid for more than sixty (60) days after its due date.")
  $doc.Comments.Add((Find-Range $doc "forty-five (45) days"), "Our standard terms are 45 days; 30 days does not work with our billing cycle.") | Out-Null
  # Round 2: the Customer's counsel.
  Set-Author "Bob Chen" "BC"
  $r = Find-Range $doc "twelve (12) months"
  $r.Text = "twenty-four (24) months"
  $comment = $doc.Comments.Item(1)
  $comment.Replies.Add($comment.Scope, "We can accept 45 days if the late-payment suspension right is removed.") | Out-Null
  $c2 = $doc.Comments.Add((Find-Range $doc "Fee schedule"), "Please confirm the amounts are exclusive of VAT.")
  Set-Author "Alice Martin" "AM"
  $c2.Replies.Add($c2.Scope, "Confirmed: all amounts exclude VAT.") | Out-Null
  $c2.Done = $true
  Save-Doc $doc "02-services-agreement-redlined.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 03: Offer letter template: letterhead with a logo, content controls (text, date,
  # drop-down, check box, rich text) and merge fields.
  Set-Author "HR Templates" "HR"
  if (Want "03") {
  $doc = New-Doc
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range
  $header.InlineShapes.AddPicture($logo, $false, $true) | Out-Null
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range
  $header.InsertParagraphAfter()
  $address = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range.Paragraphs.Last.Range
  $address.Text = "Northwind Traders Limited - 1 Harbour Street - London E14 5AB"
  $address.ParagraphFormat.Alignment = $ALIGN_RIGHT
  $address.Font.Size = 8
  $r = Add-Para $doc "PRIVATE AND CONFIDENTIAL"
  $r.Font.Bold = $true
  $r = Add-Para $doc "Date: "
  $cc = $doc.ContentControls.Add($CC_DATE, $doc.Paragraphs.Last.Range.Characters.Last)
  $cc.Title = "Offer date"; $cc.Tag = "offer_date"; $cc.DateDisplayFormat = "d MMMM yyyy"; $cc.DateDisplayLocale = $LANG_EN_GB
  $r = Add-Para $doc "Dear "
  $f = $doc.Paragraphs.Last.Range
  $f.MoveEnd(1, -1) | Out-Null
  $f.Collapse(0)
  $doc.Fields.Add($f, $FIELD_EMPTY, "MERGEFIELD CandidateFirstName \* MERGEFORMAT", $false) | Out-Null
  $doc.Paragraphs.Last.Range.InsertAfter(",")
  Add-Para $doc "We are pleased to offer you the position below, on the terms set out in this letter and in the enclosed contract of employment." | Out-Null
  $t = Add-Para $doc "Position: "
  $cc = $doc.ContentControls.Add($CC_DROPDOWN, $doc.Paragraphs.Last.Range.Characters.Last)
  $cc.Title = "Position"; $cc.Tag = "position"
  foreach ($p in @("Data Engineer", "Senior Data Engineer", "Engineering Manager")) { $cc.DropdownListEntries.Add($p, $p) | Out-Null }
  $t = Add-Para $doc "Annual salary (EUR): "
  $cc = $doc.ContentControls.Add($CC_TEXT, $doc.Paragraphs.Last.Range.Characters.Last)
  $cc.Title = "Salary"; $cc.Tag = "salary"
  # Word's default placeholder text, as in most real templates.
  $t = Add-Para $doc "Start date: "
  $f = $doc.Paragraphs.Last.Range
  $f.MoveEnd(1, -1) | Out-Null
  $f.Collapse(0)
  $doc.Fields.Add($f, $FIELD_EMPTY, "MERGEFIELD StartDate \@ ""d MMMM yyyy"" \* MERGEFORMAT", $false) | Out-Null
  $t = Add-Para $doc " Remote working eligible"
  $cc = $doc.ContentControls.Add($CC_CHECKBOX, $doc.Paragraphs.Last.Range.Characters.First)
  $cc.Title = "Remote"; $cc.Tag = "remote"
  Add-Para $doc "Benefits:" | Out-Null
  Add-Para $doc "" | Out-Null
  $cc = $doc.ContentControls.Add($CC_RICH, $doc.Paragraphs.Last.Range)
  $cc.Title = "Benefits"; $cc.Tag = "benefits"
  $cc.Range.Text = "Private health insurance; 25 days' annual leave; pension contribution of 5%."
  Add-Para $doc "This offer is conditional on satisfactory references and proof of your right to work. Please sign and return a copy of this letter by the date stated in the enclosed contract." | Out-Null
  $r = Add-Para $doc "Yours sincerely,"
  $r.ParagraphFormat.SpaceBefore = 12
  Add-Para $doc "" | Out-Null
  Add-Para $doc "Maria Lopez" | Out-Null
  Add-Para $doc "Head of People" | Out-Null
  $footer = $doc.Sections.Item(1).Footers.Item($HF_PRIMARY).Range
  $footer.Text = "Northwind Traders Limited is registered in England and Wales under number 01234567."
  $footer.Font.Size = 7
  $footer.ParagraphFormat.Alignment = $ALIGN_CENTER
  Save-Doc $doc "03-offer-letter-template.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 04: Board report: cover page (different first page), table of contents, headings 1-3,
  # bulleted and numbered lists, footnotes, a floating chart with square wrapping, a
  # landscape section with a wide table, and a captioned appendix.
  Set-Author "Finance Team" "FT"
  if (Want "04") {
  $doc = New-Doc
  $r = Add-Para $doc "Quarterly Board Report" $S_TITLE
  $r = Add-Para $doc "Q1 2026 - Northwind Traders Limited" $S_SUBTITLE
  $doc.Paragraphs.Last.Range.InsertParagraphAfter()
  $doc.Paragraphs.Last.Range.InsertBreak($PAGE_BREAK)
  $r = Add-Para $doc "Contents"
  $r.Font.Bold = $true; $r.Font.Size = 14
  Add-Para $doc "" | Out-Null
  $doc.TablesOfContents.Add($doc.Paragraphs.Last.Range, $true, 1, 3) | Out-Null
  $doc.Content.InsertParagraphAfter()
  $doc.Paragraphs.Last.Range.InsertBreak($PAGE_BREAK)
  Add-Para $doc "Executive summary" $S_H1 | Out-Null
  $r = Add-Para $doc "Revenue grew by 14% compared with the same quarter last year, driven by the new distribution agreement in Spain. Operating margin improved to 11.2%."
  $fn = Find-Range $doc "11.2%"
  $fn.Collapse(0)
  $doc.Footnotes.Add($fn, $missing, "Operating margin before exceptional items, as defined in the 2025 annual report.") | Out-Null
  foreach ($item in @("Revenue: EUR 48.3 million (+14%)", "Gross margin: 38.5% (+1.2 points)", "Net cash: EUR 12.1 million")) { Add-Para $doc $item $S_LIST_BULLET | Out-Null }
  Add-Para $doc "Trading performance" $S_H1 | Out-Null
  Add-Para $doc "Sales by region" $S_H2 | Out-Null
  $r = Add-Para $doc "All regions grew in the quarter. The chart shows monthly revenue for the last six months; the strongest month was March, when the first shipments under the new agreement were invoiced. Northern Europe remained broadly flat, while Southern Europe more than offset the seasonal slowdown in the United Kingdom. The pipeline for the second quarter is in line with the budget approved in December."
  $shape = $doc.InlineShapes.AddPicture($chart, $false, $true, $r.Paragraphs.Item(1).Range)
  $floating = $shape.ConvertToShape()
  $floating.WrapFormat.Type = 0  # wdWrapSquare
  $floating.Width = 200; $floating.LockAspectRatio = -1
  $floating.RelativeHorizontalPosition = 0   # wdRelativeHorizontalPositionMargin
  $floating.Left = -999996                    # wdShapeRight
  $floating.AlternativeText = "Bar chart of monthly revenue, October to March"
  Add-Para $doc "Costs" $S_H2 | Out-Null
  Add-Para $doc "Staff costs" $S_H3 | Out-Null
  Add-Para $doc "Headcount increased from 212 to 231 employees. The main hires were:" | Out-Null
  foreach ($item in @("four data engineers for the platform programme;", "eight warehouse staff for the Madrid hub;", "a Head of Compliance.")) { Add-Para $doc $item $S_LIST_NUMBER | Out-Null }
  Add-Para $doc "Decisions requested" $S_H1 | Out-Null
  $r = Add-Para $doc "The Board is asked to approve the capital expenditure set out in the appendix and to note the risk register."
  $fn = Find-Range $doc "note the risk register"
  $fn.Collapse(0)
  $doc.Footnotes.Add($fn, $missing, "The risk register is circulated separately to Board members.") | Out-Null
  # Landscape appendix in its own section.
  $doc.Content.InsertParagraphAfter()
  $doc.Paragraphs.Last.Range.InsertBreak($SECTION_NEXT_PAGE)
  $appendix = $doc.Sections.Item($doc.Sections.Count)
  $appendix.PageSetup.Orientation = $ORIENT_LANDSCAPE
  Add-Para $doc "Appendix: capital expenditure" $S_H1 | Out-Null
  Add-Para $doc "" | Out-Null
  $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, 4, 6)
  $table.Borders.Enable = $true
  $rows = @(@("Project", "Owner", "Q2", "Q3", "Q4", "Total"), @("Madrid hub expansion", "Operations", "1.2", "0.8", "0.4", "2.4"), @("Data platform", "Technology", "0.6", "0.6", "0.3", "1.5"), @("Fleet renewal", "Logistics", "0.0", "1.1", "1.1", "2.2"))
  for ($row = 1; $row -le 4; $row++) { for ($col = 1; $col -le 6; $col++) { $table.Cell($row, $col).Range.Text = $rows[$row - 1][$col - 1] } }
  $table.Rows.Item(1).Range.Font.Bold = $true
  $table.Rows.Item(1).HeadingFormat = -1
  $table.Range.InsertCaption("Table", ": Capital expenditure by quarter (EUR million)", $missing, 1) | Out-Null
  $doc.Sections.Item(1).PageSetup.DifferentFirstPageHeaderFooter = -1
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range
  $header.Text = "Quarterly Board Report - Q1 2026"
  $header.Font.Size = 8
  Add-PageXofY $doc
  $doc.TablesOfContents.Item(1).Update()
  Save-Doc $doc "04-board-report.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 05: Business letter with its own styles: tab stops with dot leaders, first-line and
  # hanging indents, line spacing, highlight, colored text, small caps, double underline,
  # superscript, a manual page break and a different first page.
  Set-Author "Sales Office" "SO"
  if (Want "05") {
  $doc = New-Doc
  $body = $doc.Styles.Add("Letter Body", 1)
  $body.BaseStyle = $doc.Styles.Item($S_NORMAL).NameLocal
  $body.Font.Name = "Georgia"; $body.Font.Size = 11
  $body.ParagraphFormat.LineSpacingRule = 5   # wdLineSpaceMultiple
  $body.ParagraphFormat.LineSpacing = 13.8    # 1.15 lines
  $body.ParagraphFormat.SpaceAfter = 8
  $body.ParagraphFormat.FirstLineIndent = 18
  $ref = $doc.Styles.Add("Reference Line", 1)
  $ref.BaseStyle = "Letter Body"
  $ref.ParagraphFormat.FirstLineIndent = 0
  $ref.Font.SmallCaps = $true
  $r = Add-Para $doc "Northwind Traders Limited" "Reference Line"
  $r.Font.Size = 14; $r.Font.Bold = $true
  $r = Add-Para $doc "Our ref: NT/SALES/2026/041" "Reference Line"
  $r.ParagraphFormat.TabStops.Add(451, $TAB_RIGHT, $LEADER_DOTS) | Out-Null
  $r.InsertAfter("`t12 February 2026")
  Add-Para $doc "Ms Laura Petit, Purchasing Director, Litware SAS, 22 rue de la Paix, 75002 Paris, France" "Reference Line" | Out-Null
  $r = Add-Para $doc "Re: Price list for the 2026 season" "Letter Body"
  $r.Font.Bold = $true; $r.ParagraphFormat.FirstLineIndent = 0
  Add-Para $doc "Dear Ms Petit," "Letter Body" | Out-Null
  $r = Add-Para $doc "Thank you for your enquiry of 4 February. We are delighted to confirm our prices for the 2026 season, which remain unchanged for all products ordered before 31 March 2026. Orders placed after that date will be charged at the new rates shown below." "Letter Body"
  $hl = Find-Range $doc "31 March 2026"
  $hl.HighlightColorIndex = 7   # wdYellow
  foreach ($line in @(@("Organic green tea, 250 g", "EUR 8.40"), @("Darjeeling first flush, 100 g", "EUR 12.90"), @("Ceramic teapot, 1 l", "EUR 34.00"))) {
    $p = Add-Para $doc ($line[0] + "`t" + $line[1]) "Letter Body"
    $p.ParagraphFormat.FirstLineIndent = 0
    $p.ParagraphFormat.LeftIndent = 18
    $p.ParagraphFormat.TabStops.Add(400, $TAB_RIGHT, $LEADER_DOTS) | Out-Null
  }
  $r = Add-Para $doc "Delivery is free for orders above EUR 500. Our 2nd delivery window opens on 1 May." "Letter Body"
  $sup = Find-Range $doc "2nd"
  $sup.SetRange($sup.Start + 1, $sup.End)
  $sup.Font.Superscript = $true
  $u = Find-Range $doc "free"
  $u.Font.Underline = 3   # wdUnderlineDouble
  $u.Font.Color = 192     # dark red (BGR)
  $r = Add-Para $doc "Payment terms. Payment is due within thirty days of the invoice date; late payments bear interest at the statutory rate. Please quote our reference on all correspondence." "Letter Body"
  $r.ParagraphFormat.FirstLineIndent = -36
  $r.ParagraphFormat.LeftIndent = 36
  Set-Bold $r "Payment terms."
  Add-Para $doc "We look forward to working with you again this year." "Letter Body" | Out-Null
  $doc.Content.InsertParagraphAfter()
  $doc.Paragraphs.Last.Range.InsertBreak($PAGE_BREAK)
  Add-Para $doc "Enclosure: general terms and conditions of sale (2 pages)." "Letter Body" | Out-Null
  $r = Add-Para $doc "Yours sincerely," "Letter Body"
  $r.ParagraphFormat.FirstLineIndent = 0
  Add-Para $doc "Tom Becker, Sales Director" "Reference Line" | Out-Null
  $doc.Sections.Item(1).PageSetup.DifferentFirstPageHeaderFooter = -1
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range
  $header.Text = "Litware SAS - 12 February 2026 - page "
  $header.Font.Size = 8
  $hr = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range
  $hr.Collapse(0)
  $doc.Fields.Add($hr, $FIELD_EMPTY, "PAGE", $false) | Out-Null
  Save-Doc $doc "05-business-letter.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 06: Price schedule (Phase 10): a long table over pages with a repeated header row, a banded
  # built-in table style, a category column merged down, a subtotal row merged across, a row
  # that may not break across pages, a nested table in a cell, and different column widths.
  if (Want "06") {
  $doc = New-Doc
  Add-Para $doc "PRICE SCHEDULE" $S_TITLE | Out-Null
  Add-Para $doc "Schedule 2 to the Supply Agreement. Prices are in EUR and exclude VAT." | Out-Null
  Add-Para $doc "" | Out-Null
  $categories = @("Hardware", "Software", "Services", "Support")
  # Amounts in the invariant culture: the same text whatever the generating machine's locale.
  $invariant = [Globalization.CultureInfo]::InvariantCulture
  $money = { param($value) $value.ToString("N2", $invariant) }
  $rows = @(, @("Category", "Item", "Unit", "Qty", "Price"))
  $n = 1
  foreach ($category in $categories) {
    $total = 0
    for ($i = 1; $i -le 9; $i++) {
      $rows += , @($category, "$category item $n", "each", [string]($i * 2), (& $money ($n * 37.5)))
      $total += $i * 2 * $n * 37.5
      $n++
    }
    $rows += , @("Subtotal $category", "", "", "", (& $money $total))
  }
  $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, $rows.Count, 5)
  # A banded built-in table style (WdBuiltinStyle -178: Word names it Medium List 1 - Accent 1).
  try { $table.Style = $doc.Styles.Item(-178) } catch { $table.Borders.Enable = $true }
  $table.ApplyStyleHeadingRows = $true
  $table.ApplyStyleRowBands = $true
  $table.ApplyStyleFirstColumn = $false
  for ($row = 1; $row -le $rows.Count; $row++) { for ($col = 1; $col -le 5; $col++) { $table.Cell($row, $col).Range.Text = $rows[$row - 1][$col - 1] } }
  $table.Rows.Item(1).HeadingFormat = -1
  $widths = @(70, 170, 50, 40, 70)
  for ($col = 1; $col -le 5; $col++) { $table.Columns.Item($col).Width = $widths[$col - 1] }
  # Rows can be addressed only before cells are merged down.
  # A tall row near the end of page 1 that may not break across pages: Word moves it whole.
  $tallRow = 38
  $table.Rows.Item($tallRow).AllowBreakAcrossPages = 0
  $table.Cell($tallRow, 2).Range.Text = $rows[$tallRow - 1][1] + " with a longer description: installation on every workstation in the north and south wings, licence keys for three years, the vendor's onboarding pack, two training sessions for the site staff, and a review visit after the first month of use, all delivered by the same engineer."
  # A nested table in a cell, after its caption paragraph: unit prices by volume.
  # (Tables.Add in a cell loses a row and lands before the caption: converted text does not.)
  $cell = $table.Cell(3, 2).Range
  $cell.Text = "Volume prices:" + [char]13 + "1-9`t37.50" + [char]13 + "10+`t33.00"
  $cell = $table.Cell(3, 2).Range
  $prices = $doc.Range($cell.Paragraphs.Item(2).Range.Start, $cell.Paragraphs.Item(3).Range.End - 1)
  $inner = $prices.ConvertToTable(1, 2, 2)   # wdSeparateByTabs
  $inner.Borders.Enable = $true
  # Bottom-up so earlier row numbers stay valid: subtotal rows merged across, categories down.
  for ($row = $rows.Count; $row -ge 2; $row--) {
    if ($rows[$row - 1][0] -like "Subtotal*") { $table.Cell($row, 1).Merge($table.Cell($row, 4)) }
  }
  $first = 2
  foreach ($category in $categories) {
    $table.Cell($first, 1).Merge($table.Cell($first + 8, 1))
    $table.Cell($first, 1).Range.Text = $category
    $first += 10
  }
  Add-Para $doc "The Supplier may revise these prices once a year with three months' notice." | Out-Null
  Save-Doc $doc "06-price-schedule.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 07: Picture report (Phase 10): inline pictures with and without alt text, floating pictures
  # wrapped square and top-and-bottom, and one behind the text.
  if (Want "07") {
  $doc = New-Doc
  # The paragraphs first, then the pictures by paragraph number: a range kept from Add-Para moves
  # as later paragraphs are added.
  $long = "The inspection covered the north and south wings, the plant room and the roof. Readings were taken at the same hour each day and logged by the site manager, who also recorded the weather, the occupancy of the building and any maintenance carried out during the period. "
  Add-Para $doc "Site inspection report" $S_TITLE | Out-Null                                  # 1
  Add-Para $doc "The chart below shows the monthly readings: " | Out-Null                     # 2
  Add-Para $doc "A second copy of the chart, as received, without a description: " | Out-Null # 3
  Add-Para $doc ($long * 3) | Out-Null                                                        # 4
  Add-Para $doc ($long * 2) | Out-Null                                                        # 5
  Add-Para $doc ($long * 2) | Out-Null                                                        # 6
  Add-Para $doc "End of report." | Out-Null                                                   # 7
  # Inline pictures at the end of their paragraph's text (before its mark).
  function At-End($n) { $r = $doc.Paragraphs.Item($n).Range; $r.MoveEnd(1, -1) | Out-Null; $r.Collapse(0); return $r }
  $shape = $doc.InlineShapes.AddPicture($chart, $false, $true, (At-End 2))
  $shape.AlternativeText = "Bar chart of monthly readings rising from 120 to 240"
  $doc.InlineShapes.AddPicture($chart, $false, $true, (At-End 3)) | Out-Null
  # Floating pictures: inserted inline at their paragraph's start and converted, the anchor locked
  # (Shapes.AddPicture re-anchors to whatever paragraph is near the position). WdWrapType: 0
  # square, 4 top and bottom, 5 behind text. Positions in points from the column (horizontally)
  # and the anchor paragraph (vertically).
  function Add-Float($n, $file, $left, $top, $width, $height, $wrap, $alt) {
    $at = $doc.Paragraphs.Item($n).Range
    $at.Collapse(1)   # wdCollapseStart
    $s = $doc.InlineShapes.AddPicture($file, $false, $true, $at).ConvertToShape()
    $s.LockAnchor = $true
    $s.WrapFormat.Type = $wrap
    $s.RelativeHorizontalPosition = 2   # wdRelativeHorizontalPositionColumn
    $s.RelativeVerticalPosition = 2     # wdRelativeVerticalPositionParagraph
    $s.Width = $width; $s.Height = $height; $s.Left = $left; $s.Top = $top
    $s.AlternativeText = $alt
  }
  Add-Float 4 $logo 300 0 160 40 0 "Northwind logo"
  Add-Float 5 $chart 0 20 240 140 4 "Chart of readings, placed between paragraphs"
  Add-Float 6 $logo 100 10 240 60 5 "Northwind logo as a watermark"
  # Word must have kept each where it was put.
  $expected = @{ "Northwind logo" = 4; "Chart of readings, placed between paragraphs" = 5; "Northwind logo as a watermark" = 6 }
  foreach ($s in $doc.Shapes) {
    $paragraph = $doc.Range(0, $s.Anchor.Start).Paragraphs.Count
    if ($s.Anchor.Start -eq $doc.Paragraphs.Item($paragraph).Range.End) { $paragraph++ }
    if ($paragraph -ne $expected[$s.AlternativeText]) { throw "07: '$($s.AlternativeText)' is anchored in paragraph $paragraph, not $($expected[$s.AlternativeText])" }
  }
  Save-Doc $doc "07-picture-report.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 08: Newsletter (Phase 11). Five sections: one column, two with a line between them (continuous,
  # so Word balances them), one column again (continuous), three of set widths with a column break
  # on a new page with its own header, and a landscape section starting on an odd page, which
  # leaves a blank page before it. Even and odd headers and footers, a different first page.
  if (Want "08") {
  Set-Author "Communications" "CO"
  $doc = New-Doc
  $story = "The warehouse team moved the last of the old racking out in the spring, and the new layout has already cut the distance walked on an average shift. Orders now leave the floor in the order the vans are loaded, which has shortened the morning queue at the gates and given drivers a clearer idea of when they will be away. "
  function Add-Section($type) {
    $doc.Content.InsertParagraphAfter()
    $doc.Paragraphs.Last.Range.InsertBreak($type)
  }
  Add-Para $doc "Northwind Quarterly" $S_TITLE | Out-Null
  Add-Para $doc "News from the depots, the fleet and the people who keep them running." $S_SUBTITLE | Out-Null
  Add-Para $doc $story | Out-Null
  Add-Section $SECTION_CONTINUOUS
  Add-Para $doc "From the depots" $S_H1 | Out-Null
  Add-Para $doc ($story * 2) | Out-Null
  Add-Para $doc $story | Out-Null
  Add-Section $SECTION_CONTINUOUS
  Add-Para $doc "A word from the managing director" $S_H1 | Out-Null
  # Long enough to reach page 2, so the fleet section is on odd page 3 and its header is printed.
  Add-Para $doc ($story * 8) | Out-Null
  Add-Section $SECTION_NEXT_PAGE
  Add-Para $doc "Around the fleet" $S_H1 | Out-Null
  foreach ($n in 1..2) { Add-Para $doc ($story * 3) | Out-Null }
  $third = Add-Para $doc ($story * 3)
  $third.Collapse(1)
  $third.InsertBreak($COLUMN_BREAK)
  Add-Section $SECTION_ODD_PAGE
  Add-Para $doc "The year in figures" $S_H1 | Out-Null
  Add-Para $doc ($story * 2) | Out-Null
  $doc.Sections.Item(2).PageSetup.TextColumns.SetCount(2)
  $doc.Sections.Item(2).PageSetup.TextColumns.LineBetween = -1
  $columns = $doc.Sections.Item(4).PageSetup.TextColumns
  $columns.SetCount(3)
  $columns.EvenlySpaced = 0
  # The narrow ones first: Word refuses a total wider than the text at every step.
  $columns.Item(1).SpaceAfter = 18; $columns.Item(2).SpaceAfter = 18
  $columns.Item(2).Width = 100; $columns.Item(3).Width = 115.3
  $columns.Item(1).Width = 200
  $doc.Sections.Item(5).PageSetup.Orientation = $ORIENT_LANDSCAPE
  $doc.PageSetup.OddAndEvenPagesHeaderFooter = -1
  $doc.Sections.Item(1).PageSetup.DifferentFirstPageHeaderFooter = -1
  $first = $doc.Sections.Item(1)
  $first.Headers.Item($HF_FIRST).Range.Text = "Northwind Quarterly - first page"
  $first.Headers.Item($HF_PRIMARY).Range.Text = "Northwind Quarterly - odd page"
  $first.Headers.Item($HF_EVEN).Range.Text = "Northwind Quarterly - even page"
  $first.Footers.Item($HF_EVEN).Range.Text = "Even page footer"
  $fleet = $doc.Sections.Item(4).Headers.Item($HF_PRIMARY)
  $fleet.LinkToPrevious = $false
  $fleet.Range.Text = "Around the fleet"
  $r = $first.Footers.Item($HF_PRIMARY).Range
  $r.Text = "Page "
  $r.Collapse(0)
  $doc.Fields.Add($r, $FIELD_EMPTY, "PAGE", $false) | Out-Null
  Save-Doc $doc "08-newsletter.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 09: Technical memo (Phase 11). Footnotes (one continuing on the next page), endnotes,
  # bookmarks with REF and PAGEREF to them, a locked date field (Word recomputes an unlocked one
  # whenever it opens the file, so its reference data would change daily), numbered figures (SEQ).
  if (Want "09") {
  Set-Author "Engineering" "EN"
  $doc = New-Doc
  $long = "Each pump was run at its rated speed for an hour before the readings were taken, and the bearings were checked again once it had cooled. The figures below are the mean of three runs on different days, with the same operator and the same instruments, calibrated at the start of the week. "
  function Add-Note($collection, [string]$after, [string]$text) {
    $at = Find-Range $doc $after
    $at.Collapse(0)
    $collection.Add($at, $missing, $text) | Out-Null
  }
  function Add-Field([string]$after, [string]$code) {
    $at = Find-Range $doc $after
    $at.Collapse(0)
    $doc.Fields.Add($at, $FIELD_EMPTY, $code, $false) | Out-Null
  }
  Add-Para $doc "Pump test memo" $S_TITLE | Out-Null
  Add-Para $doc "Issued on " | Out-Null
  Add-Para $doc "Method" $S_H1 | Out-Null
  $method = Add-Para $doc "The test followed the agreed procedure."
  Add-Para $doc ($long * 5) | Out-Null
  Add-Para $doc ($long * 4) | Out-Null
  Add-Para $doc ($long * 2) | Out-Null
  Add-Para $doc "The rig is described in the maintenance file." | Out-Null
  Add-Para $doc "Results" $S_H1 | Out-Null
  $result = Add-Para $doc "Peak efficiency was 81 percent at the design flow."
  $doc.Bookmarks.Add("PeakEfficiency", $doc.Range($result.Start, $result.Start + "Peak efficiency was 81 percent".Length)) | Out-Null
  Add-Para $doc "Figure : efficiency against flow" $S_CAPTION | Out-Null
  Add-Para $doc "Figure : power against flow" $S_CAPTION | Out-Null
  Add-Para $doc "Conclusions" $S_H1 | Out-Null
  Add-Para $doc "As stated on page : " | Out-Null
  Add-Para $doc ($long * 2) | Out-Null
  Add-Field "Issued on " "DATE \@ ""d MMMM yyyy"""
  $date = $doc.Fields.Item(1)
  $date.Result.Text = "3 March 2026"
  $date.Locked = $true
  Add-Field "As stated on page : " "REF PeakEfficiency \h"
  Add-Field "As stated on page " "PAGEREF PeakEfficiency \h"
  foreach ($caption in @("Figure : efficiency", "Figure : power")) {
    $at = Find-Range $doc $caption
    $at.SetRange($at.Start + "Figure ".Length, $at.Start + "Figure ".Length)
    $doc.Fields.Add($at, $FIELD_EMPTY, "SEQ Figure \* ARABIC", $false) | Out-Null
  }
  Add-Note $doc.Footnotes "agreed procedure" "Procedure P-14, issue 3."
  Add-Note $doc.Footnotes "maintenance file" (("The rig was rebuilt in January: new pipework, a larger reservoir and a recalibrated flow meter, whose certificate is kept with the file. " * 45).Trim())
  Add-Note $doc.Endnotes "design flow" "Design flow is 40 litres per second."
  Add-Note $doc.Endnotes "Peak efficiency was 81 percent" "Measured at the coupling."
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range
  $header.Text = "Pump test memo, page "
  $header.Collapse(0)
  $doc.Fields.Add($header, $FIELD_EMPTY, "PAGE", $false) | Out-Null
  Save-Doc $doc "09-pump-test-memo.docx"
  }
  # ---------------------------------------------------------------------------------------
  # 10: Design review memo (Phase 32). A page color, a page border (double line from the page's
  # edge), Word's CONFIDENTIAL 1 watermark from its gallery, a paragraph with a bottom border and
  # shading, a boxed paragraph, line numbers every fifth line (Word's automation refuses
  # SuppressLineNumbers: unit tests cover it).
  if (Want "10") {
  Set-Author "Design" "DS"
  $doc = New-Doc
  $text = "The new layout keeps the margins of the previous issue and moves the summary to the first page, where readers look for it first. Figures follow the text they illustrate. "
  Add-Para $doc "Design review memo" $S_TITLE | Out-Null
  $ruled = Add-Para $doc "Summary of the changes agreed at the review."
  $ruled.Borders.Item(-3).LineStyle = 1        # wdBorderBottom, wdLineStyleSingle
  $ruled.Borders.Item(-3).LineWidth = 6        # wdLineWidth075pt
  $ruled.Shading.BackgroundPatternColor = $COLOR_LIGHT_GRAY
  Add-Para $doc ($text * 4) | Out-Null
  $boxed = Add-Para $doc "Decision: the summary moves to page one from the next issue."
  $boxed.Borders.Enable = $true
  Add-Para $doc ($text * 3) | Out-Null
  Add-Para $doc "Reviewed by the editorial board." | Out-Null
  Add-Para $doc ($text * 2) | Out-Null
  # Page color: Design > Page Color (a pale blue).
  $doc.Background.Fill.ForeColor.RGB = 16247773   # RGB(221, 235, 247) as BGR
  $doc.Background.Fill.Visible = -1
  $doc.Background.Fill.Solid()
  # Page border: a double line 24 pt from the page's edge, on every page.
  $borders = $doc.Sections.Item(1).Borders
  $borders.DistanceFrom = 1                       # wdBorderDistanceFromPageEdge
  foreach ($side in @(-1, -2, -3, -4)) {          # top, left, bottom, right
    $b = $borders.Item($side)
    $b.LineStyle = 7                              # wdLineStyleDouble
    $b.LineWidth = 6
    $b.Color = 10498160                           # RGB(112, 48, 160) as BGR
  }
  $borders.DistanceFromTop = 24; $borders.DistanceFromBottom = 24
  $borders.DistanceFromLeft = 24; $borders.DistanceFromRight = 24
  # Line numbers: every fifth line, continuous.
  $numbering = $doc.Sections.Item(1).PageSetup.LineNumbering
  $numbering.Active = $true
  $numbering.CountBy = 5
  $numbering.RestartMode = 2                      # wdRestartContinuous
  # Watermark: CONFIDENTIAL 1 from Word's gallery (building blocks, type 8), in the header.
  $word.Templates.LoadBuildingBlocks()
  $mark = $null
  foreach ($t in $word.Templates) {
    if ($mark) { break }
    try { $type = $t.BuildingBlockTypes.Item(8) } catch { continue }
    for ($c = 1; $c -le $type.Categories.Count -and -not $mark; $c++) {
      $cat = $type.Categories.Item($c)
      for ($i = 1; $i -le $cat.BuildingBlocks.Count; $i++) {
        if ($cat.BuildingBlocks.Item($i).Name -eq "CONFIDENTIAL 1") { $mark = $cat.BuildingBlocks.Item($i); break }
      }
    }
  }
  if (-not $mark) { throw "Word's CONFIDENTIAL 1 watermark is not in its building blocks" }
  $mark.Insert($doc.Sections.Item(1).Headers.Item($HF_PRIMARY).Range, $true) | Out-Null
  # Shown in Print Layout, as Design > Page Color turns it on (w:displayBackgroundShape).
  $doc.ActiveWindow.View.DisplayBackgrounds = $true
  Save-Doc $doc "10-design-memo.docx"
  }
  # ---------------------------------------------------------------------------------------
  # 11: Text box flyer (Phase 33). Text boxes (DrawingML with Word's VML fallback): one wrapped
  # square with a fill and an outline holding two paragraphs, a pull quote between paragraphs
  # (top and bottom), one in front of the text fixed on the page, one in the header; pictures
  # wrapped tight and through. WdWrapType: 0 square, 1 tight, 2 through, 3 in front, 4 top and
  # bottom.
  if (Want "11") {
  Set-Author "Events" "EV"
  $doc = New-Doc
  $long = "The open day starts at ten with a tour of the workshops, followed by short talks from the teams that run them. Visitors can try the tools, ask about the courses and meet the people who teach them. Lunch is served in the hall from half past twelve. "
  Add-Para $doc "Northwind open day" $S_TITLE | Out-Null                      # 1
  Add-Para $doc ($long * 3) | Out-Null                                         # 2
  Add-Para $doc ($long * 2) | Out-Null                                         # 3
  Add-Para $doc ($long * 3) | Out-Null                                         # 4
  Add-Para $doc ($long * 3) | Out-Null                                         # 5
  Add-Para $doc "See you there." | Out-Null                                    # 6
  # A shape anchored in paragraph $n, positioned from the column and the paragraph (points).
  function Anchor-At($s, $left, $top) {
    $s.LockAnchor = $true
    $s.RelativeHorizontalPosition = 2   # wdRelativeHorizontalPositionColumn
    $s.RelativeVerticalPosition = 2     # wdRelativeVerticalPositionParagraph
    $s.Left = $left; $s.Top = $top
  }
  function Add-Box($n, $left, $top, $width, $height, $wrap) {
    $at = $doc.Paragraphs.Item($n).Range
    $at.Collapse(1)
    $s = $doc.Shapes.AddTextbox(1, $left, $top, $width, $height, $at)
    $s.WrapFormat.Type = $wrap
    Anchor-At $s $left $top
    return $s
  }
  $box = Add-Box 2 280 0 170 110 0
  $box.TextFrame.TextRange.Text = "Programme"
  $box.TextFrame.TextRange.InsertParagraphAfter()
  $box.TextFrame.TextRange.InsertAfter("Workshops, talks and a lunch for every visitor.")
  $box.TextFrame.TextRange.Paragraphs.Item(1).Range.Font.Bold = $true
  $box.Fill.ForeColor.RGB = 15921906          # RGB(242, 242, 242) as BGR
  $box.Line.ForeColor.RGB = $COLOR_DARK_BLUE
  $box.Line.Weight = 1.5
  $box.AlternativeText = "Programme box"
  $quote = Add-Box 3 40 20 360 50 4
  $quote.TextFrame.TextRange.Text = "Everyone is welcome: bring a friend."
  $quote.TextFrame.TextRange.ParagraphFormat.Alignment = $ALIGN_CENTER
  $quote.TextFrame.TextRange.Font.Italic = $true
  $quote.Line.Visible = $false
  $quote.AlternativeText = "Pull quote"
  $front = Add-Box 4 0 0 120 40 3
  $front.TextFrame.TextRange.Text = "Free entry"
  $front.RelativeHorizontalPosition = 1        # wdRelativeHorizontalPositionPage
  $front.RelativeVerticalPosition = 1          # wdRelativeVerticalPositionPage
  $front.Left = 400; $front.Top = 760
  $front.Fill.ForeColor.RGB = 10079487         # RGB(255, 204, 153) as BGR
  $front.AlternativeText = "Free entry badge"
  # Pictures wrapped tight and through, converted from inline at their paragraph's start.
  function Add-Wrapped($n, $file, $left, $top, $width, $height, $wrap, $alt) {
    $at = $doc.Paragraphs.Item($n).Range
    $at.Collapse(1)
    $s = $doc.InlineShapes.AddPicture($file, $false, $true, $at).ConvertToShape()
    $s.LockAspectRatio = 0
    $s.Width = $width; $s.Height = $height
    $s.WrapFormat.Type = $wrap
    Anchor-At $s $left $top
    $s.AlternativeText = $alt
  }
  Add-Wrapped 4 $logo 0 10 160 40 1 "Northwind logo, wrapped tight"
  Add-Wrapped 5 $chart 300 0 150 90 2 "Chart of visitors, wrapped through"
  # A text box in the header, in front of the text, from the page's corner.
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY)
  $header.Range.Text = "Northwind Training Centre"
  $hbox = $header.Shapes.AddTextbox(1, 400, 30, 140, 28, $header.Range)
  $hbox.TextFrame.TextRange.Text = "Saturday 14 March"
  $hbox.WrapFormat.Type = 3
  $hbox.RelativeHorizontalPosition = 1
  $hbox.RelativeVerticalPosition = 1
  $hbox.Left = 400; $hbox.Top = 30
  $hbox.AlternativeText = "Date box"
  # Word must have kept each where it was put (points from the column and the paragraph).
  foreach ($s in $doc.Shapes) {
    if ($s.RelativeVerticalPosition -ne 2) { continue }
    $want = @{ "Programme box" = @(280, 0); "Pull quote" = @(40, 20); "Northwind logo, wrapped tight" = @(0, 10); "Chart of visitors, wrapped through" = @(300, 0) }[$s.AlternativeText]
    if ([math]::Abs($s.Left - $want[0]) -gt 0.5 -or [math]::Abs($s.Top - $want[1]) -gt 0.5) { throw "11: '$($s.AlternativeText)' is at $($s.Left), $($s.Top), not $($want -join ', ')" }
  }
  Save-Doc $doc "11-text-box-flyer.docx"
  }
  # ---------------------------------------------------------------------------------------
  # 12: Shapes poster (Phase 34). Word's AutoShapes in front of the text, fixed on the page in
  # a grid (MsoAutoShapeType: the preset geometries Foli draws), then shapes that test the rest:
  # an adjusted rounded rectangle, flipped triangles, a gradient, a dashed outline,
  # lines with arrows, a freeform (custom geometry), a rounded rectangle holding text, a hexagon
  # wrapped square beside body text, a line in the header.
  if (Want "12") {
  Set-Author "Design" "DS"
  $doc = New-Doc
  $long = "The shapes below are Word's own, drawn by Word in this file. Each sits on the page where it was put, in front of the text, so the words around them do not move them. "
  Add-Para $doc "Shapes poster" $S_TITLE | Out-Null                           # 1
  Add-Para $doc $long | Out-Null                                               # 2
  $doc.Paragraphs.Last.Range.InsertParagraphAfter()
  $doc.Paragraphs.Last.Range.InsertBreak($PAGE_BREAK)                          # 3
  Add-Para $doc "More shapes" $S_H1 | Out-Null                                 # 4
  Add-Para $doc ($long * 3) | Out-Null                                         # 5
  Add-Para $doc ($long * 3) | Out-Null                                         # 6
  $first = $doc.Paragraphs.Item(2).Range
  $second = $doc.Paragraphs.Item(5).Range
  $names = @{}
  function Add-At($anchor, $type, $left, $top, $width, $height, $alt) {
    $at = $anchor.Duplicate
    $at.Collapse(1)
    $s = $doc.Shapes.AddShape($type, $left, $top, $width, $height, $at)
    $s.WrapFormat.Type = 3                     # in front of the text
    $s.LockAnchor = $true
    $s.RelativeHorizontalPosition = 1          # wdRelativeHorizontalPositionPage
    $s.RelativeVerticalPosition = 1            # wdRelativeVerticalPositionPage
    $s.Left = [single]$left; $s.Top = [single]$top
    $s.AlternativeText = $alt
    return $s
  }
  # Page 1: a grid of presets, 4 to a row, 80 by 56 points, from (90, 170).
  $grid = @(1, 5, 9, 7, 8, 2, 3, 4, 12, 10, 6, 11, 13, 14, 18, 28, 33, 34, 35, 36, 37, 39, 51, 52, 92, 91, 21, 22, 105, 106, 107, 16)
  for ($i = 0; $i -lt $grid.Count; $i++) {
    $left = 90 + ($i % 4) * 110
    $top = 170 + [int][math]::Floor($i / 4) * 78
    Add-At $first $grid[$i] $left $top 80 56 "Preset $($grid[$i])" | Out-Null
  }
  # Page 2, below its text: what the presets' look can be.
  $round = Add-At $second 5 90 480 100 60 "Rounded rectangle, adjusted"
  $round.Adjustments.Item(1) = 0.35
  # Word 16's automation leaves a shape's Rotation at 0 whatever it is set to: turned shapes are
  # checked by the round trip (`shape-roundtrip.mjs`), where Foli turns one and Word reads it.
  Add-At $second 1 240 480 100 60 "Rectangle" | Out-Null
  $flipped = Add-At $second 8 390 480 80 60 "Right triangle flipped"
  $flipped.Flip(0)                            # msoFlipHorizontal
  $flipped.Flip(1)                            # msoFlipVertical
  $gradient = Add-At $second 1 90 570 100 60 "Gradient rectangle"
  $gradient.Fill.TwoColorGradient(1, 1)       # msoGradientHorizontal, variant 1
  $gradient.Fill.ForeColor.RGB = 12419407     # RGB(79, 129, 189) as BGR
  $gradient.Fill.BackColor.RGB = 16777215
  $dashed = Add-At $second 9 240 570 100 60 "Dashed oval, no fill"
  $dashed.Fill.Visible = $false
  $dashed.Line.DashStyle = 4                  # msoLineDash
  $dashed.Line.Weight = 2
  $dashed.Line.ForeColor.RGB = 255            # red
  $text = Add-At $second 5 390 570 120 60 "Rounded rectangle with text"
  $text.TextFrame.TextRange.Text = "Open day"
  $text.TextFrame.TextRange.ParagraphFormat.Alignment = $ALIGN_CENTER
  $at = $second.Duplicate; $at.Collapse(1)
  $line = $doc.Shapes.AddLine(90, 680, 250, 680, $at)
  $line.Line.EndArrowheadStyle = 2           # msoArrowheadTriangle
  $line.Line.Weight = 1.5
  $line.AlternativeText = "Line with an arrow"
  $line.WrapFormat.Type = 3; $line.RelativeHorizontalPosition = 1; $line.RelativeVerticalPosition = 1
  $line.Left = 90; $line.Top = 680
  $both = $doc.Shapes.AddLine(90, 710, 250, 750, $at)
  $both.Line.BeginArrowheadStyle = 3         # msoArrowheadOpen
  $both.Line.EndArrowheadStyle = 5           # msoArrowheadOval
  $both.Line.DashStyle = 3                   # msoLineRoundDot
  $both.AlternativeText = "Line with two ends"
  $both.WrapFormat.Type = 3; $both.RelativeHorizontalPosition = 1; $both.RelativeVerticalPosition = 1
  $both.Left = 90; $both.Top = 710
  $free = $doc.Shapes.BuildFreeform(0, 90, 400)   # msoEditingAuto
  $free.AddNodes(0, 0, 160, 380)            # msoSegmentLine, msoEditingAuto
  $free.AddNodes(1, 0, 200, 460)            # msoSegmentCurve
  $free.AddNodes(0, 0, 110, 470)
  $free.AddNodes(0, 0, 90, 400)
  $shape = $free.ConvertToShape($at)
  $shape.AlternativeText = "Freeform"
  $shape.WrapFormat.Type = 3; $shape.RelativeHorizontalPosition = 1; $shape.RelativeVerticalPosition = 1
  $shape.Left = 300; $shape.Top = 660
  # A hexagon wrapped square beside the body text, from the column and its paragraph.
  $hexAt = $doc.Paragraphs.Item(6).Range; $hexAt.Collapse(1)
  $hex = $doc.Shapes.AddShape(10, 300, 10, 110, 80, $hexAt)
  $hex.WrapFormat.Type = 0
  $hex.LockAnchor = $true
  $hex.RelativeHorizontalPosition = 2; $hex.RelativeVerticalPosition = 2
  $hex.Left = 300; $hex.Top = 10
  $hex.AlternativeText = "Hexagon wrapped square"
  # A line under the header's text.
  $header = $doc.Sections.Item(1).Headers.Item($HF_PRIMARY)
  $header.Range.Text = "Northwind Design"
  $hline = $header.Shapes.AddLine(72, 60, 523, 60, $header.Range)
  $hline.Line.ForeColor.RGB = $COLOR_DARK_BLUE
  $hline.Line.Weight = 2
  $hline.AlternativeText = "Header rule"
  Save-Doc $doc "12-shapes-poster.docx"
  }

  # ---------------------------------------------------------------- 13: equations (Phase 35)
  if (Want "13") {
  Set-Author "Maths" "MA"
  $doc = New-Doc
  # Each display equation typed in Word's linear format (UnicodeMath) and built up by Word.
  $c = { param([int]$code) [string][char]$code }
  $eqs = @(
    ("x=(-b" + (& $c 0x00B1) + (& $c 0x221A) + "(b^2-4ac))/2a"),
    ((& $c 0x2211) + "_(k=1)^n" + (& $c 0x2592) + "k=(n(n+1))/2"),
    ((& $c 0x222B) + "_0^" + (& $c 0x221E) + (& $c 0x2592) + "e^(-x^2) dx=" + (& $c 0x221A) + (& $c 0x03C0) + "/2"),
    ("lim_(n" + (& $c 0x2192) + (& $c 0x221E) + ") " + (& $c 0x2592) + "(1+1/n)^n=e"),
    ("[" + (& $c 0x25A0) + "(a&b@c&d)]"),
    ("f(x)={" + (& $c 0x25A0) + "(x&x" + (& $c 0x2265) + "0@-x&x<0)" + (& $c 0x2524)),
    ("(n" + (& $c 0x00A6) + "k)"),
    ((& $c 0x221A) + "(3&x+1)"),
    ("sin^2" + (& $c 0x2061) + (& $c 0x03B8) + "+cos^2" + (& $c 0x2061) + (& $c 0x03B8) + "=1"),
    ("|x|+a_i^2")
  )
  $inline = "The sides of a right triangle give a^2+b^2=c^2, as Pythagoras showed."
  $all = @("Equations") + $eqs + @($inline)
  $doc.Content.Text = ($all -join "`r")
  $doc.Paragraphs.Item(1).Style = $doc.Styles.Item($S_TITLE)
  # From the end: building one up does not move the paragraphs before it.
  for ($i = $doc.Paragraphs.Count; $i -ge 2; $i--) {
    $r = $doc.Paragraphs.Item($i).Range
    $r.MoveEnd(1, -1) | Out-Null
    if ($i -eq $doc.Paragraphs.Count) {
      $at = $r.Text.IndexOf("a^2")
      $r.SetRange($r.Start + $at, $r.Start + $at + 11)
    }
    $math = $doc.OMaths.Add($r)
    $math.OMaths.Item(1).BuildUp()
  }
  Save-Doc $doc "13-equations.docx"
  }

  # ---------------------------------------------------------------- 14: charts and SmartArt (Phase 40)
  if (Want "14") {
  Set-Author "Analyst" "AN"
  $doc = New-Doc
  # The text first: a title, a heading, four paragraphs for the charts (3-6), a page break.
  Add-Para $doc "Charts and SmartArt" $S_TITLE | Out-Null                      # 1
  Add-Para $doc "Charts" $S_H1 | Out-Null                                      # 2
  for ($i = 0; $i -lt 4; $i++) { Add-Para $doc "-" | Out-Null }                # 3-6
  # Each chart Word's own, from its sample data (Excel's embedded workbook), 205 by 140 points,
  # two to a paragraph (its "-" replaced). XlChartType: 51 clustered column, 57 clustered bar,
  # 65 line with markers, 5 pie, 76 stacked area, -4169 scatter, -4120 doughnut, -4151 radar
  # (drawn by Foli as a placeholder).
  function Add-Chart([int]$paragraph, $type, [string]$title, [string]$alt) {
    $r = $doc.Paragraphs.Item($paragraph).Range
    $r.MoveEnd(1, -1) | Out-Null
    $r.Collapse(0)
    Log "chart $type"
    $s = $doc.InlineShapes.AddChart2(-1, $type, $r)
    $s.Width = 205; $s.Height = 140
    $chart = $s.Chart
    if ($title) { $chart.HasTitle = $true; $chart.ChartTitle.Text = $title }
    if ($alt) { $s.AlternativeText = $alt }
    try { $chart.ChartData.Workbook.Close() } catch {}
    return $chart
  }
  $charts = @(
    @(3, 51, "Sales by quarter", "Column chart of three series over four categories"),
    @(3, 57, "", ""),
    @(4, 65, "Visitors", ""),
    @(4, 5, "", "Pie chart of sales"),
    @(5, 76, "Stacked area", ""),
    @(5, -4169, "", ""),
    @(6, -4120, "Doughnut", ""),
    @(6, -4151, "Radar", "")
  )
  foreach ($c in $charts) {
    $chart = Add-Chart $c[0] $c[1] $c[2] $c[3]
    if ($c[1] -eq 5) { $chart.ApplyDataLabels() }
    # A space between the paragraph's two charts.
    $r = $doc.Paragraphs.Item($c[0]).Range
    if ($r.InlineShapes.Count -eq 1) { $r.MoveEnd(1, -1) | Out-Null; $r.Collapse(0); $r.InsertAfter(" ") }
  }
  for ($i = 3; $i -le 6; $i++) {
    $dash = $doc.Paragraphs.Item($i).Range
    $dash.SetRange($dash.Start, $dash.Start + 1)
    if ($dash.Text -eq "-") { $dash.Delete() | Out-Null }
  }
  $doc.Paragraphs.Item(6).Range.InsertParagraphAfter()
  $doc.Paragraphs.Last.Range.InsertBreak($PAGE_BREAK)
  Add-Para $doc "SmartArt" $S_H1 | Out-Null
  Add-Para $doc "A stacked column chart floats on the right of this paragraph, wrapped square, and the text runs beside it as Word lays it out. The SmartArt graphics below are Word's own: their shapes are drawn from the drawing Word cached in the file." | Out-Null
  $at = $doc.Paragraphs.Last.Range; $at.Collapse(1)
  $float = $doc.Shapes.AddChart2(-1, 52, 300, 0, 180, 130, $at)
  $float.WrapFormat.Type = 0
  $float.RelativeHorizontalPosition = 0; $float.RelativeVerticalPosition = 2
  $float.Left = 280; $float.Top = 0
  $float.AlternativeText = "Stacked column chart, floating"
  try { $float.Chart.ChartData.Workbook.Close() } catch {}
  # SmartArt: Basic Process, Hierarchy, Basic Cycle, Vertical Bullet List, each with its text.
  function Add-SmartArt([string]$id, [string[]]$texts, [single]$height, [string]$alt) {
    $doc.Content.InsertParagraphAfter()
    $r = $doc.Paragraphs.Last.Range
    $layout = $null
    foreach ($l in $word.SmartArtLayouts) { if ($l.Id -like "*/layout/$id") { $layout = $l; break } }
    if (-not $layout) { throw "No SmartArt layout $id" }
    Log "smartart $id"
    $s = $doc.InlineShapes.AddSmartArt($layout, $r)
    $s.Width = 440; $s.Height = $height
    $nodes = $s.SmartArt.AllNodes
    for ($i = 1; $i -le [Math]::Min($nodes.Count, $texts.Count); $i++) {
      $nodes.Item($i).TextFrame2.TextRange.Text = $texts[$i - 1]
    }
    if ($alt) { $s.AlternativeText = $alt }
  }
  Add-SmartArt "process1" @("Plan", "Build", "Ship") 70 "Basic process: plan, build, ship"
  Add-SmartArt "hierarchy1" @("Board", "Sales", "North", "South", "Operations", "Plant") 140 ""
  Add-SmartArt "cycle2" @("Read", "Write", "Review", "Publish", "Learn") 150 ""
  Add-SmartArt "vList2" @("Charts", "Drawn from their cached values", "SmartArt", "Drawn from its cached shapes") 110 ""
  Save-Doc $doc "14-charts-smartart.docx"
  }

  # ---------------------------------------------------------------------------------------
  # 15: Wide tables (Phase 47, issue #447): tables with more columns, or wider ones, than the
  # page has room for. Word saves an autofit table at the widths it fitted it to; the tables
  # whose widths "another program" wrote (columns wider than the page) are put back to those
  # after Word saved the file (Set-WideGrid): Word fits them again each time it opens it.
  if (Want "15") {
  $doc = New-Doc
  $doc.Styles.Item($S_NORMAL).Font.Name = "Arial"
  $doc.Styles.Item($S_NORMAL).Font.Size = 9
  $doc.Styles.Item($S_NORMAL).ParagraphFormat.SpaceAfter = 0
  $doc.Styles.Item($S_NORMAL).ParagraphFormat.LineSpacingRule = 0
  # A table of $rows (arrays of texts) after the caption, its borders single 1/2 pt lines.
  function Add-Wide([string]$caption, $rows) {
    Add-Para $doc "" | Out-Null
    Add-Para $doc $caption | Out-Null
    Add-Para $doc (($rows | ForEach-Object { $_ -join "`t" }) -join "`r") | Out-Null
    $last = $doc.Paragraphs.Count
    $range = $doc.Range($doc.Paragraphs.Item($last - $rows.Count + 1).Range.Start, $doc.Content.End)
    $table = $range.ConvertToTable(1, $rows.Count, $rows[0].Count)
    $table.Borders.Enable = $true
    $table.Rows.Item(1).Range.Font.Bold = $true
    $doc.Content.InsertParagraphAfter()
    return $table
  }
  # A header row and $count rows of figures: a label, then one figure a column.
  function Figures([int]$columns, [int]$count, [double]$step) {
    $invariant = [Globalization.CultureInfo]::InvariantCulture
    $rows = @(, (@("Site") + @(1..($columns - 1) | ForEach-Object { "M$_" })))
    for ($r = 1; $r -le $count; $r++) {
      $rows += , (@("North $r") + @(1..($columns - 1) | ForEach-Object { ($step * $r + $_ * 7.25).ToString("N2", $invariant) }))
    }
    return , $rows
  }
  $note = "Delivered by the site team within thirty days of the order date"
  $short = @("Item", $note, "12,345.00", $note, "9")
  Add-Para $doc "Wide tables" $S_TITLE | Out-Null
  $t = Add-Wide "1. Figures in 20 columns, autofit, as Word saves them." (Figures 20 2 1234.5)
  $t.AllowAutoFit = $true
  $t = Add-Wide "2. The same figures, their columns saved wider than the page by another program." (Figures 20 2 1234.5)
  $t.AllowAutoFit = $true
  $t = Add-Wide "3. Text and figures in columns saved wider than the page: the text wraps." @($short, $short)
  $t.AllowAutoFit = $true
  $t = Add-Wide "4. Fixed columns, wider than the page." (Figures 14 1 1234.5)
  $t.AllowAutoFit = $false
  foreach ($column in $t.Columns) { $column.Width = 45 }
  $t = Add-Wide "5. Preferred widths in percent: the table 100 %, its columns 10, 30, 15, 35 and 10 %." @($short, $short)
  $t.AllowAutoFit = $true
  $t.PreferredWidthType = 2; $t.PreferredWidth = 100
  $shares = @(10, 30, 15, 35, 10)
  for ($c = 1; $c -le 5; $c++) { $t.Columns.Item($c).PreferredWidthType = 2; $t.Columns.Item($c).PreferredWidth = $shares[$c - 1] }
  $t = Add-Wide "6. A preferred width of its own wider than the page, autofit." (Figures 12 1 1234.5)
  $t.AllowAutoFit = $true
  $t.PreferredWidthType = 3; $t.PreferredWidth = 600
  # Nested: the second cell's text made a table of 12 columns.
  $t = Add-Wide "7. Figures in 12 columns, nested in a cell." @(, @("Nested", "here"))
  $t.AllowAutoFit = $true
  $cell = $t.Cell(1, 2).Range
  $inner = Figures 12 1 1234.5
  $cell.Text = "Figures:" + [char]13 + (($inner | ForEach-Object { $_ -join "`t" }) -join [string][char]13)
  $cell = $t.Cell(1, 2).Range
  $figures = $doc.Range($cell.Paragraphs.Item(2).Range.Start, $cell.Paragraphs.Item(3).Range.End - 1)
  $nested = $figures.ConvertToTable(1, 2, 12)
  $nested.Borders.Enable = $true
  $nested.AllowAutoFit = $true
  Add-Para $doc "End of the tables." | Out-Null
  Save-Doc $doc "15-wide-tables.docx"
  # Tables 2, 3 and the one nested in 7, as a program that fits nothing writes them.
  Set-WideGrid ([string](Join-Path $out "15-wide-tables.docx")) @{
    1 = @(1..20 | ForEach-Object { 800 })
    2 = @(500, 6000, 2000, 5000, 500)
    7 = @(1..12 | ForEach-Object { 800 })
  }
  }
}
finally {
  # Each step on its own: one failing must not keep Word running or the others from running. The
  # saved-settings file is removed only once the settings are back.
  if ($null -ne $savedUser) {
    try {
      $word.UserName = $savedUser
      $word.UserInitials = $savedInitials
      $word.Options.UseLocalUserInfo = $savedUseLocal
      Remove-Item $userFile -ErrorAction SilentlyContinue
    } catch { Write-Warning "Could not restore Word's user settings: $_ (the next run restores them)" }
  }
  if ($addedCaptionLabel) {
    try { $word.CaptionLabels.Item("Table").Delete() } catch { Write-Warning "Could not remove the caption label 'Table': $_" }
  }
  try { foreach ($d in @($word.Documents)) { $d.Close(0) } } catch {}
  try { $word.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
