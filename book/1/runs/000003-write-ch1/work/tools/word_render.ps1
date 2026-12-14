param([string]$InDocx, [string]$OutDocx, [string]$OutPdf, [string]$Edit = "")
$ErrorActionPreference = "Stop"
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open($InDocx, $false, $true)   # ConfirmConversions=false, ReadOnly=true
  if ($Edit -eq "insert") {
    # simulate an author edit inside Word: long paragraph + new footnote at start of chapter A body
    $p = $null
    foreach ($para in $d.Paragraphs) { if ($para.Range.Text -like "*פסקת פתיחה*") { $p = $para; break } }
    $r = $p.Range; $r.Collapse(1)
    $r.InsertBefore(("פסקה שהוכנסה ידנית ב־Word לבדיקת עימוד מחדש. " * 12) + "`r")
    $r2 = $d.Paragraphs.Item($d.Range(0, $r.End).Paragraphs.Count).Range
    $r3 = $d.Range($r.Start + 20, $r.Start + 20)
    $fn = $d.Footnotes.Add($r3)
    $fn.Range.Text = "הערה שנוספה ידנית ב־Word."
  }
  for ($i = 0; $i -lt 3; $i++) { [void]$d.Fields.Update(); foreach ($toc in $d.TablesOfContents) { [void]$toc.Update() }; $d.Repaginate() }
  $d.SaveAs2($OutDocx, 16)
  # ExportAsFixedFormat(OutputFileName, ExportFormat=17 PDF, OpenAfterExport, OptimizeFor=0 print, Range=0 all, From, To, Item=0 content, IncludeDocProps, KeepIRM, CreateBookmarks=2 word bookmarks, DocStructureTags, BitmapMissingFonts, UseISO19005_1)
  $d.ExportAsFixedFormat($OutPdf, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false)
  "pages=" + $d.ComputeStatistics(2)
  "footnotes=" + $d.Footnotes.Count
  "fnRestart=" + $d.Sections.Item(1).Range.FootnoteOptions.NumberingRule
  $errs = 0; foreach ($f in $d.Fields) { if ($f.Result.Text -like "*Error*" -or $f.Result.Text -like "*שגיאה*") { $errs++ ; "FIELD ERROR: " + $f.Code.Text } }
  "fieldErrors=" + $errs
  $d.Close(0)
} finally { $w.Quit() }
