param(
  [Parameter(Mandatory = $true)][string]$InDocx,
  [Parameter(Mandatory = $true)][string]$OutDocx,
  [string]$OutPdf = "",
  [string]$PagesJson = "",
  [switch]$Zotero,
  [int]$ZoteroTimeoutSec = 240
)
# Word step of the /book build (Windows, Word 16 + Zotero Word plugin).
#  -Zotero : refresh the Zotero citation/bibliography fields with the plugin (Zotero is started if needed).
#  Then: update all fields and the table of contents, save as DOCX, optionally export an internal check PDF,
#  and write the physical page of every footnote reference (document order) to -PagesJson for `build_docx.py marks`.
# Paths must be Windows paths (backslashes). Never touches the template or input files: InDocx is opened read-only.
$ErrorActionPreference = 'Stop'

function Test-ZoteroUp {
  $code = & curl.exe -s -o NUL -w '%{http_code}' --noproxy '*' -m 3 'http://127.0.0.1:23119/connector/ping'
  return $code -eq '200'
}
function Get-FieldText($f) { $t = $f.Result.Text; if ($null -eq $t) { '' } else { "$t" } }

if ($Zotero) {
  if (-not (Test-ZoteroUp)) {
    $exe = Join-Path $env:ProgramFiles 'Zotero\zotero.exe'
    if (-not (Test-Path $exe)) { throw "Zotero is not running and $exe was not found" }
    Start-Process -FilePath $exe
    $up = $false
    for ($i = 0; $i -lt 60 -and -not $up; $i++) { Start-Sleep -Seconds 2; $up = Test-ZoteroUp }
    if (-not $up) { throw 'Zotero did not start within 120 s' }
    Start-Sleep -Seconds 5
    'zotero=started'
  } else { 'zotero=running' }
}

$w = New-Object -ComObject Word.Application
$w.Visible = $false
try {
  $w.DisplayAlerts = 0
  $d = $w.Documents.Open($InDocx, $false, $false)
  $d.SaveAs2($OutDocx, 16)          # work on the output copy from here on
  if ($Zotero) {
    $w.Run('ZoteroRefresh')
    $ok = $false
    for ($t = 0; $t -lt ($ZoteroTimeoutSec / 2); $t++) {
      Start-Sleep -Seconds 2
      $bib = @($d.Fields | Where-Object { $_.Code.Text -like '*ZOTERO_BIBL*' })
      if ($bib.Count -gt 0 -and (Get-FieldText $bib[0]) -notlike '*{Bibliography}*' -and (Get-FieldText $bib[0]).Trim() -ne '') { $ok = $true; break }
    }
    if (-not $ok) { throw 'Zotero refresh did not complete (bibliography still empty). Check for a Zotero dialog.' }
    Start-Sleep -Seconds 3
    # Zotero inserts its list with the document's default (right-to-left) direction as direct formatting;
    # the references are English, so reset the list's paragraphs to their style (left-to-right, left aligned).
    $bib = @($d.Fields | Where-Object { $_.Code.Text -like '*ZOTERO_BIBL*' })[0]
    foreach ($p in $bib.Result.Paragraphs) { $p.Reset() }   # drop direct paragraph formatting: back to the Bibliography style (LTR, left)
    "zoteroFields=" + @($d.Fields | Where-Object { $_.Code.Text -like '*ADDIN ZOTERO_*' }).Count
  }
  for ($i = 0; $i -lt 3; $i++) {
    foreach ($story in $d.StoryRanges) { [void]$story.Fields.Update() }
    foreach ($toc in $d.TablesOfContents) { [void]$toc.Update() }
    $d.Repaginate()
  }
  $d.Save()
  if ($OutPdf) {
    # ExportAsFixedFormat(file, 17=PDF, open, 0=print, 0=all, 1, 1, 0=content, docProps, IRM, 1=Word bookmarks, tags, bitmapFonts, PDF/A)
    $d.ExportAsFixedFormat($OutPdf, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false)
  }
  $pages = @()
  foreach ($fn in $d.Footnotes) { $pages += [int]$fn.Reference.Information(3) }
  if ($PagesJson) { [IO.File]::WriteAllText($PagesJson, (ConvertTo-Json -InputObject @($pages) -Compress), (New-Object Text.UTF8Encoding $false)) }
  "pages=" + $d.ComputeStatistics(2)
  "footnotes=" + $d.Footnotes.Count
  $errs = 0
  foreach ($story in $d.StoryRanges) { foreach ($f in $story.Fields) { $txt = Get-FieldText $f; if ($txt -like '*Error!*' -or $txt -like ('*' + (-join ([char[]](0x05E9,0x05D2,0x05D9,0x05D0,0x05D4))) + '!*')) { $errs++; 'FIELD ERROR: ' + $f.Code.Text.Substring(0, [Math]::Min(80, $f.Code.Text.Length)) } } }
  "fieldErrors=" + $errs
  $d.Close(0)
} finally { $w.Quit() }
