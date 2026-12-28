# PROTOTYPE. Edits copies of the test sub doc in real desktop Word, saves them, and leaves them for check.py.
# Run: pwsh -File word_edits.ps1 <empty output folder>     Uses its own Word window and never the clipboard.
param([Parameter(Mandatory)] $Out, $Source = (Join-Path $PSScriptRoot "..\..\tests\fixtures\test-sub-doc.docx"))
$src = (Resolve-Path $Source).Path; New-Item -ItemType Directory -Force $Out | Out-Null; $Out = (Resolve-Path $Out).Path
$png = Join-Path $Out "pasted.png"; Add-Type -AssemblyName System.Drawing
$b = [Drawing.Bitmap]::new(600, 300); $g = [Drawing.Graphics]::FromImage($b); $g.Clear("LightBlue"); $g.DrawString("invented proof", [Drawing.Font]::new("Arial", 30), [Drawing.Brushes]::Black, 40, 100); $b.Save($png); $g.Dispose(); $b.Dispose()
$tableOf = @{ "1" = 3; "2" = 4; "3" = 5; "4" = 6; "5" = 7; "6" = 8; "7" = 9; "old6" = 10 }
$w = New-Object -ComObject Word.Application; $w.DisplayAlerts = 0
function Row($fn, $source = 1) { $d.Tables.Item($tableOf[$fn]).Cell($source, 1) }
function Proof($fn, $source = 1) { $d.Tables.Item($tableOf[$fn]).Cell($source, 2) }
function Sign($fn, $source, $line, $col) { (Row $fn $source).Tables.Item(1).Cell($line + 1, $col) }
function Fill($cell, $text) { $cell.Range.ContentControls.Item(1).Range.Select(); $w.Selection.TypeText($text) }
function Note($fn, $source, $text) { $r = (Row $fn $source).Range; $r.Paragraphs.Last.Range.Select(); [void]$w.Selection.EndKey(5); $w.Selection.TypeText($text) }
function Attempt($what, $do) { try { & $do; "    did: $what" } catch { "    DID NOT WORK: $what ($($_.Exception.Message -replace '\s+', ' '))" } }
function Scenario($name, $do) {
  $file = Join-Path $Out "$name.docx"; Copy-Item $src $file -Force
  $script:d = $w.Documents.Open($file, $false, $false, $false, "", "", $false, "", "", 0, 0, $true, $false); "== $name"
  try { & $do; $d.Save() } catch { "    FAILED: $($_.Exception.Message)" } finally { $d.Close(0) }
}
try {
  Scenario "1-save-only" { $d.Saved = $false }
  Scenario "2-normal-work" {
    Attempt "type a name in a blank CC" { Fill (Sign "2" 1 1 3) "Person E" }
    Attempt "type a date in a blank CC" { Fill (Sign "2" 1 1 4) "Dec 28" }
    Attempt "replace a name" { Fill (Sign "4" 1 1 3) "Person F" }
    Attempt "type a date over nothing, with a year" { Fill (Sign "4" 1 3 4) "12/28/2026" }
    Attempt "type a new date over a picked one" { Fill (Sign "1" 1 1 4) "Oct 8" }
    Attempt "clear a name" { Fill (Sign "7" 1 4 3) " " ; (Sign "7" 1 4 3).Range.ContentControls.Item(1).Range.Text = "" }
    Attempt "type a note where there was none" { Note "2" 1 "Found the ordinance online." }
    Attempt "add to a note" { Note "3" 1 ", see also page 26" }
    Attempt "insert a screenshot" { $r = (Proof "2").Range; $r.Text = ""; [void]$d.InlineShapes.AddPicture($png, $false, $true, $r) }
    Attempt "reply to a comment" { [void]$d.Comments.Item(1).Replies.Add($d.Comments.Item(1).Range, "Replying in Word.") }
    Attempt "resolve a comment" { $d.Comments.Item(4).Done = $true }
    Attempt "reopen a comment" { ($d.Comments | Where-Object { $_.Done -and -not $_.Ancestor } | Select-Object -Last 1).Done = $false }
    Attempt "add a comment" { [void]$d.Comments.Add((Row "6").Range.Paragraphs.Item(1).Range, "A new sub doc comment.") }
    Attempt "edit the ATL" { (Row "6").Range.Paragraphs.Item(1).Range.Select(); [void]$w.Selection.EndKey(5); $w.Selection.TypeText(" Edited.") }
  }
  Scenario "3-split-row-cells" { Attempt "split both cells of a row into two rows" { $t = $d.Tables.Item($tableOf["5"]); $r = $d.Range($t.Cell(1, 1).Range.Start, $t.Cell(1, 2).Range.End); $r.Select(); $w.Selection.Cells.Split(2, 2, $true) } }
  Scenario "4-add-row-below" { Attempt "insert a row below and fill it" { [void]$d.Tables.Item($tableOf["5"]).Cell(1, 2).Select(); $w.Selection.InsertRowsBelow(1); $t = $d.Tables.Item($tableOf["5"]); $t.Cell(2, 1).Range.Text = "Second half of source 1"; [void]$d.InlineShapes.AddPicture($png, $false, $true, $t.Cell(2, 2).Range) } }
  Scenario "5-copy-row" { Attempt "copy a source row into another entry" { $t = $d.Tables.Item($tableOf["3"]); $r = $d.Tables.Item($tableOf["6"]).Range; $r.Collapse(0); $r.FormattedText = $t.Rows.Item(2).Range.FormattedText } }
  Scenario "6-delete-row" { Attempt "delete a source row" { $d.Tables.Item($tableOf["5"]).Rows.Item(2).Delete() } }
  Scenario "7-move-screenshot" { Attempt "move a screenshot to another row" { $a = (Proof "3" 1).Range.InlineShapes.Item(1).Range; $b = (Proof "3" 2).Range; $b.Collapse(1); $b.FormattedText = $a.FormattedText; (Proof "3" 1).Range.InlineShapes.Item(1).Delete() } }
  Scenario "8-attack-marker" {
    $label = { $d.Tables.Item($tableOf["old6"]).Cell(1, 1).Range.Paragraphs | Where-Object { $_.Range.Text -like "Source*" } | Select-Object -First 1 }
    Attempt "type inside the marker" { (Row "6").Range.ContentControls.Item(1).Range.Select(); $w.Selection.TypeText("x") }
    Attempt "delete the whole marker line" { [void](& $label).Range.Delete() }
    Attempt "replace everything in the left cell" { (Row "7").Range.Text = "wiped" }
  }
  Scenario "9-delete-entry" { Attempt "delete an entry, heading and table" { $t = $d.Tables.Item($tableOf["6"]); $h = $t.Range.Paragraphs.First.Previous(1).Range; $d.Range($h.Start, $t.Range.End).Select(); $w.Selection.Range.Delete() | Out-Null; "    tables left: $($d.Tables.Count)" } }
  Scenario "10-tracked-changes" {
    $d.TrackRevisions = $true
    Attempt "replace a name with Track Changes on" { Fill (Sign "4" 1 1 3) "Person F" }
    Attempt "add a note with Track Changes on" { Note "1" 1 " tracked words" }
    Attempt "delete a source row with Track Changes on" { $d.Tables.Item($tableOf["5"]).Rows.Item(2).Delete() }
  }
} finally { $w.Quit(0) }
