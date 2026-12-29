# Makes tests/fixtures/worked-in.docx: desktop Word edits the invented sub doc the way people do, then saves it.
# Needs Word on Windows. It opens its own Word and never uses the clipboard. Run it from the repository's folder:
#   pwsh -File tests/worked-in/edit-in-word.ps1
param($Out = "tests/fixtures/worked-in.docx")
$ErrorActionPreference = "Stop"
$folder = New-Item -ItemType Directory (Join-Path ([IO.Path]::GetTempPath()) "worked-in-$([guid]::NewGuid())")
$js = Join-Path $folder "make.mjs"; $file = Join-Path $folder "worked-in.docx"; $png = Join-Path $folder "added.png"
@'
import { writeFileSync } from "node:fs";
import { stripes, subDoc } from "./tests/worked-in/sub-doc";
writeFileSync(process.argv[2], subDoc());
writeFileSync(process.argv[3], stripes(13).bytes);
'@ | npx esbuild --bundle --platform=node --format=esm "--outfile=$js" --log-level=error
node $js $file $png

$word = New-Object -ComObject Word.Application
$word.DisplayAlerts = 0
try {
  # The last arguments turn off Word's automatic repair, so a file it finds damaged fails here.
  $doc = $word.Documents.Open($file, $false, $false, $false, "", "", $false, "", "", 0, 0, $true, $false)
  # The index has two tables. Then come the entries of FN 1 to 6, and each holds a sign-off table for every source.
  function Entry($fn) { $doc.Tables.Item($fn + 2) }
  function Left($fn, $source) { (Entry $fn).Cell($source, 1) }
  function Right($fn, $source) { (Entry $fn).Cell($source, 2) }
  function Fill($fn, $source, $line, $column, $text) {
    (Left $fn $source).Tables.Item(1).Cell($line + 1, $column).Range.ContentControls.Item(1).Range.Select()
    $word.Selection.TypeText($text)
  }
  function AddTo($fn, $source, $field, $text) {
    $line = (Left $fn $source).Range.Paragraphs | Where-Object { $_.Range.Text.StartsWith("$field  ") } | Select-Object -First 1
    $line.Range.Select(); [void]$word.Selection.EndKey(5); $word.Selection.TypeText($text)
  }
  function EndOfHeading($fn) {
    (Entry $fn).Range.Paragraphs.First.Previous(1).Range.Select(); [void]$word.Selection.EndKey(5)
  }
  # The index: someone writes in the row of FN 2.
  $doc.Tables.Item(2).Cell(3, 5).Range.Select(); [void]$word.Selection.EndKey(5); $word.Selection.TypeText(" Ask Cy.")
  # FN 1: someone else does the CC, and the first source gets a topic and a note of two lines.
  Fill 1 1 1 3 "Di Reed"; Fill 1 1 1 4 "Oct 6, 2026"; Fill 1 1 2 4 "10/9/2026"
  AddTo 1 1 "Topic" "Taxes"; AddTo 1 1 "Notes" "See p. 4."; $word.Selection.TypeParagraph(); $word.Selection.TypeText("Second line.")
  # Its second source gets a note after one of the two spaces before it is deleted.
  AddTo 1 2 "Notes" ""; $word.Selection.TypeBackspace(); $word.Selection.TypeText("One space.")
  # FN 2: an unassigned source is claimed, and gets a screenshot over the line that asks for one.
  Fill 2 1 1 3 "Eli Voss"; Fill 2 1 1 4 "Oct 9, 2026"
  $proof = (Right 2 1).Range; $proof.Text = ""; [void]$doc.InlineShapes.AddPicture($png, $false, $true, $proof)
  # FN 3: a name and a date are cleared, the ATL is edited by accident, and the last source is deleted.
  (Left 3 1).Tables.Item(1).Cell(2, 3).Range.ContentControls.Item(1).Range.Text = ""
  Fill 3 1 2 4 "Oct 9, 2026"; (Left 3 1).Tables.Item(1).Cell(3, 4).Range.ContentControls.Item(1).Range.Text = ""
  AddTo 3 1 "FN 3 ATL" " (edited)"
  (Entry 3).Rows.Item(3).Delete()
  # A row is added below the first one, and the first row of FN 1 is copied to the end of FN 3.
  (Right 3 1).Select(); $word.Selection.InsertRowsBelow(1)
  (Left 3 2).Range.Text = "Second half of the first source"
  $end = (Entry 3).Range; $end.Collapse(0); $end.FormattedText = (Entry 1).Rows.Item(1).Range.FormattedText
  # FN 5: its left side is cleared, which takes both markers with it, and a screenshot is put on its heading.
  (Left 5 1).Range.Text = "Cleared"
  EndOfHeading 5; [void]$doc.InlineShapes.AddPicture($png, $false, $true, $word.Selection.Range)
  # FN 4: a note on its heading names another footnote, and the rest is edited with Track Changes on.
  EndOfHeading 4; $word.Selection.TypeText(" see FN 1")
  $doc.TrackRevisions = $true; Fill 4 1 1 3 "Flo Hart"; AddTo 4 1 "Notes" "Tracked note."
  # FN 6: everything in both rows is deleted with Track Changes on, and then the second one gets a screenshot.
  $doc.Range((Left 6 1).Range.Start, (Right 6 2).Range.End).Select(); [void]$word.Selection.Delete()
  $doc.TrackRevisions = $false
  $end = (Right 6 2).Range; $end.Collapse(0); [void]$end.Move(1, -1); [void]$doc.InlineShapes.AddPicture($png, $false, $true, $end)
  # FN 3: words typed before its heading name another footnote too.
  (Entry 3).Range.Paragraphs.First.Previous(1).Range.Select(); [void]$word.Selection.HomeKey(5); $word.Selection.TypeText("Unlike FN 1, ")
  $doc.RemovePersonalInformation = $true
  $doc.Save(); $doc.Close(0)
} finally { $word.Quit(0) }
Copy-Item $file $Out; Remove-Item -Recurse $folder
"Saved $Out"
