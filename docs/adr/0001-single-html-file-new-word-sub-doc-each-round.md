# One HTML file that makes a new Word sub doc each round

The lead runs the tool by opening a single HTML file in a browser. It reads a Word draft and the current sub doc, then produces a new Word sub doc with the sourcing carried over. We chose this because anyone on Windows or Mac must be able to run it with nothing to install or host, drafts must stay on the lead's computer, and an article usually has only two or three rounds.

## Considered Options

- **Excel workbook on SharePoint, updated live by an Office Script.** Avoids a pause in editing, but depends on the school's Microsoft license, and screenshots work poorly in cells.
- **Word macro.** Doesn't run in Word for the web and is often blocked by security settings.
- **Word add-in.** Each lead has to set it up, or IT has to deploy it.
- **Local script that opens a web page.** Needs a runtime such as Python on each lead's computer.
- **Hosted web page.** Works the same way, but someone has to host it.

## Consequences

- Everyone must stop editing the sub doc while the lead creates the next round. Edits made to the old file after that are not carried over.
- Every round leaves the previous sub doc behind as a backup.
- People may run old copies of the tool, so its version is shown on the page and stamped into each sub doc.
