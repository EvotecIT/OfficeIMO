# Google Workspace

OfficeIMO exports Word, Excel and PowerPoint files to Google Docs, Sheets and Slides and imports them back. The [Google Docs](../../Sources/OfficeIMO.Word.GoogleDocs/README.md), [Google Sheets](../../Sources/OfficeIMO.Excel.GoogleSheets/README.md) and [Google Slides](../../Sources/OfficeIMO.PowerPoint.GoogleSlides/README.md) READMEs describe what is kept.

## Google Docs export

- **Equations everywhere**: Count equations in table cells, headers, footers and notes before export, so the chosen policy covers each one Google Docs can't keep. Today only equations in body paragraphs count.
- **Several images in one run**: Export each positioned image in a Word text run, or report it as omitted before anything is written. Today only the first image is exported.
- **Nested tables**: Keep tables inside table cells as tables in Google Docs. Today their text becomes paragraphs of the outer cell and the export reports it.
- **Bookmarks**: Keep several bookmarks in one paragraph, and bookmarks on an exact range, as named ranges, or report them before writing.

## Performance

- **Transfer limits**: Set time and memory limits for downloads of known and unknown size on Windows, Linux and macOS, with exact bytes, retry, cancellation and size limits unchanged. Speed up unknown-size downloads on Windows.
- **Resumable Drive transfers**: Measure the cost of resumable Drive uploads and downloads, and of saving their progress, separately from network delay, and set limits.
