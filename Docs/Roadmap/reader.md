# Document Reader

One API that extracts text, tables, metadata and structure from every supported format. The [Reader guide](../officeimo.reader.md) describes the packages, projections and limits.

## Images

- **QR codes and barcodes**: Read QR codes and linear and 2D barcodes in images and rendered pages, reporting type, text, page and position. Ship this as an optional CodeGlyphX-based package enabled by one builder call, never inside the Reader, with limits and cancellation.

## Damaged files

- **Damaged parts of Office files**: Read the rest of a DOCX, XLSX or PPTX file when a header, footer, note, drawing, table, theme or relationship part is damaged, and report the part. Damaged charts and core properties are skipped with a warning today; other damaged parts refuse the file.

## Speed and memory

- **PowerPoint text and metadata**: Stream slides when reading text with metadata, including shape positions, links, slide size and comments, as [reading text alone](../../Sources/OfficeIMO.Reader.PowerPoint/README.md) does. Keep the full presentation model for charts, Markdown and inspection.
