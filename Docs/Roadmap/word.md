# Word

Open work for Word documents, including legacy DOC files and PDF export. The [Word support matrix](../officeimo.word-support-matrix.md), the [DOC compatibility guide](../officeimo.word.legacy-doc-compatibility.md) and the [PDF layout notes](../../Sources/OfficeIMO.Word.Pdf/README.md#word-to-pdf-layout) describe current behavior.

## Legacy documents

- **Word 95 endnotes**: Confirm endnote import with an original Word 95 file (`nFib=104`) from another producer. Its anchors, paragraphs, formatting and note settings must survive saving to an editable DOCX and reopening in Word. See the [current note support](../officeimo.word.legacy-doc-compatibility.md#import-word-6-and-word-95-documents).
- **Small DOC save time**: Bring saving small DOC files without notes within 10% of the baseline P95 time on the second Windows processor type. The last comparison measured 12.95 ms against a 10.37 ms limit. The editable DOCX output must stay the same.
- **DOC rendering like DOCX**: Give DOC files the same PDF and image output as DOCX by closing gaps in the shared Word model. A corpus check compares page count and text with a natively saved DOCX and names the features DOC cannot carry.
- **Empty field results in DOC**: Import empty stored field results beyond `SECTIONPAGES`, keeping the instruction and the empty result in body text, notes, headers and footers.

## Page layout in PDF

- **Hyphenation**: Hyphenate languages beyond US English and German, and check break choices against words where Word's own dictionary differs from the bundled patterns.
- **Equations**: Typeset equations in headers, footers, notes and hyperlinks, which are written as linear text today, and break equations whose brackets are wider than the line.
- **Page borders**: Draw art and compound page borders, which are plain lines today.
- **Outline levels**: Create PDF bookmarks for paragraphs that have an outline level set directly instead of a heading style.
- **Unequal columns**: Add typed section properties for columns of different widths. PDF export already lays them out.
- **Picture wrapping**: Wrap text along the outline of tight and through pictures and on the left, right or largest side, and support child distances, rotated, grouped and effect-expanded pictures and column-dependent anchors, beyond the [supported rectangular cases](../../Sources/OfficeIMO.Word.Pdf/README.md#word-to-pdf-layout).
- **Wrapped pictures in tables and notes**: Wrap text around pictures in table cells, text boxes, footnotes and endnotes.
- **Text boxes inside table cells**: Keep the paragraphs, formatting, shape, position, wrapping and page breaks of text boxes in cells, nested tables, headers and footers. They are [flattened and reported](../../Sources/OfficeIMO.Word.Pdf/README.md#what-it-exports) today.
- **Links into tables, text boxes and headers**: Create PDF destinations for bookmarks inside table cells, text boxes, headers and footers. Such links keep their visible text and are [reported](../../Sources/OfficeIMO.Word.Pdf/README.md#what-it-exports) today.
- **Headers and footers**: Clip, wrap and place oversized header and footer content as Word does, and keep editable form controls and wrapped pictures there.
- **Line breaks and pagination**: Match Word's remaining line and page breaks across fonts, compatibility settings, character distribution, lines whose width changes and automatic line height for mixed Latin and East Asian fonts. Compare against pages produced by Word, because matching fonts alone don't prove the same layout.
- **Merged cells across pages**: Continue the text of a vertically merged cell in the right page, column and row fragment, keeping reading order, row geometry and borders.
- **Repeated table headers**: Keep the repeated header with the first part of the next row in tables whose cells hold nested tables or other blocks. The header can stand alone at the page bottom today.
- **Short table frames**: Resolve widow and orphan rules when a table frame is too short for the smallest allowed fragment, without losing content.
- **Fit Text beside nested tables**: Apply Word's Fit Text setting in cells that also hold a nested table.
- **Tables in old DOC files**: Give a DOC table with exact line spacing and no cell margins the same height and pages as the same table in DOCX. It adds a page on short pages today.
- **Capitals in list labels**: Apply capitals and small capitals from the numbering level and paragraph mark to numbering labels, separately from the item text.
- **Text color over default table fills**: Consider fills from `PdfCreateOptions.DefaultTableStyle` when choosing automatic text color. Text stays black over a dark configured fill today.
- **Watermarks**: Keep the proportions of text watermarks and the opacity of image watermarks.
- **Content controls and check boxes**: Export more kinds of content controls as editable fields and cover more check box glyphs and fonts.
- **Form controls with a background**: Keep inline controls with a run background editable in the PDF, with the background under neighboring text and a clean replacement of the shown value. They are static and reported today.
- **Clipping and hidden objects**: Clip objects other than pictures to exact line heights, place exact-height lines that pass the bottom margin as Word does, and apply inherited hidden formatting to equations and drawing objects.
- **Endnotes and section changes**: Support endnote page boundaries and section transitions with floating objects and active fields, beyond the [supported single-column flow](../../Sources/OfficeIMO.Word.Pdf/README.md#word-to-pdf-layout). Keep reporting unsupported layout.
- **Footnotes in more layouts**: Support footnotes in columns, references in headers, footers, floating tables and rotated or repeated header cells, and continuation on narrower pages.
- **Footnote details**: Match Word for page-based numbering, merged-row cases, wider separator styles and superscript metrics.
- **Fields and SmartArt**: Compare dynamic fields, SmartArt without a stored drawing, and combined pagination settings with Word-produced pages, and fix the differences.
- **Font substitution report**: State clearly which fonts the export substituted or embedded and what embedding adds to the file size.
- **More Word reference documents**: Compare justified text, merged cells and row boundaries with Word over complete rendered pages and text positions.

## Lists

- **Picture bullets**: Draw the bullet picture of a Word list at its size and position in PDF, HTML and image output. A text bullet and a warning stand in for it today.

## OpenDocument conversion

- **Word and ODT**: Carry over more fields, note settings, section-specific layout, advanced shapes and media between Word and ODT. Check with files from several producers, and report every loss under strict conversion.

## Speed and memory

- **Large document archives**: Convert a large mixed DOC, DOCX and TXT archive to PDF and check interruption and restart, source and output integrity, diagnostics, throughput and peak memory.
- **Everyday documents**: Set limits for time, allocation, peak memory and file size when creating a 100-row report or 100 paragraphs and replacing rich text in 100 paragraphs, then reduce them. Keep Office-compatible defaults and measure on Linux and macOS too.
- **Word to Markdown**: Shorten small conversions by not opening or parsing package parts that the conversion doesn't read, such as settings.
- **OpenType CFF fonts in PDF**: Reuse shaped text for longer runs in CFF fonts, as already happens for TrueType fonts, with identical output.
