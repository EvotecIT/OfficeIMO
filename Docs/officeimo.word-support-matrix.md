# OfficeIMO Word support matrix

Last reviewed: 2026-12-08

This matrix lists what `OfficeIMO.Word` does with each WordprocessingML capability in `.docx`, `.docm`, `.dotx` and `.dotm` documents. It covers the engine's own package layer; no Open XML SDK or Office installation is involved. A cell reads `Yes` only when a test or a runnable example exercises that operation. The [compatibility matrix](../Sources/OfficeIMO.Word/COMPATIBILITY.md) covers legacy DOC and other source formats, and the [Word guide](officeimo.word-guide.md) shows the APIs with examples.

Columns:

- **Create**: the public API writes the feature into a new or loaded document.
- **Read**: a typed API exposes the feature on a loaded document.
- **Edit**: the public API changes or removes an existing instance.
- **Preserve**: the feature survives load and save unchanged when the caller doesn't touch it.

`Partial` means a useful subset with the limit named in the last column. `No` means there is no public API for that operation.

## Document and metadata

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Forward-only DOCX writer | Yes | n/a | n/a | n/a | `WordDocument.CreateWriter` supports paragraphs, runs, tables, inline PNG/JPEG, sections, primary text headers and footers, paragraph styles, and single-level lists. See [the writer guide and benchmark](officeimo.word-guide.md#forward-only-docx-writing). |
| Core properties | Yes | Yes | Yes | Yes | `OfficeDocumentProperties` through `WordDocument.Properties`. |
| Extended properties | Partial | Yes | Partial | Yes | `ApplicationProperties`; company, manager and similar fields are writable. Word and character counts aren't recalculated on save; `Pages` is updated when `UpdateFields` runs with layout pagination. |
| Custom properties | Yes | Yes | Yes | Yes | `CustomDocumentProperties` with typed values. |
| Document variables | Yes | Yes | Yes | Yes | `DocumentVariables`. |
| Document statistics | n/a | Yes | n/a | n/a | `Statistics` counts words, characters, paragraphs, tables and images from the content. `Pages` returns the page count of the last `UpdateFields` run with a layout pagination provider (`OfficeIMO.Word.Pdf` supplies one) until the document changes, and writes it to the extended properties; without one it falls back to the saved value. |
| Compatibility settings | Yes | Yes | Yes | Yes | `Compatibility` exposes the compatibility mode and three layout options; other settings are preserved. |
| Themes | Yes | Yes | Yes | Yes | `ApplyTheme`, theme colours and fonts. |
| Templates | Yes | Yes | Yes | Yes | `.dotx` and `.dotm` load and save; `ConvertDotxToDocx`; style import from another document. |
| Attached template | Yes | Yes | Yes | Yes | `Settings.AttachedTemplate` reads, sets and removes the template path; `Settings.LinkStyles` updates styles from it when Word opens the document. `ConvertDotxToDocx` and `RemoveHiddenData` remove it. |
| Building blocks and glossary | Yes | Yes | Yes | Yes | `BuildingBlocks` lists the glossary document's entries with name, gallery, category and description; `Add` stores paragraphs, tables and pictures as an AutoText or Quick Parts entry, `InsertAfter` places a copy in the document, and `Remove` deletes it. |
| Strict Open XML | n/a | Yes | Yes | Partial | Strict documents load and edit; they are saved in the Transitional form. |
| Package parts | Yes | Yes | Partial | Yes | `PackageParts` lists every part with its content type and relationships, reads its bytes or XML, and adds a part with a relationship and content type. Parts the object model doesn't edit can be replaced; the main document, headers, footers, notes, comments and charts are edited through their APIs instead. |

## Styles and formatting

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Paragraph, character and table styles | Yes | Yes | Yes | Yes | Built-in style library, `Styles.AddParagraphStyle`, `AddCharacterStyle`, `AddTableStyle`, `Remove` (dependants are rebased), `Import` with conflict modes. Localized built-in style names resolve. |
| Style inheritance | Yes | Yes | Yes | Yes | `BasedOnStyleId`, `NextStyleId` and `LinkedStyleId` are exposed. `WordParagraph.EffectiveFormatting` resolves direct formatting, the paragraph and character style chains, table styles, document defaults and theme fonts with the resolver the PDF and HTML converters use. |
| Latent styles | No | No | No | Yes | Kept in the styles part; not addressable. |
| Run formatting | Yes | Yes | Yes | Yes | Fonts per script, size, colour, theme colour, highlight, shading, bold, italic, underline styles, single and double strikethrough, caps, small caps, superscript, subscript, spacing, scale, kerning, hidden text, emboss, shadow, outline and language. |
| Paragraph formatting | Yes | Yes | Yes | Yes | Alignment, indentation, spacing and line rules, keep with next, keep lines together, widow control, page break before, borders, shading, tab stops and right-to-left paragraphs. |
| Proofing | Partial | Partial | Partial | Yes | `DoNotCheckSpellingOrGrammar` on runs; document-level proofing state isn't exposed. |
| East Asian typography | Partial | Partial | Partial | Yes | East Asian fonts and character spacing control. East Asian layout, ruby and line-breaking rules aren't exposed. |
| Hyphenation | Yes | Yes | Yes | Yes | `Settings.AutoHyphenation`, `HyphenationZone`, `ConsecutiveHyphenLimit` and `DoNotHyphenateCaps`. |

## Lists

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Bulleted and numbered lists | Yes | Yes | Yes | Yes | `AddList` with built-in styles, `AddItem` with list levels. |
| Custom list definitions | Yes | Yes | Yes | Yes | `AddCustomList`, `AddCustomBulletList`, `WordListLevel`. |
| Restart and start values | Yes | Yes | Yes | Yes | Restart rules across parent levels and explicit start numbers. |
| Picture bullets | Yes | Partial | No | Yes | `AddPictureBulletList`; the bullet image can't be read or replaced. PDF, HTML and image output draw it at the size Word does. |
| Remove and clone lists | n/a | n/a | Yes | Yes | `WordList.Remove`, `Clone`. |

## Sections and page layout

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Page size and orientation | Yes | Yes | Yes | Yes | Presets and custom sizes per section. |
| Margins and gutter | Yes | Yes | Yes | Yes | Presets and physical units. |
| Columns | Yes | Yes | Yes | Yes | Equal or individual widths and gaps, separator line. PDF export balances both at the end of a section. |
| Section breaks | Yes | Yes | Yes | Yes | `AddSection` with next page, continuous, odd and even page breaks; `RemoveSection`, `CloneSection`. |
| Page borders | Yes | Yes | Yes | Yes | Built-in and custom borders per section. |
| Page background | Yes | Yes | Yes | Yes | Colour or image through `Background`. |
| Watermarks | Yes | Yes | Yes | Yes | Text and image watermarks; read, recolour and remove. |
| Line numbering | Yes | Yes | Yes | Yes | `WordSection.LineNumbering`: count by, start, distance from text and restart mode; `Enabled = false` removes it. HTML export omits the numbers, because HTML reflows text, and reports `word-line-numbering-omitted` for each numbered section. |
| Vertical alignment of a section | Yes | Yes | Yes | Yes | `WordSection.VerticalAlignment`: top, center, justified or bottom. |
| Cover pages | Yes | Partial | Partial | Yes | Built-in cover page designs with bound document properties. |

## Headers, footers and page numbers

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Default, first and even headers and footers | Yes | Yes | Yes | Yes | `AddHeadersAndFooters`, `DifferentFirstPage`, `DifferentOddAndEvenPages`; per section, with removal of individual parts. |
| Link to previous | Yes | Yes | Yes | Yes | `PageSetup.IsHeaderLinkedToPrevious`, `LinkHeaderToPrevious` and the footer equivalents, per header and footer type. Unlinking copies the inherited header or footer into the section's own part; linking removes the section's part when nothing else uses it. |
| Page numbers | Yes | Yes | Yes | Yes | `AddPageNumber` styles, restart per section and number formats (Arabic, Roman, letters, custom). |

## Fields and references

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Fields | Yes | Yes | Yes | Yes | `AddField` with `WordFieldType`, `WordFieldCode` or `WordFieldBuilder`; simple, complex, split and nested fields are read through `Fields` and `InspectFields`. Unknown field types are kept and reported. |
| Field update | n/a | n/a | Yes | Yes | `UpdateFields` evaluates page numbers, dates, document properties, `REF`, `PAGEREF`, `NOTEREF`, `SEQ`, `IF`, heading `STYLEREF`, formulas and statistics. `COMPARE`, `ASK` and `FILLIN` are reported, not evaluated. Exact page numbers need `UseLayoutPagination`, which uses the layout engine from `OfficeIMO.Word.Pdf`. |
| Table of contents | Yes | Yes | Yes | Yes | `AddTableOfContent`, `RefreshEntries`, levels, regeneration with page numbers through field update. |
| Table of figures and captions | Yes | Yes | Yes | Yes | `AddCaption` adds a caption to a table, picture or equation with its label, a `SEQ` field and optional chapter numbering through `STYLEREF`, in the built-in Caption style; `RefreshCaptionList` builds the list of figures from them. |
| Index | Partial | Yes | Yes | Yes | `XE` entries, `RefreshIndex`, concordance files. Without layout pagination, page numbers are estimated from explicit breaks. |
| Bookmarks | Yes | Yes | Yes | Yes | `AddBookmark`, `Bookmarks`. |
| Cross-references | Yes | Yes | Partial | Yes | `AddCrossReference` to bookmarks and headings. |
| Hyperlinks | Yes | Yes | Yes | Yes | External URLs, e-mail links and internal anchors; `Hyperlinks`, `Remove`. |
| Citations and bibliography | Yes | Yes | Yes | Yes | `AddCitation`, `WordBibliography` sources. |

## Tables

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Tables, rows and cells | Yes | Yes | Yes | Yes | `AddTable`, `AddRow`, row and column insertion and removal, `AddTableFromObjects`. |
| Merge and split cells | Yes | Yes | Yes | Yes | Horizontal and vertical merge and split. |
| Nested tables | Yes | Yes | Yes | Yes | `cell.AddTable`, `TablesIncludingNestedTables`. |
| Styles, borders and shading | Yes | Yes | Yes | Yes | Built-in table styles, style options, cell borders and shading. |
| Widths and layout | Yes | Yes | Yes | Yes | Preferred widths, column widths, autofit and fixed layout. |
| Header rows and row heights | Yes | Yes | Yes | Yes | Repeat header rows, exact and minimum heights. |
| Alignment and cell margins | Yes | Yes | Yes | Yes | Table alignment, vertical cell alignment, cell and table margins, cell text direction. |
| Floating tables | Yes | Yes | Yes | Yes | `Position` with anchors, offsets, distance from text and overlap. |

## Pictures, drawings and charts

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Inline pictures | Yes | Yes | Yes | Yes | `AddImage` from files, streams, Base64 and URLs; SVG with a PNG fallback. |
| Floating pictures and wrapping | Yes | Yes | Yes | Yes | All wrapping styles, position, behind and in front of text. |
| Crop, alt text and title | Yes | Yes | Yes | Yes | Crop by ratio or physical units; `AltText`, `Title`. |
| Extract pictures | n/a | Yes | n/a | n/a | `ToBytes`, `ToStream`, `Save`. |
| Replace picture content | Yes | n/a | Yes | n/a | `WordImage.ReplaceImage` swaps the image bytes, including SVG with a PNG fallback, and keeps the size, position, wrapping, crop and alt text. The old image part is removed when nothing else uses it. |
| Shapes and groups | Yes | Yes | Yes | Yes | `AddShape`, `AddShapeDrawing`, `Shapes`, shape groups. |
| Text boxes | Yes | Yes | Yes | Yes | DrawingML and VML text boxes with autofit options. PDF export keeps DrawingML boxes between words on their line. |
| WordArt | Yes | Partial | Yes | Yes | `AddWordArt` writes a borderless text box with text fill, outline, shadow, font and a preset warp; `WordTextBox.TextWarp` reads and changes the warp. Run text effects of existing WordArt are kept and drawn in PDF export but not exposed as typed properties. |
| Charts | Yes | Yes | Yes | Yes | Bar, column, line, area, pie, doughnut, scatter, bubble, radar, stock (high-low-close and open-high-low-close), surface (3-D, wireframe and contour), the 3-D bar, line, area and pie variants, combo charts, and the Office 2016 waterfall, histogram, Pareto, box and whisker, treemap, sunburst and funnel charts, each with an embedded workbook. Loaded charts, the Office 2016 ones included, accept new data, a name and alt text. Classic formatting options don't apply to the Office 2016 charts, new treemap and sunburst charts take one category level, while loaded ones are drawn with all their levels, and they have no picture fallback for Word versions before 2016. |
| SmartArt | Partial | Yes | Partial | Yes | Six layouts (basic process, hierarchy, cycle, picture organization chart, continuous block process and a custom layout), with node insertion, removal and text edits. PDF, page images and HTML draw a diagram from the drawing Office stored in the file, with its text as text. A diagram without one, or edited since, is laid out by the layout definition in the file. Where the definition cannot be followed, the shapes of the stored drawing get the new labels while it has a shape for every label, and otherwise the diagram gets an approximate layout. Both are reported. |
| Equations | Yes | Yes | Yes | Yes | `AddEquation` and the shared math model, including LaTeX and MathML input. |
| Embedded objects | Yes | Yes | Yes | Yes | OLE objects and attached files; payloads can be hashed, replaced and removed. |
| Imported HTML, RTF and DOCX fragments | Yes | Yes | Yes | Yes | `AddEmbeddedDocument`, `AddEmbeddedFragment`. |

## Notes, review and forms

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Footnotes and endnotes | Yes | Yes | Yes | Yes | `AddFootNote`, `AddEndNote`, numbering and placement properties. |
| Comments | Yes | Yes | Yes | Yes | `AddComment`, replies, threads, resolved state, `Remove`, `RemoveAllComments`. Comment authors are written to the people part; `SetCommentAuthor` records a directory identity and `CommentAuthors` lists them. PDF export draws comments in Word's markup pane. |
| Reading tracked changes | n/a | Yes | n/a | Yes | `InspectReview`, `GetRevisionsByAuthor`, `WordRevisionInfo`. |
| Accepting and rejecting changes | n/a | n/a | Yes | Yes | All changes, or filtered by author, type, date, ID or paragraph. |
| Recording tracked changes | Yes | Yes | n/a | Yes | While `TrackChanges` is on, text added, replaced or removed through the API, paragraph insertion and removal, and run and paragraph formatting changes are recorded as insertions, deletions and formatting revisions by `RevisionAuthor`, ready to accept or reject. Hyperlinks, fields, pictures, tables, list items and equations added or removed through their own APIs aren't recorded. `AddInsertedText`, `AddDeletedText` and document comparison write revisions directly. |
| Content controls | Yes | Yes | Yes | Yes | Text, check box, drop-down list, combo box, date picker, picture and repeating section; lookup by alias or tag. |
| Content controls bound to custom XML | Yes | Yes | Yes | Yes | `AddCustomXmlPart`, `CustomXmlParts` and `GetCustomXmlPart` find parts by store item id or root namespace, and their XML can be replaced. `Bind` connects a plain or rich text control to a node by XPath and prefix mappings, and the control and the node update each other. Date, drop-down and check box controls can't be bound yet. |
| Legacy form fields | Yes | Yes | Yes | Yes | `FormFields` and `GetFormField` list text, check box and drop-down form fields; their defaults, length limit, format, entries, size and enabled state can be read and set, and filling applies the text format. `AddFormField` adds new fields inside a bookmark with the field name, and they work with forms protection. |
| Mail merge | Yes | Yes | Yes | Yes | `WordMailMerge.Execute`, batch output, repeating table rows and blocks, conditional blocks, report of unmatched fields, typed template binding. `IF`, `MERGEREC` and `MERGESEQ` are evaluated, and batch merges follow `NEXT`, `NEXTIF` and `SKIPIF`. Data comes from in-memory dictionaries and objects; data sources stored in the document aren't used. |
| Find and replace | Yes | Yes | Yes | Yes | Plain text and regular expressions across split runs, in the body, headers, footers, notes and nested tables, keeping run formatting. |

## Protection, signatures and macros

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Editing restrictions | Yes | Yes | Yes | Yes | Read only, comments, tracked changes and forms, with or without a password, plus read-only recommended and final. Passwords are stored as SHA-512 with 100,000 iterations, and older SHA-1 hashes are verified. The restriction keeps its type when the password changes. `AddEditableRegion` opens a range to everyone or a named editor; `EditableRegions` lists and removes them. |
| Password to open | Yes | Yes | Yes | Yes | Load and save with a password. |
| Package signatures | Yes | Yes | n/a | Partial | `SignPackage`, `InspectSignatures`, `ValidateSignatures` with RSA certificates. Saving after an edit removes or invalidates signatures according to the chosen policy. |
| Macros | Yes | Yes | Yes | Yes | `.docm` round trips; `SetVbaProjectBytes`, `RemoveVbaProject`, `GetVbaProjectBytes`, `GetVbaProject`, `SetVbaProject` and VBA signing. Saving as `.docx` removes macros. Macros are never executed. |

## Whole-document operations

| Capability | Status | API and limits |
| --- | --- | --- |
| Compare documents | Yes | `WordDocumentComparer.Compare` reports what changed and, given an output path, writes the target with the differences as tracked changes or a review report. |
| Append and merge documents | Yes | `AppendDocument` with options for styles, lists, comments and notes. |
| Merge two people's changes | Yes | `MergeChanges(ancestor, incoming)` combines two changed copies of a document into a new one: paragraphs, tables, notes, comments, lists, styles, headers, images and document properties. Text both changed, or both added at the same place, is reported in `OfficeMergeConflictException` and nothing is written. Signed documents are refused. |
| Paragraph ids | Yes | Saving gives new paragraphs an id (`w14:paraId`) in a document whose paragraphs already have them, and keeps existing ids. Documents without ids stay without them. |
| Split documents | Yes | `SplitBySection`, `SplitByHeading`. |
| Other formats | Yes | Legacy DOC, WordprocessingML 2003, RTF, OpenDocument, HTML, Markdown, PDF, Google Docs and Pages through the [compatibility matrix](../Sources/OfficeIMO.Word/COMPATIBILITY.md) and the sibling packages. |
