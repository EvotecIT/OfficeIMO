# OfficeIMO Word support matrix

Last reviewed: 2026-12-04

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
| Core properties | Yes | Yes | Yes | Yes | `BuiltinDocumentProperties`. |
| Extended properties | Partial | Yes | Partial | Yes | `ApplicationProperties`; company, manager and similar fields are writable. Page, word and character counts aren't recalculated on save. |
| Custom properties | Yes | Yes | Yes | Yes | `CustomDocumentProperties` with typed values. |
| Document variables | Yes | Yes | Yes | Yes | `DocumentVariables`. |
| Document statistics | n/a | Partial | n/a | n/a | `Statistics` counts words, characters, paragraphs, tables and images from the content. `Pages` comes from the saved extended properties, so it is empty or stale for new and edited documents; use `NUMPAGES` with layout pagination for a real page count. |
| Compatibility settings | Yes | Yes | Yes | Yes | `Compatibility` exposes the compatibility mode and three layout options; other settings are preserved. |
| Themes | Yes | Yes | Yes | Yes | `ApplyTheme`, theme colours and fonts. |
| Templates | Yes | Yes | Yes | Yes | `.dotx` and `.dotm` load and save; `ConvertDotxToDocx`; style import from another document. |
| Attached template | No | No | Partial | Yes | Removed by `ConvertDotxToDocx` and `RemoveHiddenData`; it can't be set or read. |
| Building blocks and glossary | No | No | No | Yes | The glossary part is kept; there is no AutoText or Quick Parts API. Built-in cover pages, watermarks and page numbers use the engine's own building blocks. |
| Strict Open XML | n/a | Yes | Yes | Partial | Strict documents load and edit; they are saved in the Transitional form. |

## Styles and formatting

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Paragraph, character and table styles | Yes | Yes | Yes | Yes | Built-in style library, `Styles.AddParagraphStyle`, `AddCharacterStyle`, `AddTableStyle`, `Remove` (dependants are rebased), `Import` with conflict modes. Localized built-in style names resolve. |
| Style inheritance | Partial | Partial | Yes | Yes | `BasedOnStyleId`, `NextStyleId` and `LinkedStyleId` are exposed. There is no public API for the resolved, effective formatting of a paragraph or run. |
| Latent styles | No | No | No | Yes | Kept in the styles part; not addressable. |
| Run formatting | Yes | Yes | Yes | Yes | Fonts per script, size, colour, theme colour, highlight, shading, bold, italic, underline styles, single and double strikethrough, caps, small caps, superscript, subscript, spacing, scale, kerning, hidden text, emboss, shadow, outline and language. |
| Paragraph formatting | Yes | Yes | Yes | Yes | Alignment, indentation, spacing and line rules, keep with next, keep lines together, widow control, page break before, borders, shading, tab stops and right-to-left paragraphs. |
| Proofing | Partial | Partial | Partial | Yes | `DoNotCheckSpellingOrGrammar` on runs; document-level proofing state isn't exposed. |
| East Asian typography | Partial | Partial | Partial | Yes | East Asian fonts and character spacing control. East Asian layout, ruby and line-breaking rules aren't exposed. |
| Hyphenation | No | No | No | Yes | Automatic hyphenation and hyphenation zone settings are kept but not exposed. |

## Lists

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Bulleted and numbered lists | Yes | Yes | Yes | Yes | `AddList` with built-in styles, `AddItem` with list levels. |
| Custom list definitions | Yes | Yes | Yes | Yes | `AddCustomList`, `AddCustomBulletList`, `WordListLevel`. |
| Restart and start values | Yes | Yes | Yes | Yes | Restart rules across parent levels and explicit start numbers. |
| Picture bullets | Yes | Partial | No | Yes | `AddPictureBulletList`; the bullet image can't be read or replaced. |
| Remove and clone lists | n/a | n/a | Yes | Yes | `WordList.Remove`, `Clone`. |

## Sections and page layout

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Page size and orientation | Yes | Yes | Yes | Yes | Presets and custom sizes per section. |
| Margins and gutter | Yes | Yes | Yes | Yes | Presets and physical units. |
| Columns | Yes | Yes | Yes | Yes | Equal or individual widths and gaps, separator line. |
| Section breaks | Yes | Yes | Yes | Yes | `AddSection` with next page, continuous, odd and even page breaks; `RemoveSection`, `CloneSection`. |
| Page borders | Yes | Yes | Yes | Yes | Built-in and custom borders per section. |
| Page background | Yes | Yes | Yes | Yes | Colour or image through `Background`. |
| Watermarks | Yes | Yes | Yes | Yes | Text and image watermarks; read, recolour and remove. |
| Line numbering | No | No | No | Yes | Kept unchanged; no API. |
| Vertical alignment of a section | No | No | No | Yes | Kept unchanged; no API. |
| Cover pages | Yes | Partial | Partial | Yes | Built-in cover page designs with bound document properties. |

## Headers, footers and page numbers

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Default, first and even headers and footers | Yes | Yes | Yes | Yes | `AddHeadersAndFooters`, `DifferentFirstPage`, `DifferentOddAndEvenPages`; per section, with removal of individual parts. |
| Link to previous | Partial | No | No | Yes | A section without its own header inherits the previous one, and splitting a document materializes inherited headers. The link can't be read or changed. |
| Page numbers | Yes | Yes | Yes | Yes | `AddPageNumber` styles, restart per section and number formats (Arabic, Roman, letters, custom). |

## Fields and references

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Fields | Yes | Yes | Yes | Yes | `AddField` with `WordFieldType`, `WordFieldCode` or `WordFieldBuilder`; simple, complex, split and nested fields are read through `Fields` and `InspectFields`. Unknown field types are kept and reported. |
| Field update | n/a | n/a | Yes | Yes | `UpdateFields` and `UpdateFieldsAndGetReport` evaluate page numbers, dates, document properties, `REF`, `PAGEREF`, `NOTEREF`, `SEQ`, formulas and statistics. `IF`, `COMPARE`, `STYLEREF`, `ASK` and `FILLIN` are reported, not evaluated. Exact page numbers need `UseLayoutPagination`, which uses the layout engine from `OfficeIMO.Word.Pdf`. |
| Table of contents | Yes | Yes | Yes | Yes | `AddTableOfContent`, `RefreshEntries`, levels, regeneration with page numbers through field update. |
| Table of figures and captions | Partial | Partial | No | Yes | Caption numbering uses `SEQ` fields and `RefreshCaptionList`; there is no single API to insert a caption. |
| Index | Partial | Yes | Yes | Yes | `XE` entries, `RefreshIndex`, concordance files. Without layout pagination, page numbers are estimated from explicit breaks. |
| Bookmarks | Yes | Yes | Yes | Yes | `AddBookmark`, `Bookmarks`. |
| Cross-references | Yes | Yes | Partial | Yes | `AddCrossReference` to bookmarks and headings. |
| Hyperlinks | Yes | Yes | Yes | Yes | External URLs, e-mail links and internal anchors; `HyperLinks`, `Remove`. |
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
| Replace picture content | No | n/a | No | n/a | A picture has to be removed and added again. Picture content controls do accept new images. |
| Shapes and groups | Yes | Yes | Yes | Yes | `AddShape`, `AddShapeDrawing`, `Shapes`, shape groups. |
| Text boxes | Yes | Yes | Yes | Yes | DrawingML and VML text boxes with autofit options. |
| WordArt | No | Partial | No | Yes | Kept unchanged and drawn in PDF export; not authored. |
| Charts | Yes | Yes | Yes | Yes | Bar, column, line, area, pie, doughnut, scatter, bubble, radar, the 3-D bar, line, area and pie variants, and combo charts. Loaded charts accept new data, series values and names. Stock, surface and the newer chart types (waterfall, histogram, treemap and others) aren't authored. |
| SmartArt | Partial | Yes | Partial | Yes | Six layouts (basic process, hierarchy, cycle, picture organization chart, continuous block process and a custom layout), with node insertion, removal and text edits. |
| Equations | Yes | Yes | Yes | Yes | `AddEquation` and the shared math model, including LaTeX and MathML input. |
| Embedded objects | Yes | Yes | Yes | Yes | OLE objects and attached files; payloads can be hashed, replaced and removed. |
| Imported HTML, RTF and DOCX fragments | Yes | Yes | Yes | Yes | `AddEmbeddedDocument`, `AddEmbeddedFragment`. |

## Notes, review and forms

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Footnotes and endnotes | Yes | Yes | Yes | Yes | `AddFootNote`, `AddEndNote`, numbering and placement properties. |
| Comments | Yes | Yes | Yes | Yes | `AddComment`, replies, threads, resolved state, `Remove`, `RemoveAllComments`. Comment authors aren't written to the people part. PDF export draws comments in Word's markup pane. |
| Reading tracked changes | n/a | Yes | n/a | Yes | `InspectReview`, `GetRevisionsByAuthor`, `WordRevisionInfo`. |
| Accepting and rejecting changes | n/a | n/a | Yes | Yes | All changes, or filtered by author, type, date, ID or paragraph. |
| Recording tracked changes | Partial | Yes | n/a | Yes | `AddInsertedText` and `AddDeletedText` write insertions and deletions; document comparison produces a full redline. Setting `TrackChanges` turns tracking on for people editing in Word but doesn't record changes made through the API. Formatting changes aren't recorded. |
| Content controls | Yes | Yes | Yes | Yes | Text, check box, drop-down list, combo box, date picker, picture and repeating section; lookup by alias or tag. |
| Content controls bound to custom XML | No | Partial | Yes | Yes | Existing bindings are refreshed from their custom XML part; new bindings and custom XML parts can't be created. |
| Legacy form fields | No | No | No | Yes | Text, check box and drop-down form fields are kept and drawn in PDF export; they can't be read or filled. |
| Mail merge | Yes | Yes | Yes | Yes | `WordMailMerge.Execute`, batch output, repeating table rows and blocks, conditional blocks, report of unmatched fields, typed template binding. Data comes from in-memory dictionaries and objects; data sources stored in the document aren't used, and `IF`, `NEXT`, `NEXTIF` and `SKIPIF` are detected but not evaluated. |
| Find and replace | Yes | Yes | Yes | Yes | Plain text and regular expressions across split runs, in the body, headers, footers, notes and nested tables, keeping run formatting. |

## Protection, signatures and macros

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Editing restrictions | Yes | Yes | Yes | Yes | Read only, comments, tracked changes and forms, plus read-only recommended and final. The password uses the legacy SHA-1 hash. A restriction needs a password, and changing the password resets the restriction to read only. Editable regions for specific users aren't supported. |
| Password to open | Yes | Yes | Yes | Yes | Load and save with a password. |
| Package signatures | Yes | Yes | n/a | Partial | `SignPackage`, `InspectSignatures`, `ValidateSignatures` with RSA certificates. Saving after an edit removes or invalidates signatures according to the chosen policy. |
| Macros | Yes | Yes | Yes | Yes | `.docm` round trips; `AddMacro`, `RemoveMacro`, `ExtractMacros`, `ReadVbaProject`, `SetVbaProject` and VBA signing. Saving as `.docx` removes macros. Macros are never executed. |

## Whole-document operations

| Capability | Status | API and limits |
| --- | --- | --- |
| Compare documents | Yes | `WordDocumentComparer.Compare` reports what changed and, given an output path, writes the target with the differences as tracked changes or a review report. |
| Append and merge documents | Yes | `AppendDocument` with options for styles, lists, comments and notes. |
| Split documents | Yes | `SplitBySection`, `SplitByHeading`. |
| Other formats | Yes | Legacy DOC, WordprocessingML 2003, RTF, OpenDocument, HTML, Markdown, PDF, Google Docs and Pages through the [compatibility matrix](../Sources/OfficeIMO.Word/COMPATIBILITY.md) and the sibling packages. |
