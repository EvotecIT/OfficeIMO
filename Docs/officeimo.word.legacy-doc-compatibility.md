# DOC and DOCX compatibility

OfficeIMO.Word provides first-party, dependency-free support for Office Open XML `.docx` and the supported Word 97-2003 binary `.doc` subset. Microsoft Word, COM automation, LibreOffice, and third-party conversion libraries are not used at runtime.

This document is the current capability contract.

Native DOC uses the legacy behavior for a manual page break at the end of a paragraph: the paragraph mark moves onto the next page and consumes its line height and after spacing. Import projects this behavior through `CompatibilitySettings.SplitPageBreakAndParagraphMark = true` and Word 2003 compatibility mode, so DOCX and PDF conversion retain it. Native DOC saving rejects an explicitly disabled value. Use DOCX to retain `false`; Word 2013 compatibility mode ignores this stored setting during layout.

## Import Word 6 and Word 95 documents

Load an unencrypted, non-fast-saved Word 6 or Word 95 document with `WordDocument.Load`. The supported File Information Block versions are 101 and 104. Edit-protected files are rejected.

Text recovery supports Windows-1252 and active fonts that select Windows-1250 through `EASTEUROPE_CHARSET` (238) or Windows-1257 through `BALTIC_CHARSET` (186), including inherited fonts and running stories. Czech language identifier `0x0405` also selects Windows-1250 when the active font leaves its charset unresolved (0 or 1). Symbol fonts, other font code pages and unqualified language fallbacks remain outside this profile. The unchanged OpenOffice-produced `Bug60936.doc` fixture qualifies the Central European text recovery; its unrelated unsupported formatting and bookmarks still require an explicit loss policy.

Import projects body paragraphs, paragraph styles and their inheritance, character formatting, simple tables, tracked text revisions, and the default tab stop into editable Word content.

Section layout retains supported section starts, paper dimensions, orientation, margins, gutter, header/footer distances, columns, vertical alignment and page-number settings. Default, first-page and even-page headers and footers retain supported paragraphs, tables and fields. Running stories use the source document's formatting and font-code-page checks. Explicit paragraph tabs, spacing, and supported single, double, dotted and dashed paragraph/table borders remain editable. Paragraph border clears, border shadows, thick borders and range-based tab changes are reported as unsupported formatting.

Automatic footnotes and endnotes retain their body references, multiple paragraphs, literal spaces and tabs, and supported paragraph and run formatting through the existing `FootNotes`, `EndNotes` and `Inspect()` APIs. Common document note settings retain supported numbering formats, starting values, restart rules and placement. Cached note fields use the same supported instruction and lock grammar as other stories. Custom note marks, additional note-reference markers, note tables and unprojected separator stories retain explicit loss diagnostics; unsupported numbering or placement reports `doc-word69-note-settings`.

Use a note's `TextParagraphs` for visible text grouped by top-level paragraph, including blank paragraphs, tabs and cached field results. Its `Paragraphs` collection exposes live run handles for editing, so several entries can belong to the same paragraph. Both properties return `null` when the referenced ordinary note body cannot be resolved.

Legacy nonbreaking (`0x1E`) and discretionary (`0x1F`) hyphens retain U+2011 and
U+00AD in body and note text, including their original source positions.
Automatic hyphenation and line layout have separate contracts.

The Core decoder retains every Windows-1257 table value, including the private-use
round-trip values U+F8FC/U+F8FD for bytes `0xA1`/`0xA5`. After resolving the active
code page, the Word visible-text profile reports decoded C1 controls
(U+0080–U+009F) or U+FFFD as `doc-word69-text-codepage-unsupported`; strict saving
blocks the reported loss. This covers undefined Windows-1250/1252/1257 slots
that decode to those values, including the Western fallback when font metadata
is absent. Font charset 0 or 1 with an unqualified language fallback retains its
loss report. Decoded code points alone do not qualify their font appearance.

The [independent Word 6 note fixture](../Sources/OfficeIMO.TestAssets/Documents/LegacyDocCorpus/word69-notes/apache-openoffice-4.1.17-notes.oracle.json) qualifies both note kinds, anchors, multiple paragraphs, literal tabs and selected formatting in the actual binary input. Independent Word 95 qualification covers automatic footnotes. Word 95 endnotes have binary-grammar regression coverage; qualification against an independently produced original remains [open](ROADMAP.md#legacy-word-note-qualification).

Supported page-count, date/time, document-property, `FILENAME` and `STYLEREF` fields retain their editable representation. Filename and style references retain the source instruction, switches and cached text. Cached result runs retain their formatting and revision marks in DOCX. A style reference without a matching projected source style is reported explicitly. Unsupported or localized field instructions retain cached text under an explicit loss policy. Import does not evaluate fields.

Declared field tables retain supported field locks in body and header/footer stories. The inverse field-code/result display preference (`fDiffer`) has no projected view-state equivalent and reports `doc-field-display-approximation`; the instruction and cache remain available under an explicit loss policy. Private and OLE-backed field-result states also report unsupported field state. Files without declared field tables retain the existing text-carrier import behavior without asserting a known lock state. The older lock grammar is source-qualified for versions 101 and 104; an independently produced locked Word 6/95 fixture remains unqualified.

`EQ` fields, including equations displayed inside hyperlinks, retain their source instructions and cached runs. Their native Word appearance is unqualified across regional settings: a fraction argument delimiter accepted on one system can display an error on another. Import reports `doc-word69-equation-appearance-unqualified` at the source character position, so saving requires `LossPolicy = OfficeLossPolicy.Report`. Import does not rewrite the equation instruction to match the target locale.

    using OfficeIMO.Word;

    using WordDocument document = WordDocument.Load("archive.doc");
    document.Save("editable.docx");

Save to a separate DOCX path. Word 6/95 sources have no associated save path and binary DOC output is unavailable for those documents. Review `LegacyDocUnsupportedFeatures` before conversion. Strict DOCX saving blocks when the reader reports lost content, including pictures, embedded objects, unqualified note content or settings, comments, text boxes, legacy numbering, unsupported formatting, or text that uses another font code page. Set `WordSaveOptions.LossPolicy` to `OfficeLossPolicy.Report` only when those reported losses are acceptable.

## Normal API

Use `WordDocument` for modern DOCX and Word 97–2003 binary DOC:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using WordDocument document = WordDocument.Load("input.doc");
Console.WriteLine(document.SourceFormat); // WordFileFormat.Doc

document.Save("output.docx");
document.Save("copy.doc", new WordSaveOptions {
    LossPolicy = OfficeLossPolicy.Report
});

byte[] docx = document.ToBytes();
byte[] doc = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });
```

For an independent copy that does not change the current document association, use `SaveCopy`. For a writable stream, pass `new WordSaveOptions { Format = WordFileFormat.Docx }` or `new WordSaveOptions { Format = WordFileFormat.Doc }` to `Save(stream, options)`.

To review import findings before editing or saving, set `OnReport` on the load options:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

OfficeConversionReport report = null!;
using WordDocument imported = WordDocument.Load("input.doc",
    new WordLoadOptions { ReportUnsupportedContent = true, OnReport = r => report = r });

foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
report.ThrowIfLoss();

imported.AddParagraph("Reviewed for migration.");
imported.Save("output.docx");
```

The normal load/save contract is:

- content, not only the extension, determines the source format;
- an existing writable destination is replaced, and a read-only destination is never replaced;
- normal saves block unsupported or preserve-only legacy content unless loss is explicitly allowed;
- output is staged and committed atomically, so a failed save does not expose a partial file;
- cross-family OLE input, such as XLS passed to Word, is rejected with a format-specific error.

Call `report.ThrowIfLoss()` before saving when any reported import loss must block output. Set `LossPolicy = OfficeLossPolicy.Report` on `WordSaveOptions` only after reviewing and accepting the reported legacy features.

## DOC import capability

The DOC reader projects supported content into the normal OfficeIMO Word model. Current covered families include:

| Family | DOC to DOCX behavior |
|---|---|
| Paragraphs, runs, tabs, line/page/column breaks | Projected |
| Common character and paragraph formatting | Projected |
| Built-in and custom paragraph styles | Projected |
| Supported list definitions, marker formatting, starts and instance restarts | Projected; missing, malformed or unsupported definitions report numbering loss |
| Simple and supported nested tables | Projected |
| Sections, page setup, headers, and footers | Projected, including supported tables in default, first-page, and even-page stories |
| Bookmarks and supported internal/external hyperlinks | Projected |
| Static and supported field display results | Projected |
| SECTIONPAGES fields | Projected as editable fields, retaining the source instruction, format switches and cached result |
| FILENAME and STYLEREF fields | Projected as editable fields, retaining the source instruction, switches and cached text |
| Footnotes and endnotes, including supported formatting | Projected |
| Comments with readable comment tables | Projected |
| Revision-tracking settings | Projected |
| Scalar core, application, and custom properties | Projected |
| Supported inline pictures and inset source crops | Projected as editable images; unsupported transforms and effects are diagnosed |
| Floating drawings, text boxes, and richer visual payloads | Diagnosed as preserve-only unless a supported projection exists |
| VBA, ActiveX, embedded packages, and OLE objects | Diagnosed as preserve-only |
| Damaged, encrypted, or unsupported binary structures | Rejected or diagnosed before output |

A readable feature is not automatically writable to DOC. DOCX can represent a broader model than the native DOC writer.

## Native DOC write capability

The native writer covers the tested binary subset, including paragraphs and runs, common formatting, styles, sections and page setup, supported headers and footers, simple tables and supported nesting, bookmarks, supported hyperlinks and static fields, footnotes and endnotes, and scalar document properties.

Each run and style keeps its separate fonts for Latin, other Western, East Asian and complex scripts. List levels that a document leaves undefined are written without a number, and a paragraph with an undefined style uses Normal. A comment that no text refers to, a picture bullet and a link from a numbering definition to a list style have no DOC equivalent: strict saving refuses them, and saving with `LossPolicy = OfficeLossPolicy.Report` leaves them out and reports them. A linked list style keeps its levels.

Default, first-page, and even-page headers and footers retain supported tables as editable rows and cells, alongside ordinary story paragraphs. Their tables use the same width, merge, border, palette-shading, nesting, and formatting limits as body tables. Hyperlinks and inline pictures resolve against the containing header or footer part, including pictures within supported nested tables.

SECTIONPAGES fields remain editable through native import and save in the body, supported table cells, headers, footers, footnotes and endnotes. Simple and supported adjacent-run complex fields retain their instruction, format switches, cached result and result formatting. The binary writer emits the parsed SECTIONPAGES field type. A field without a cached result receives a placeholder of `1`; import and native saving do not calculate pagination. `InspectFields()` exposes the imported instruction and cached text, and the existing typed `AddField(WordFieldType.SectionPages, ...)` API authors the field. Layout-dependent field evaluation and PDF rendering have separate contracts.

Word 97–2003 native saving retains supported field caches as separate formatted runs, including basic tracked insertions and deletions and bookmark offsets within the result. Nonempty `PAGE` and `NUMPAGES` caches retain their stored text and instruction switches. Imported `PAGE` results use editable fields whose cached text is exposed through `Paragraph.Text`; import does not replace that text with an empty page-number run or calculate the current page. `AddPageNumber` authors fields through the normal field API.

Native writing retains an empty cache for supported non-count fields, including note fields and equations; absent `PAGE`, `NUMPAGES` and `SECTIONPAGES` caches use the existing placeholder `1`. Native import has a narrower profile: supported non-count fields and `PAGE`/`NUMPAGES` with empty results, either after a separator or without a result separator, are not yet projected as editable fields. This includes `HYPERLINK` targets or anchors without cached display text. Main, header/footer, footnote, endnote, readable comment and readable body-textbox sources report `doc-field-empty-result-unprojected` with the instruction, story and source positions; strict saving blocks their omission unless `LossPolicy` is `Report`. Empty `SECTIONPAGES` remains editable and uses its existing placeholder. Unreadable comments/body textboxes and header/footer textboxes retain their whole-story loss reports. Native writing support does not qualify an empty-cache import round trip.

Supported field locks survive native import, DOCX save/reopen and native resave across body paragraphs, tables, headers, footers, footnotes and endnotes. Locking prevents recalculation; import and save do not evaluate the field. Native cache edit-history flags receive an informational disposition and are not interpreted as a DOCX invalidation (`dirty`) flag. Native saving retains the stored instruction and cache for newly authored fields; it does not evaluate or preserve a per-field DOCX update request. Malformed or mismatched declared field tables report a strict loss rather than assuming the field is unlocked.

Lists retain supported native numbering formats, marker text, alignment, suffixes, paragraph/run formatting, abstract starting values and per-instance start or formatting overrides. An explicit instance restart takes precedence over the abstract start. Native definitions contain level 0 alone or all nine levels; starts range from 0 through 32,767 and instance IDs from 1 through 32,767. Sparse instance IDs keep their paragraph references. A marker can contain at most one placeholder per available level: one at level 0, two at level 1, up to nine at level 8. Linked numbering styles, picture bullets, section-break restarts, unsupported level properties and references to absent instances or levels raise `NotSupportedException` before output is committed. Missing or malformed binary list tables produce a `Numbering` entry in `LegacyDocUnsupportedFeatures`; review that loss before explicitly allowing output.

List-tab alignment and positions remain editable when importing native numbering definitions, saving DOC, or projecting to DOCX. Native import reads Word's list-level tab additions in `sprmPChgTabs` when that operation has no range deletions. Paragraph, style and numbering tabs share the native alignment and leader mapping, including list tabs. Native output sorts tab positions and accepts up to 64 additions and 64 clears per tab operation, subject to the binary operand size limit. Larger tab sets raise `NotSupportedException`; save as DOCX to retain them. Native `sprmPChgTabs` operations containing range deletions are not projected. Retaining the tab metadata alone does not qualify numbering layout compatibility options in PDF output.

Supported nested tables retain their cell boundaries, multiple paragraphs per cell, widths and row/cell settings. Native output containing nested tables declares the Word 2000 binary format so Microsoft Word interprets the nested grid. Documents without nested tables retain the Word 97 format declaration.

Table layout retains each format's default. A DOC table without an AutoFit flag imports with `LayoutMode` set to `Fixed`. When saving DOCX content as DOC, an omitted layout setting retains DOCX's AutoFit behavior. `LayoutMode` reads direct settings, named table styles, their base styles and the document's default table style. Explicit and supported inherited layout settings take precedence over the format default. PDF conversion also retains the effective layout algorithm; preferred cell widths remain sizing inputs when layout defaults to AutoFit.

The writer also covers supported inline pictures and inset source crops. `OptimizeImages` can downsample or recompress their projected media before a native DOC save. Default fonts and Normal style formatting are materialized in the native stylesheet, including multiple, exact and at-least line spacing. Exact line spacing accepts 1–31,680 twips; exact zero is unrepresentable in DOC and is rejected before writing output. Paragraph boundaries are retained even when adjacent paragraphs have identical formatting.

Paragraph and style pagination flags retain explicit false values as well as true values. This includes page-break-before, keep-with-next, keep-lines-together, widow/orphan control, contextual spacing, line-number suppression, hyphenation suppression, and mirrored indentation. Direct outline levels retain values 0–9, including body text (9); built-in Heading styles retain their required heading levels. These are file-format preservation contracts; fixed-layout export has separate rendering limits.

Direct run and paragraph-mark highlighting retain their formatting. Word's style and numbering-symbol properties do not permit highlight. Prohibited highlight detected in a Word 97–2003 paragraph style reports `doc-stylesheet-invalid` and the `doc-style-highlight-unsupported` omission. Source list-marker highlight reports `doc-numbering-marker-format-unsupported`. The importer retains other supported formatting. Saving these imports as DOCX requires an explicit loss policy. Native DOC saving rejects highlight in style or numbering-symbol properties before changing the destination.

Page setup retains section gutter widths and right-edge gutter settings. Document options retain the default tab interval, mirrored margins and top gutters alongside revision tracking and odd/even header selection.

Native DOC output retains footnote and endnote placement, numbering format, starting number and restart policy. The emitted Word 97 and Word 2000 formats store these options for the whole document. Sections with different effective note options refuse the save with `OfficeConversionException` under either loss policy; save as DOCX to retain those section-specific settings. When importing later Word formats, the reader uses the effective FIB version and retains their authoritative section note settings.

DOC import retains literal spaces following a footnote or endnote reference in editable runs and DOCX output, including their formatting, revisions and bookmark positions. Native DOC output retains an explicit leading space without adding another separator. When a note has no leading literal space, native output keeps the existing one-space separator default; this normalizes an exact zero-space DOCX source to one space. DOCX saving preserves the literal zero-space source.

Each section retains its own start type: continuous, next-column, next-page, odd-page, or even-page. Native section marks remain distinct from manual page breaks within paragraphs. An empty section-mark paragraph retains its paragraph and paragraph-mark formatting; import attaches the section to that paragraph without adding another terminator. `AddSection()` continues page numbering; explicit numbering restarts remain properties of the new section. PDF and image export resolve odd/even starts and numbering restarts through their layout engines.

The writer preflights the complete document before committing output. Unsupported destination features, including floating drawings, rotated or mirrored inline pictures, unsupported image effects, embedded objects, and richer table/story structures, follow `LossPolicy`: the default refuses the save with `OfficeConversionException`, listing every such item and leaving an existing destination intact, and `Report` writes the file without them and lists each one. Document settings the format can't express refuse under either policy, and `NotSupportedException` remains for documents no DOC file can hold, such as Word 6/95 sources. The [generated capability matrix](Compatibility/generated/word-legacy-doc.md) lists the current feature families.

When an application needs a non-throwing gate before selecting a destination, run the real encoder without committing a file:

```csharp
DocWriteAssessment assessment = document.AssessLegacyDocWrite();
if (assessment.IsSupported) {
    document.Save("output.doc");
} else {
    Console.WriteLine($"{assessment.DiagnosticCode}: {assessment.Message}");
}
```

`AssessLegacyDocWrite()` intentionally executes the same native encoder as `Save`/`ToBytes`, so its answer cannot drift from a second hand-maintained feature checklist. It allocates the candidate DOC bytes and reports their encoded size, but does not commit an artifact.

This is practical feature parity, not a claim that arbitrary DOCX packages can be represented in the older DOC format.

## Detailed import assessment

Normal application code can read the conversion report through `OnReport`:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

OfficeConversionReport report = null!;
using WordDocument document = WordDocument.Load("input.doc", new() { OnReport = r => report = r });
foreach (OfficeDiagnostic diagnostic in report.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
report.ThrowIfLoss();
```

Load options use `MaxInputBytes` and `ReportUnsupportedContent`. Conversion diagnostics describe recognized source features and any loss during projection into the editable document. Keep `ReportUnsupportedContent` enabled when using `report.ThrowIfLoss()` as an import gate. Import limits are selected from the detected physical content, even when a source has a misleading extension.

## Validation

The normal automated test lane is dependency-free. Optional desktop Word validation is explicitly skipped unless `OFFICEIMO_RUN_LEGACY_DOC_COM_VALIDATION` is enabled. When enabled, missing Windows, Word, or required corpus inputs fail the lane instead of producing a false pass.
