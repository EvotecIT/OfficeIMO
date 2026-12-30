# OfficeIMO.Rtf guide

This guide covers the `OfficeIMO.Rtf` API beyond the [package README](../Sources/OfficeIMO.Rtf/README.md), which shows installation and a quick start.

## Create and read RTF


```csharp
using OfficeIMO.Rtf;

RtfDocument document = RtfDocument.Create();
document.AddParagraph().AddText("Quarterly report").Bold();
document.AddParagraph("Prepared by OfficeIMO");

string rtf = document.ToRtf();
RtfDocument parsed = RtfDocument.Parse(rtf);
```

`RtfDocument.ToRtf()` writes a normalized semantic document. Use the lossless path when untouched source syntax, unknown destinations, binary payloads, or trailing bytes must remain exact:

```csharp
RtfDocument read = RtfDocument.Load("input.rtf");
read.Save("unchanged-copy.rtf", new RtfSaveOptions { PreserveSource = true });
```

`ToRtf()` returns the RTF text. `OnReport` on `RtfSaveOptions` receives the report for a semantic save that must account for source content that the model cannot retain. The report includes unbound destinations, unsupported stylesheet syntax, style cycles and missing references, read-policy omissions, and stale encapsulated HTML, even when optional read warnings are disabled:

```csharp
string acceptedRtf = read.ToRtf(new RtfSaveOptions {
    LossPolicy = OfficeLossPolicy.Fail,
    OnReport = report => Console.WriteLine(report.Diagnostics.Count)
});
```

The report belongs to that write operation. A lossless copy preserves the original source; it does not apply semantic edits.

Semantic writing materializes supported effective formatting in the body by default, so native readers such as Word use the intended appearance:

```csharp
string nativeOutput = document.ToRtf(new RtfSaveOptions {
    MaterializeStyleFormatting = true
});
File.WriteAllText("native-output.rtf", nativeOutput);
```

This mode writes the effective formatting supported by the semantic model across body paragraphs, tables, headers, notes, and field results. It leaves the source model unchanged. When it materializes inherited or default values, the report contains `RtfNormalizationFormattingInheritanceMaterialized`: the styles and their use stay in the file, so this is information rather than loss, but reopening the output treats those values as direct formatting. Set `MaterializeStyleFormatting = false` to retain editable inheritance in semantic output; native readers may then display inherited formatting differently. Full character effects and effective table-style formatting remain outside this mode's coverage.

`AddFootnote`, `AddEndnote`, and `AddNoteReference` attach notes to their reference runs. Freshly authored documents use mixed-note mode (`\fet2`) unless `Settings.NoteMode` is set explicitly; endnotes are written as `\footnote\ftnalt`. Semantic writing records the authored policy even before the document contains notes, so a footnote added after saving and rereading remains a footnote. An explicitly empty final footnote or endnote paragraph and its paragraph formatting survive semantic save/read cycles without adding another empty paragraph.

On reading, `Settings.NoteMode` retains the declared `\fet` value and stays `null` when the declaration is absent. Parsed documents without `\fet` use the legacy effective mode. The raw note kind and placement declarations remain in the model; the Word bridge projects ordinary notes with absent or section-end placement to endnotes at section end in legacy mode. In modern mode, ordinary notes remain footnotes and `\ftnalt` marks endnotes. Semantic writing retains the parsed note-mode policy.

Modern list bindings use the list tables, and Unicode list markers retain their native character counts.

Word 6/95 legacy paragraph numbering is exposed through `RtfParagraph.LegacyNumbering` and `RtfStyle.LegacyNumbering`. Semantic writing retains the modeled `\pn` controls, marker formatting and text before or after the number. The Word bridge maps supported single-level bullets and decimal lists to editable numbering, retaining start numbers, shared counters and supported marker formatting without changing the RTF model. Higher levels, continuation controls, special cell or section-restart behavior, legacy marker spacing and mismatched cached markers use cached or resolved marker text and report `RtfWordLegacyNumberingFlattened`. The lossless path preserves the original syntax.

Byte, stream, and file reads retain the exact original bytes. `HasOriginalBytes` and `CanWriteLosslessBytes` make that contract observable, and `RtfSaveOptions.PreserveSource` writes those bytes with `Save`, `ToBytes` or `ToRtf`. Character-only input can be written as lossless bytes only when every source character has an exact single-byte representation; the save throws instead of silently transcoding it.

RTF field instructions are tokenized by `RtfFieldCodeSyntax`, including quoted arguments, switches, escapes, and unterminated-token state. Hyperlink projection uses this syntax rather than regular-expression extraction.

RTF editing restrictions are exposed through `RtfDocumentSettings.HasEditingProtection`. `IsContentEncrypted` remains `false`: form, revision, annotation, and read-only protection flags restrict editing behavior but do not encrypt RTF content.

## Paragraph spacing and inheritance


`RtfParagraph.LineSpacing` and `RtfStyle.LineSpacing` take an `RtfLineSpacing` value, which the writer stores as `\sl` and `\slmult`:

| Value | Meaning |
| --- | --- |
| `RtfLineSpacing.AtLeast(height)` | A minimum line height; taller text can enlarge the line. |
| `RtfLineSpacing.Exact(height)` | A fixed line advance; taller text does not enlarge it. |
| `RtfLineSpacing.Multiple(1.5)` | A multiple of single spacing. |
| `RtfLineSpacing.Automatic` | The renderer's natural line spacing. |
| `null` | No direct value; the style or document default applies. |

For example, `paragraph.LineSpacing = RtfLineSpacing.AtLeast(OfficeLength.Points(24))` requests at least 24 points, while `RtfLineSpacing.Exact(OfficeLength.Points(24))` requests exactly 24 points. The Word and PDF adapters preserve this distinction.

Lengths in the RTF model are `OfficeLength` values: indents, spacing, margins, paper size, borders, padding, column widths, tab stops, font sizes and picture sizes. RTF stores most of them in twips and font sizes in half-points, so a value written and read back comes back exactly when it is a whole number of those units. Table and cell preferred widths take an `RtfTableWidth`: `RtfTableWidth.Length(...)`, `RtfTableWidth.Percent(...)` or `RtfTableWidth.Auto`.

Parsed paragraphs retain the RTF stream's active line-spacing and tab-stop state. An omitted line-spacing control resolves to single spacing; a stylesheet reference does not replace that state or restore a tab stop absent from the active stream. After source styles resolve, an absent before/after gap uses zero unless its automatic-spacing flag is true. The source model retains its nullable controls. For paragraphs created through the API, omitted spacing and an empty direct tab-stop list inherit from the selected paragraph style instead. `ResolveParagraphFormatting(...)` exposes the effective values without changing the source paragraph. Writing implicit parsed single spacing and zero non-auto gaps does not report a loss of style inheritance; materializing actual style-supplied values still does.

## Read untrusted RTF


The default OfficeIMO profile has limits sized for large ordinary documents (256 MiB of input, 64 MiB per picture), does not materialize embedded objects or file-table references, and accepts only web and mail hyperlinks. Read uploaded files with the tighter `UntrustedDefaults` and a cancellation token:

```csharp
RtfLoadOptions options = RtfLoadOptions.UntrustedDefaults;
using FileStream input = File.OpenRead("upload.rtf");

RtfDocument read = await RtfDocument.LoadAsync(
    input,
    options,
    cancellationToken: cancellationToken);
```

The untrusted profile accepts 16 MiB of input, 4 MiB per picture and 8 MiB of pictures in total. It caps input bytes and characters, group depth/count, token count, text, binary payloads, images, objects, and semantic block count. A breached limit throws `OfficeLimitExceededException` with a stable `Code`, `LimitName`, `Limit`, `Actual` and `Position`.

The core never fetches external resources. `RtfLoadOptions.CreateCompatibilityProfile()` restores the former unbounded, object-materializing, all-schemes behavior for trusted legacy inputs only.

## Defer picture and object bytes


Set `RtfLoadOptions.DeferBinaryPayloads` to keep picture and object data as immutable source fragments during parsing. The parser still enforces source, group, token, binary declaration and semantic payload limits. Native `RtfImage.ToBytes()`, `RtfObject.ToBytes()` and semantic writing decode bytes when needed. The option defaults to `false` and does not enable `ReadEmbeddedObjects`, which remains `false` by default.

```csharp
using OfficeIMO;
using OfficeIMO.Rtf;

RtfDocument read = RtfDocument.Load("report.rtf", new RtfLoadOptions {
    DeferBinaryPayloads = true
});
using OfficeEmbeddedPayloadInspection payloads = read.InspectEmbeddedPayloads(
    new OfficeEmbeddedPayloadInspectionOptions {
        MaxPayloadBytes = 8L * 1024 * 1024,
        MaxTotalPayloadBytes = 32L * 1024 * 1024,
        MaxReadBytes = 64L * 1024 * 1024
    });
foreach (OfficeEmbeddedPayloadInfo payload in payloads.Payloads) {
    Console.WriteLine($"{payload.Ordinal}: {payload.Id}");
}
using Stream selected = payloads.OpenRead(0, cancellationToken);
```

The session inventories `pict` and `objdata` groups retained in the original syntax, including objects omitted from the semantic document. Its `rtf-source:` locators identify source character positions, not physical byte offsets or OPC relationships. Hexadecimal lengths remain explicitly unknown until a selected read or requested hash completes. Native parser diagnostics still describe source truncation or unsupported syntax; this inventory does not restore groups the parser omitted.

Selected streams and `IncludeSha256` require complete data. Missing, negative, overflowing or truncated `bin` declarations, odd hexadecimal nibbles and non-hexadecimal garbage are refused instead of publishing partial payloads or full hashes. Semantic getters retain their ordinary compatibility behavior. `MaxReadBytes` charges repeated selected reads and hash scans. Session creation snapshots exact source fragments; subsequent semantic or lossless edits do not replace those original-source bytes. Returned streams are read-only, independent buffers that survive session disposal. Objects are never activated, and external content is never fetched. Source and selected-payload limits do not establish a peak-memory guarantee.

Deferred reading rejects `fromhtml` sources containing `pict` or `objdata` before binding because their existing HTML baseline serializes binary semantic content. The default eager profile preserves that behavior; a caller requesting deferral receives `NotSupportedException` for this profile.

## Inspect and remove concealed content


Use `document.InspectContentSafety(...)` before sending an untrusted document to a model or automated reviewer. It reports native hidden runs (`\\v`), deleted revisions, tiny or near-zero-scaled text, resolved low-contrast text, non-primary destinations, and suspicious Unicode controls. These findings describe concealment risk; they do not prove that AI authored the document.

Cleanup is explicit and selection-based. Pass finding identifiers from the inspected report to `document.RemoveSelectedContent(...)`; OfficeIMO removes only matching semantic text runs or exact reviewed Unicode ranges, including ranges inside alternate HTML encapsulation, writes a normalized RTF artifact, and reinspects the result. Use the shared [content-safety support matrix](../Docs/officeimo.content-safety-support-matrix.md) for exact coverage and format-specific limits.

## Require no conversion loss


All adapters use `RtfConversionReport` for preserved, flattened, omitted, and blocked content:

```csharp
var report = new RtfConversionReport();
report.AddReadDiagnostics(read.Diagnostics, "upload.rtf");

// Merge an adapter's report here.
report.Merge(adapterReport);
report.ThrowIfLoss();
```

`ThrowIfLoss()` throws `RtfConversionLossException` whenever a conversion flattened, omitted, blocked, or failed content. For permissive workflows, inspect `report.Diagnostics` and accept only the actions appropriate for that destination.

## Semantic editing


Apply an `OfficeTheme` explicitly when an existing document needs a new appearance:

```csharp
using OfficeIMO;
using OfficeIMO.Rtf;

using RtfDocument document = RtfDocument.Load("notes.rtf");
document.ApplyTheme(OfficeTheme.Boardroom);
File.WriteAllText("notes-styled.rtf", document.ToRtf());
```

The theme changes the native model's typography, paragraph spacing and table decoration. Content, emphasis, code and symbol fonts, lists, fields, page geometry, table widths and merged cells remain attached to their existing objects. Declared repeating rows receive header styling. New typography and padding can change wrapping and pagination. Export this model with the existing adapters to carry the selected appearance into Word, HTML or PDF; ordinary reads and conversions do not apply a theme.

RTF stores RGB colors without alpha. Reapplying a theme during the same editing session retains the distinction between theme fonts and authored code fonts; after saving and reopening, loaded formatting is treated as authored formatting.

Semantic editing produces normalized RTF and is the simplest option when the document meaning is more important than its original control-word layout:

```csharp
RtfDocument document = RtfDocument.Load("input.rtf");

document.AddParagraph("Confidential", index: 0);
document.MoveBlock(0, document.Blocks.Count - 1);
document.ReplaceAll("Contoso Ltd.", "Contoso Europe");
document.ReplaceBookmarkText("CustomerName", "Contoso Europe");

RtfDocument independentCopy = document.Clone();
RtfDocumentMergeResult merge = document.AppendDocument(otherDocument);
merge.Report.ThrowIfLoss();
```

`AppendDocument` imports fonts, colors, paragraph and character styles, list definitions and overrides, revision authors, blocks, tables, and notes. List resources are discovered through notes, fields, object fallbacks, and text boxes as well as body and table content. Imported resource IDs are remapped, and style inheritance and numbering remain attached to the imported content. File references, XML namespaces, document variables, custom properties, and document information are retained. Conflicting document metadata keeps the destination value and produces an omission diagnostic. Appending into the destination's layout reports source document/section layout and header/footer omission.

An empty destination adopts source document-wide settings where it has no explicit value. When content is combined, destination settings remain in effect and differences are reported as `RtfMergeDocumentSettingsFlattened`, including tab width, facing pages, and editing protection. `PreserveSections` cannot retain separate document-wide settings. Page, word, and character counts are cleared when they no longer describe combined content, with `RtfMergeStatisticsInvalidated`. Alternate source HTML is omitted and reported because it does not describe the merged semantic document.

To retain the source's page setup, columns, and header/footer stories, use section-preserving append:

```csharp
RtfDocumentMergeResult merge = document.AppendDocument(otherDocument,
    new RtfDocumentMergeOptions { PreserveSections = true });
merge.Report.ThrowIfLoss();
```

An appended document starts with its own header/footer stories and page defaults. `GetEffectivePageSetup(section)` resolves document defaults beneath a section's explicit settings. `ToRtf()` reports when mixed page orientation requires materializing a document-wide landscape default as section settings.

## Lossless structural editing


`RtfLosslessEditor` changes selected syntax nodes while retaining every untouched node:

```csharp
RtfLosslessEditor editor = RtfDocument.Load("input.rtf").EditLossless();

editor.ReplaceAll("Old text", "New text");
editor.Property(RtfDocumentPropertyField.Title, "Updated title");
editor.AddParagraph("Appended note");
editor.ReplaceImage(0, replacementImage);
editor.ReplaceDestinationContent("header", @"\pard Updated header\par");

editor.Save("edited.rtf");
```

Root nodes can also be added, removed, or moved with `AddRtf`, `RemoveRootNodes`, and `MoveRootNodes`. Those APIs are syntax-indexed; bookmark and rich-text operations belong to the semantic model.

## Encoding and interoperability


The reader supports Unicode escapes, single-byte Windows code pages 874 and 1250-1258, IBM 437/850, Mac Roman, and East Asian Windows code pages 932/936/949/950. Font charset changes can switch the active decoder within a document. Unsupported code pages emit diagnostic `RTF103` and use the documented Windows-1252 fallback while lossless source remains intact. Normalized writing supports Unicode fallback widths (`\uc`) from 0 through 8; lossless source export preserves larger incoming values without expanding them.

Interoperability coverage includes RTF produced by Microsoft Word, Outlook, LibreOffice, Google Docs, macOS TextEdit/RTFD, an Epic EHI export, CRM and helpdesk workflows, and GemBox.Document. Each external sample is exercised through bounded reading, web-safe HTML, Markdown, and diagnostic-preserving Word conversion. See the [RTF support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.rtf-support-matrix.md) for exact producer classifications and known limits.

## Dependency footprint

- **External:** No third-party RTF engine. `System.Text.Encoding.CodePages` supplies legacy encodings.
- **OfficeIMO:** `OfficeIMO.Core`. Lexing, parsing, semantic binding, editing, and writing are first-party.

See the [complete OfficeIMO package map](../README.md) for related formats and conversion paths.
