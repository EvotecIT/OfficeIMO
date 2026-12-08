# OfficeIMO.Word compatibility

This matrix describes the current Word contract. “Partial” means useful behavior exists with an explicit preservation, rendering, signing, or interoperability boundary. Open Word work is tracked in the repository [roadmap](../../Docs/ROADMAP.md).

## Formats

| Format | Current contract | Boundary |
| --- | --- | --- |
| DOCX/DOCM/DOTX/DOTM | Native create, load, inspect, edit, preserve, and save through `WordDocument` | Unknown or preservation-sensitive parts are reported before edit-heavy workflows |
| DOC/DOT | First-party binary import, supported native writer subset, guarded DOC/DOCX conversion, feature reporting, and source-preserving fallbacks | Unsupported binary features remain diagnosed, preserved, visually represented, or blocked according to compatibility policy |

The detailed legacy contract is documented in [DOC/DOCX compatibility](../../Docs/officeimo.word.legacy-doc-compatibility.md) and [Word/Excel interoperability](../../Docs/officeimo.word-excel-interoperability.md).

## Document capabilities

| Area | Status | Current contract and boundary |
| --- | --- | --- |
| Create/load/save | Supported | File, byte, and caller-owned stream workflows share the normal lifecycle vocabulary and deterministic save behavior |
| Paragraphs, runs, styles, lists, tables, sections | Broad | Code-first authoring and common imported-document editing are supported; Word-exact layout and every producer-specific style cascade are not claimed |
| Styles and theme | Supported | Per-document paragraph, character and table styles: list, create, edit, inherit, apply, remove and import from documents or templates with keep, overwrite or rename conflict handling. Theme colour scheme, major and minor Latin fonts and theme import; East Asian and complex-script theme fonts and the theme's format scheme are preserved, not edited |
| Headers, footers, notes, fields, variables, bibliography | Broad | Common authoring, readback, editing, and preservation paths are available with structured diagnostics for unsupported shapes |
| Images, drawings, charts, shapes, and SmartArt | Partial | Common images, charts, shapes, and shared Drawing export are supported; advanced anchoring, imported chart mutation, SmartArt editing, grouping, and Word-exact layout remain bounded |
| Templates and mail merge | Broad | Merge fields, conditionals, repeated rows/blocks/sections, content controls, Custom XML binding, validation, batch output, and formatting-preserving replacements are covered by the [scenario matrix](../../Docs/officeimo.word-template-mail-merge-scenarios.md) |
| Content controls and forms | Broad for common SDTs | Text, rich text, checkbox, date, dropdown, combo, picture, repeating-section, tag/alias lookup, fill, extraction, and preflight are supported; advanced mapping/binding shapes remain bounded |
| Comments, revisions, and review reports | Broad | Classic comments/replies/resolution, imported review metadata, scoped accept/reject, visible markup, structured JSON/Markdown reports, and supported redline artifacts are available. Sanitized Word-authored and imported-shape proof covers bounded body/nested-table, note, header, footer, text-box, and content-control locations; complete Word-compatible review semantics are not claimed |
| Document comparison | Broad structured comparison | Deterministic paragraph/run/table/image/field/content-control/bookmark/link/list/comment/revision findings and supported in-place or generated redline output are available. Effective formatting resolves theme fonts and colours, conditional table styles and numbering levels. Every report carries a stable limitation code for revision-metadata-only move semantics when moves are present |
| Document append | Supported | `AppendDocument` imports body content with its styles, lists, relationships, headers, footers, footnotes, endnotes, comments and reply threads; ids are renumbered and clashing bookmark names are renamed with their references. Clashing styles follow `WordStyleConflictMode` (`Rename` by default, `KeepTarget` or `Overwrite`); sections follow `KeepSourceSections` or `UseDestinationSections`. Picture bullets fall back to their text bullet, and source settings such as even/odd headers or compatibility options are not merged |
| Document split | Supported | `SplitBySection` and `SplitByHeading` return one document per section or heading. Each piece keeps the package settings, theme and properties, materializes inherited headers and footers, and prunes unused styles, lists, parts, notes and comments; bookmarks, comment ranges and complex fields cut by a boundary are trimmed |
| Fields, TOC, indexes, and lists | Supported deterministic profiles | Parsing, inventory, selected evaluation, TOC/index/caption-list refresh, diagnostics, and switch preservation are available. Field update can regenerate tables of contents as complete TOC field results and take page numbers from OfficeIMO's page layout. Each update reports whether it used the invariant document model, an explicit-break page estimate, OfficeIMO layout pagination, or requires an external layout engine |
| Macros and embedded payloads | Inspect/preserve/manage | VBA, package, OLE, and ActiveX payloads can be inventoried, hashed, extracted, attached/replaced/removed without execution. VBA signature parts can be inspected cross-platform; source-level VBA and full OLE/ActiveX editing are outside the contract |
| Digital signatures | OPC and VBA cross-platform | Cross-platform OPC XML-signature creation supports relationship-transform and canonicalization-aware digests, signature math, signer-chain trust/revocation policy, RFC 3161 timestamp-authority validation, resource budgets, and save invalidation policy. Managed VBA signing creates and validates legacy, agile, and V3 profiles through an explicit security provider; a registered Microsoft Office SIP is optional differential evidence on Windows |
| Protection and encryption | Broad | Document protection, encrypted OOXML workflows, package security, and active/external-content policy are available with typed findings |
| Hidden data and personal information | Supported | `InspectHiddenData` and `RemoveHiddenData` cover properties, comments, tracked changes, reviewer identities, hidden text, variables, RSIDs, custom XML, image metadata, printer settings and template references; see the [hidden data support matrix](../../Docs/officeimo.hidden-data-support-matrix.md) for what is retained |
| Accessibility inspection | Supported body checks | `InspectAccessibility` checks alternative text, headings, table headers and layout tables (heuristic), link text, explicit-colour contrast, floating objects, blank-paragraph spacing, title and language; `FixAccessibility` sets a title, a default language and table header rows. Headers, footers and automatic-colour contrast are not checked |
| Feature inspection and preflight | Supported | `InspectFeatures()`, capability preflight, `Can`, `EnsureCan`, diagnostics, repair hints, and preservation reports route reads, edits, templates, rendering, and save workflows explicitly |

## Field evaluator

`WordDocument.UpdateFieldsAndGetReport()` refreshes the deterministic subset below and reports each field as updated, skipped, unsupported, or malformed. Unsupported fields and switches are preserved rather than silently rewritten.

| Family | Evaluated subset and boundary |
| --- | --- |
| Metadata and properties | File name; custom and built-in document properties; document variables; `REVNUM`; bounded `INFO` aliases; `NUMWORDS`, `NUMCHARS`, and saved-package `FILESIZE` |
| Dates and time | Current `DATE` / `TIME` plus property-backed `CREATEDATE`, `SAVEDATE`, `PRINTDATE`; invariant custom `\@` patterns are supported, while broader locale-dependent Word date grammar remains outside the deterministic subset |
| Page and section values | Body `PAGE` / `NUMPAGES` and `SECTION` / `SECTIONPAGES` using OfficeIMO section order and explicit page-break estimates; with `UseLayoutPagination`, `NUMPAGES` uses the laid out page count and body `PAGE` the laid out page of its paragraph. Related-part fields that need Word layout are skipped with diagnostics |
| Literal and reference fields | Literal `QUOTE`; `REF` bookmark text and supported numbered-paragraph references; body `PAGEREF` from explicit breaks, or from OfficeIMO layout with `UseLayoutPagination` (decimal page numbers, page labels applied); generated-caption `SEQ` with next, reset, repeat-current, heading reset, and supported number formats |
| Tables of contents | With `UpdateTablesOfContents`, every TOC content control is rewritten as a complete TOC field result with hyperlinked entries and `PAGEREF` page numbers, honouring the level range, `\b`, `\f`, `\t`, `\n` and `\p` switches; `TablesOfContentsOnly` does the same and leaves every field outside the regenerated tables unchanged; otherwise TOC fields are left for Word and reported as delegated |
| General and numeric switches | Text casing `\* Upper`, `\* Lower`, `\* FirstCap`, and `\* Caps`; Arabic, Roman/roman, Ordinal, Alphabetical/ALPHABETICAL, non-negative Hex, CardText, OrdText, and DollarText; bounded numeric picture switches and literal text sections |
| Formula functions | `SUM`, `AVERAGE`, `MIN`, `MAX`, `PRODUCT`, `COUNT`, `IF`, `AND`, `OR`, `NOT`, `TRUE`, `FALSE`, `MOD`, `SIGN`, `ABS`, `INT`, `DEFINED`, and `ROUND`; comma and semicolon separators, percent literals/results, comparisons, and short-circuit logical branches are supported |
| Table formulas | Plain numeric and percent-valued cells with `ABOVE`, `BELOW`, `LEFT`, and `RIGHT`, explicit A1 and `RnCn` cells, and rectangular ranges in regular tables; simple horizontal spans, vertical-merge continuations, and `gridBefore` offsets are normalized |
| Nested complex fields | Deterministic nested result fields and deterministic nested formula inputs refresh within bounded containing-field shapes; fields whose containing result was replaced are skipped to avoid corrupting that result |

TOC, caption-list, and index refresh have their own explicit methods and diagnostics. Their reports expose `WordPageNumberBasis.ExplicitBreakEstimate`; field updates expose `DiagnosticCode` and `EvaluationBasis`, which is `LayoutPagination` for page numbers taken from OfficeIMO layout. Layout pagination is OfficeIMO's own line breaking, so pages can differ from Word's where the PDF engine's layout differs; a bookmark the layout does not place itself, such as a second bookmark in a paragraph or one in a table cell, takes the page of another bookmark in its paragraph, or the page that the placed bookmarks before and after it agree on. When they do not pin down a single page, the `PAGEREF` result is left unchanged and reported as skipped. Locale-dependent layout, broader complex table geometry, unsaved `FILESIZE`, broader `QUOTE` container behavior, native `LISTNUM`, and unsupported nested instruction shapes remain preserved and diagnosed rather than approximated silently.

## Package signatures

Use `WordDocument.SignPackage(...)` or its non-throwing `TrySignPackage(...)` form with an RSA certificate that has an accessible private key. Package-signature creation is RSA-only; certificates backed by ECDSA, DSA, or other private-key algorithms are reported as unsupported. `WordPackageSigningOptions` selects parts, relationship selectors, digest algorithm, embedded chain certificates, claimed signing time, and input budgets. Load the package and call `ValidateSignatures(WordSignatureValidationOptions)` to apply caller-selected certificate trust, revocation, timestamp-authority, and resource policy.

`WordSigningCapabilities.Package` and `WordSigningCapabilities.MacroProject` deliberately report two different contracts. A valid OPC package signature does not sign VBA source, and preserving a signed VBA project does not create or renew its signature.

For saved `.docm` and `.dotm` files, `InspectVbaSignatures(...)`,
`SignVbaProject(...)`, and `ValidateVbaSignatures(...)` use the same bounded
managed implementation as Excel and PowerPoint. It canonicalizes MS-OVBA
content, creates legacy, agile, and V3 profile parts through an explicit
`IOfficeSecurityProvider`, validates CMS and content binding, blocks existing
OPC signatures by default, detects concurrent package changes, and commits
atomically on every supported platform. A registered Microsoft Office SIP can
be requested as an additional Windows differential check but is not required.
Sign the VBA project first and the OPC package last when both are required.
OfficeIMO accepts a caller-owned signing certificate; it does not execute VBA,
edit VBA source, discover private keys, or recover passwords.

## Conversion and rendering

- [Word/HTML support](../../Docs/officeimo.word-html-support-matrix.md) states the bidirectional HTML contract.
- Markdown conversion uses the owning Markdown models and reports destination-specific loss.
- PDF conversion uses the Word adapter over the shared PDF/Drawing owners and returns structured fidelity evidence.
- Managed image export produces PNG, JPEG, TIFF, WebP, and SVG through shared Drawing primitives with estimated pagination and explicit diagnostics.

OfficeIMO does not use Microsoft Word as a runtime renderer. Layout-sensitive claims require fixture and visual evidence, and estimated pagination is not presented as Word-exact pagination.

## Security and preservation

`WordLoadOptions.PackageSecurity` applies shared package, part, aggregate-size, compression-ratio, unsafe-name, relationship, macro, embedded-payload, ActiveX, and external-relationship policy before parsing. Secure defaults retain compatible active content within structural limits; untrusted defaults reject active and external content.

Signed inputs are blocked from ordinary save by default. A caller must explicitly accept signature invalidation or use a proven append-only/signature-aware workflow.

## Validation

- [Word tests](../OfficeIMO.Word.Tests)
- [Office interoperability gate](../../Build/Test-OfficeInteroperabilityGate.ps1)
- [Word/Excel interoperability guide](../../Docs/officeimo.word-excel-interoperability.md)
- [Template and mail-merge scenario matrix](../../Docs/officeimo.word-template-mail-merge-scenarios.md)
- [Word/HTML support matrix](../../Docs/officeimo.word-html-support-matrix.md)
- [Image export capability matrix](../../Docs/officeimo.image-export-capability-matrix.md)
