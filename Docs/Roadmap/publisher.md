# Microsoft Publisher

This area covers reading, editing, creating and saving Publisher files without Publisher, and converting them to PDF, SVG and text. The [support contract](../../Sources/OfficeIMO.Publisher/SUPPORT.md) describes what works today, and the [writer record](../../Build/Publisher/WriterProbe/README.md) holds the native file comparisons.

## Reading and appearance

- **Text placement**: Match Publisher's font, spacing and frame breaks with more font files, devices, mixed baselines and complex scripts. Extend [kerning](../../Sources/OfficeIMO.Publisher/SUPPORT.md#native-pair-kerning-metadata), [tight words](../../Sources/OfficeIMO.Publisher/SUPPORT.md#native-tight-word-fitting-and-continuation) and exact glyph widths beyond the tested files.
- **Lists, tabs and paragraph details**: Complete numbering sequences, [labeled lists](../../Sources/OfficeIMO.Publisher/SUPPORT.md#native-labelled-first-line-fitting), tab alignment and leaders, drop caps, underline patterns, style details and stored field text, checked against independent files.
- **Text around pictures**: Support tight and through wrapping, centered and bottom-aligned text, transformed pictures and column balancing beyond the [current rectangular cases](../../Sources/OfficeIMO.Publisher/SUPPORT.md#native-rectangular-both-side-text-flow).
- **Hyphenation and linked frames**: Extend [hyphenation](../../Sources/OfficeIMO.Publisher/SUPPORT.md#native-hyphenation-settings) to more zones, dictionaries, languages and scripts than the tested English and German, and match Publisher's text flow through more linked frames.
- **Shapes, fills and pictures**: Draw more preset shapes, paths, fills, table styles, picture recoloring, WMF and EMF pictures, and page and master backgrounds. Report what is missing for each feature.
- **Comparison with Publisher**: Compare PDF and SVG output with Publisher's own across all test files. Record content, positions, text flow and appearance separately, including later versions, groups, crops, image scaling, tables and multilingual fonts.

## Editing and saving

- **One editable model**: Make one model the source for pages, masters, stories, linked frames, styles, tables, shapes and images, so every export follows an edit. Keep stories complete, including overflowing text.
- **Safe changes**: Keep the native records needed to save again and refuse edits whose effect isn't preserved, without asking callers to know native records.
- **Names and page labels**: Recognize page labels created by Publisher and names written by more applications.
- **Text editing**: Extend [replacing](../../Sources/OfficeIMO.Publisher/SUPPORT.md#complete-nonempty-replacement-during-paragraph-count-changes), refilling and clearing text to files from more versions, linked stories and table cells. Add remaining character formatting, lists, tab stops, mixed scripts and other text fills.
- **Tables, pictures and objects**: Extend editing of table structure, styling and size, replaced and cropped pictures, [object order](../../Sources/OfficeIMO.Publisher/SUPPORT.md#existing-page-object-ordering) in groups, wrapping outlines, and page and master arrangements beyond the current cases.
- **Edits confirmed in Publisher**: Open and save every supported edit again in Microsoft Publisher. Check that unaffected content stays the same and unsafe edits are refused.
- **Macros, links and embedded objects**: Preserve macros, linked files, embedded objects and unknown records without running them, and check this separately from editable content.

## Creating publications

- **Proof that Publisher needs no repair**: Confirm that new files open without repair, using a file known to trigger Publisher's repair as a control. Opening, saving again and exporting to PDF don't prove this on their own.
- **Newsletters, brochures, flyers and labels**: Create useful publications through ordinary public APIs without a starting file or another application, with more linked-frame and table layouts.
- **Page sizes and masters**: Support more [page sizes](../../Sources/OfficeIMO.Publisher/SUPPORT.md#native-single-master-page-sizes), several masters or none, [pages without a master](../../Sources/OfficeIMO.Publisher/SUPPORT.md#unassigned-pages-with-one-retained-master) and print sheet setup.
- **Pictures and text frames**: Combine shared pictures, crops and effects with groups, transformed objects and masters. Add balanced columns, linked frames and more inherited language settings to text frames.
- **Tables**: Add larger grids, more [merged cells](../../Sources/OfficeIMO.Publisher/SUPPORT.md#authored-table-merges), fills and borders, automatic row heights and overflow control. Check that Publisher edits and saves the tables again.
- **Printing and later edits**: Open, edit, save, export and preview new files in Publisher across the example layouts, and check real printing separately. Compare native, SVG and PDF output from the same model.

## Older versions

- **Publisher 97, 98 and 2000**: Add separate reading, editing, creation and saving for these versions, each checked with native files instead of falling back to text recovery.
- **Conversion between versions**: Convert files between Publisher versions and report losses. Refuse protected and unsupported files clearly and keep resource limits in place.

## Applications

- **PowerShell, CLI and Studio**: Offer creating, opening, editing, saving, inspecting and exporting publications in .NET and through PSWriteOffice commands, the CLI and, where it fits, Studio.
- **Links and fields for search**: Add links and stored field details to text extraction without activating anything, and repeat the losses found while reading in every output.
- **Release checks**: Check installed packages on the supported platforms, including cancellation, limits and failed saves.
