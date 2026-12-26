# Apple iWork

Reading, converting, creating and editing Pages, Numbers and Keynote files without Apple software. The [iWork support matrix](../officeimo.iwork-support-matrix.md) describes what works today and its limits.

## Conversion reports

- **Content the reader can't identify yet**: Report the remaining text, style and table dependencies, unsupported fields and rejected or older storage. Count content that stays unidentified, without reporting unused templates as lost.
- **Loss in each field**: Report what each formula, cached value and style lost in the Word, Excel or PowerPoint result, beyond the [cells assessed today](../officeimo.iwork-support-matrix.md#conversion-acceptance-and-fidelity).

## Comparison with Apple exports

- **More Apple versions and languages**: Extend the [comparison with Apple's own exports](../officeimo.iwork-support-matrix.md#qualified-everyday-subset) to more app versions and locales, checking page breaks, multiline text geometry and the display of formula results.
- **Comments and recalculation**: Compare comments in Pages and Keynote with Apple's exports, including how they are drawn. Check more Numbers workbooks for correct results after edits to cells that other tables use.

## Shared text and older files

- **iWork '09 files**: Extend the [iWork '09 reader](../officeimo.iwork-support-matrix.md#iwork-09-xml) to more numbering formats, sections, headers, footers, footnotes, table borders, Numbers drawings, image masks and crops, and content inherited from masters and groups. Check results with independently made files and Apple's apps.
- **Spacing and tabs**: Extend paragraph spacing, tab and table text defaults to more app versions. Keep decimal tabs and paragraph language, including in PowerPoint output and when Pages reopens the DOCX.
- **Text frames and page flow**: Convert more frame and list geometry, combined indents, mixed font sizes, linked text boxes and page breaks. Keep reporting unsupported settings.

## Pages

- **List numbering in Pages**: Convert tiered numbers, other numbering formats and scripts, and lists that continue across other list styles. Check them in more text containers and Pages versions.
- **Images and floating objects in Pages**: Convert images and tables in more placement modes and text containers, including floating tables and text wrapping.
- **Sections, headers and layout documents**: Convert section layouts, multiline and inherited headers and footers, and page-layout documents to Word.
- **Table styling in Pages**: Convert row banding and cell styles beyond the [fills and text styles supported today](../officeimo.iwork-support-matrix.md#table-fill-defaults-and-banding).
- **Table row heights in Word files**: Fix or clearly limit the taller rows Pages shows when it reopens a converted DOCX, without changing the heights in Word. Check row heights in more receiving apps.

## Numbers

- **More formula functions**: Convert more functions to live Excel formulas beyond the [supported set](../officeimo.iwork-support-matrix.md#formula-functions), checking results against Numbers and Excel.
- **Formula edge cases**: Handle wider criteria, mixed types, blank and whole-column references, unequal ranges, error values and integer limits in supported functions. Include `GCD`, `LCM`, `PROB`, `OFFSET` spills and named targets, and `RANDBETWEEN` with empty or fractional ranges.
- **References between tables**: Convert named references and more cross-table ranges, including ranges that grow with the table. Keep the source table's identity and check recalculation after edits in the saved XLSX file.
- **Number, date and duration formats**: Keep the exact display of more currency, accounting, custom, date, duration, fraction and scientific formats, including automatic decimals and units. Check numbers in Pages and Keynote tables against Apple's exports.
- **Cell styles and borders**: Convert inherited borders in Pages, merged tables, several header or footer bands, patterned or translucent borders, and category and pivot layouts.
- **Cell padding**: Preserve or resolve Numbers cell padding, so that these tables produce a complete PDF.
- **Hidden rows, filters and groups**: Convert active filters, collapsed groups and automatic row heights. Today only rows and columns hidden by hand convert.
- **Charts from Numbers**: Convert more chart types, series, styling, placement and links to other tables, beyond [linked 2D column charts](../officeimo.iwork-support-matrix.md#numbers-linked-column-charts). Check edited data, printing and native editing separately.

## Keynote and comments

- **Comment replies and slide comments**: Keep native reply threads and collaboration state of table comments, and give them a cell position in PowerPoint files. [Root comments](../officeimo.iwork-support-matrix.md#table-cell-comments) already convert to Word and Excel.
- **Slide masters and themes**: Create reusable masters and convert mixed layering, placeholder overrides, grouped artwork and more themes, beyond the [fixed images and text supported today](../officeimo.iwork-support-matrix.md#keynote-selected-slide-layouts).
- **Backgrounds, crops and notes**: Convert more slide backgrounds, crops and masks other than plain rectangles, and more presenter note content.
- **Transitions and animations**: Report the contents of transitions and builds, not only that a slide [declares them](../officeimo.iwork-support-matrix.md#keynote-build-declarations). Check with independent exports that native files keep them.

## PDF output and apps

- **PDF from more documents**: Extend [complete PDF conversion](../officeimo.iwork-support-matrix.md#complete-editable-pdf-workflows) to more content, fonts, languages and app versions, including print scaling, table titles and positioned tables over several pages. Keep refusing partial content and previews.
- **Checks of the packed libraries**: Extend the [package check](../../Build/PackageSmoke/OfficeIMO.IWork/OfficeIMO.IWork.PackageSmoke.csproj) to the three PDF conversions, native creation and editing, and `Reader.All` dependencies. Repeat it from nuget.org after a release and record versions, hashes and runtime.
- **Checks of the installed tools**: Run the released command line, MCP server, Studio and PSWriteOffice on each platform where they offer iWork. Reopen the outputs, and check that a cancelled or refused conversion leaves the existing file unchanged.
- **MCP clients and sandboxes**: Check iWork conversion through the [MCP server](../../Sources/OfficeIMO.Tool/README.md#compact-agent-workflow) with more clients, sandboxed hosts and cloud storage providers.
- **Package folders in Studio on the Mac**: Check native drag and drop of Pages, Numbers and Keynote folders and access under the sandbox's file permissions. Verify the source again before saving the result.

## Speed, memory and platforms

- **Speed and memory on large files**: Set time and memory limits from large, varied files made by independent apps in all three formats, including repeated conversions. Keep the [measurements](../../Sources/OfficeIMO.IWork.Benchmarks/README.md) opt-in.
- **Cancellation**: Set limits for how quickly cancelling stops work on varied documents in every format, including while output is built or saved. Check that files stay intact and memory is released.
- **Trimming, NativeAOT and fonts**: Extend the [NativeAOT checks](../officeimo.iwork-support-matrix.md#bounded-nativeaot-qualification) to more trimming cases, processors and portable fonts.
- **iWork in Studio**: Check opening from Finder when Studio isn't running and for more formats, file permissions after a restart, and cloud packages in the signed app.
- **iPhone and iPad**: Check opening, converting, reviewing partial results, saving, sharing, cancelling, suspending and low memory on physical devices before extending mobile support.

## Creating iWork files

- **Creating Keynote files**: Add more cell styles, media, layouts and number formats, beyond the [current text, images and tables](../officeimo.iwork-support-matrix.md#native-keynote-creation). Check opening, editing and export in more Keynote versions, fonts and scripts.
- **Text and lists in new Pages files**: Add bullets, tiered numbering and fractional font sizes in lists, beyond the [current decimal lists](../officeimo.iwork-support-matrix.md#native-pages-creation). Check them with more Pages versions, fonts and scripts.
- **Layout and tables in new Pages files**: Add more section layouts, headers and footers with mixed formatting, fields and alternate pages, and tables with cell styles, variable sizes, more number formats and other placements.
- **Creating Numbers files**: Add formulas, comments, more number formats and more table and layout objects, beyond the [current plain-value tables](../officeimo.iwork-support-matrix.md#native-numbers-creation). Check recalculation in Numbers after an edit.

## Editing iWork files

- **Editing existing Pages files**: Allow text to change length, and edit formatted text, more lists and document structure, beyond [same-length replacements](../officeimo.iwork-support-matrix.md#native-source-preservation). Keep content OfficeIMO doesn't know.
- **Editing existing Numbers files**: Edit more cell types and table structure, beyond replacing existing numbers and true/false values. Keep unknown content and check that Numbers reopens the file.
- **Editing existing Keynote files**: Allow text to change length, and edit formatted text, lists, tables and slide structure, beyond image moves, image resizes and plain text replacements. Keep unknown content.
- **Previews and nested packages after an edit**: Refresh stored previews, handle more application metadata and edit packages with a nested index. Report what each kind of edit loses.

## Converting Office files to iWork

- **Word to Pages**: Convert one-section DOCX documents, keeping the order of left-aligned paragraphs, supported character styles, inline PNG and JPEG images and simple tables.
- **Excel to Numbers**: Convert XLSX workbooks, keeping sheet names and order, one table per sheet, plain values and supported number formats. Add formulas once native creation supports them, and check recalculation in Numbers.
- **PowerPoint to Keynote**: Convert static PPTX presentations, keeping slide order and size, solid backgrounds, text boxes, PNG and JPEG images and positioned simple tables.
- **Check in Apple's apps**: Open, edit, save and reopen converted files in the matching app, and compare their layout with Apple's import of the same Office file. Check that unsupported content or cancellation leaves existing files unchanged.
