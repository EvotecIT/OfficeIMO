# XLS and XLSX compatibility

OfficeIMO.Excel provides first-party support for Office Open XML `.xlsx` and the supported Excel 97-2003 BIFF binary `.xls` subset. Microsoft Excel, COM automation, and third-party spreadsheet conversion libraries are not runtime dependencies.

This document is the current capability contract.

## Normal API

Use the same `ExcelDocument` surface for both formats:

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

using ExcelDocument workbook = ExcelDocument.Load("input.xls");
Console.WriteLine(workbook.SourceFormat); // ExcelFileFormat.Xls

workbook.Save("output.xlsx");
workbook.Save("copy.xls", new ExcelSaveOptions {
    LossPolicy = OfficeLossPolicy.Report
});

byte[] xlsx = workbook.ToBytes();
byte[] xls = workbook.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
```

For an independent copy, use `SaveCopy`. For streams, select `ExcelFileFormat.Xlsx` or `ExcelFileFormat.Xls` explicitly.

For file conversion, the `OfficeIMO` package converts between paths:

```csharp
OfficeConversionReport report = OfficeConverter.Convert(
    "input.xls",
    "output.xlsx",
    new OfficeConversionOptions {
        FileConflict = OfficeFileConflictPolicy.Fail,
        LossPolicy = OfficeLossPolicy.Fail
    });

foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

The defaults are conservative:

- content determines the source format even when an extension is misleading;
- same-format conversion is rejected;
- existing output is preserved unless `Replace` is selected, and a read-only destination is never replaced;
- known conversion loss blocks conversion and normal saves;
- output is staged and atomically committed;
- cross-family OLE input, such as DOC passed to Excel, is rejected clearly.

Set `LossPolicy = OfficeLossPolicy.Report` on `ExcelSaveOptions`, or on `OfficeConversionOptions`, only for reviewed, intentional loss.

## XLS import capability

The BIFF reader projects supported content into the normal OfficeIMO workbook model. Current covered families include:

Import retains the workbook's 1900 or 1904 date system, numeric calendar and
duration serials, number formats, and date-validation literals. This preserves
Excel's fictitious serial 60 through XLS to XLSX conversion. Tabular readers
interpret calendar formats using the workbook date system and use an unshifted
OLE Automation `DateTime` carrier for time-only and elapsed formats. Numeric
getters retain the original serial after date getters.

| Family | XLS to XLSX behavior |
|---|---|
| Worksheets, cells, types, cached values, and rich text | Projected |
| Common formulas, shared and array formulas, and what-if data tables, in Excel 5.0/95 and BIFF8 workbooks | Projected or diagnosed when unsupported |
| Fonts, number formats, fills, borders, alignment, and protection | Projected |
| Defined names and external-reference metadata | Projected where representable |
| Comments, hyperlinks, merges, row/column layout, and panes/views | Projected |
| AutoFilter, sort, validation, and conditional formatting | Projected for supported records |
| Page setup, headers/footers, and supported header/footer images | Projected |
| Worksheet images and supported drawings | Projected |
| Column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock, surface, 3-D and pie-of-pie charts on worksheets and chart sheets | Projected as charts that can be edited |
| Trendlines, error bars, data tables, labels of single points, date and logarithmic axes, and drop, high-low, series and leader lines of charts | Projected; a detail the chart cannot hold is left out with a warning (`xls-chart-detail-unprojected`) |
| Supported table/list definitions and styles | Projected |
| Workbook and document properties | Projected |
| Macro sheets, dialog sheets, VBA modules, and unsupported sheet kinds | Diagnosed and treated as conversion loss |
| VBA projects, embedded OLE objects, and legacy signatures | Diagnosed as preserve-only/loss |
| Unsupported BIFF records or damaged structures | Diagnosed or rejected before output |

Projected chart sheets are not classified as conversion loss. Preserve-only records are exposed separately from projected chart sheets and unsupported sheets.

An imported compound VBA project can be retained byte-for-byte during supported
native XLS saves. XLS-to-XLSX conversion does not acquire an editable VBA project
from this path, and remains subject to the conversion-loss gate. This is distinct
from the VBA source-editing APIs for macro-enabled Open XML workbooks.

## Native XLS write capability

The BIFF8 writer handles the tested subset of worksheets, values, supported formulas, common styles and formatting, merges, comments, hyperlinks, names, filters, validations, conditional formatting, workbook/sheet layout and views, protection metadata, table-style metadata, and document properties.

Functions that BIFF8 has no number for are written the way Excel writes them. Functions newer than Excel 2003, such as `IFERROR`, `SUMIFS` and `XLOOKUP`, are called through a hidden `_xlfn.` name, and Analysis ToolPak functions, such as `GCD` and `EDATE`, through the add-in reference. Excel versions that know the function calculate it; older ones show the saved result. `LET`, `LAMBDA` and calls with more than 29 arguments have no BIFF8 form, and add-in functions can't be used in conditional formatting or data validation.

BIFF8 has no tables and no spilling formulas, so with `OfficeLossPolicy.Report` they are written in a fixed form and reported as approximations. The workbook in memory keeps its tables and formulas.

- A table becomes plain cells with the look of its built-in style, and references such as `Sales[Qty]` become cell ranges. Filter buttons and automatic growth are gone, and the look of a custom table style is left out.
- A spilling formula becomes an array formula over the cells it fills at the time of saving, and `A1#` becomes that range. It no longer grows when it returns more values. When the claimed range is far larger than the data in the workbook, the formula fills only its first cell, and a table leaves its missing cells without a format. Both are reported.
- `#SPILL!` and `#CALC!` have no code in BIFF8. Such a cell gets the error that its `.xlsx` file stores underneath, which is `#VALUE!` in files saved by Excel, and the save reports it. `.xlsb` keeps both errors.

Pictures keep their image, place, size, name, alternative text, crop, rotation and flips. PNG, JPEG, BMP, TIFF, EMF and WMF images are stored as they are. Other raster images, such as GIF, are stored as PNG with the same pixels, and an animation keeps its first frame, which is reported. An SVG picture is saved as the PNG or JPEG image stored with it, which is reported; it is left out only when it has neither. Borders, shapes, tiling, transparency, effects, titles, the decorative mark, links to an image file and locks other than the aspect ratio of a picture are dropped and reported as approximations. Hidden pictures stay hidden. A picture that reaches before the first cell or past column IV or row 65,536 ends there, which is reported too. Links on pictures stay.

Text boxes, shapes, connectors and groups keep their text and fonts, fill, line, arrowheads, the shadows of single shapes, rotation, flips, place, size, name, alternative text and links, and their order among pictures and charts. Loading an `.xls` file brings them back as shapes that can be edited. What the format has no room for is reported:

- A preset shape newer than the format, one the format draws differently, such as a trapezoid or an arc, or one whose adjustments it measures in a way this library doesn't convert, becomes a freeform shape with the same outline. Arrows, rounded rectangles and the other common shapes keep their adjustments. A SmartArt diagram becomes a group of its shapes.
- A gradient that doesn't run evenly in one direction becomes a picture of itself inside the shape, and a gradient or pattern on a line becomes one color.
- Shadows of whole groups, glows, reflections, soft edges, 3-D effects, text effects, indents and spacing of paragraphs, and mixed alignments in one shape are dropped. Text larger than 409 points gets that size. Bullets and numbers become part of the text, and East Asian vertical text is turned instead. Text turns with its shape by a quarter to the left or right, and stays upright at other angles. A connector stays where it is but no longer follows the shapes it joins, and text linked to a cell keeps what it shows now.
- Links on words in the text of a shape, links that open when the pointer is over a drawing, and SmartArt diagrams and newer chart types inside groups are left out. Other charts stay in their group. Comments on the same sheet stay; a box with its own colors or line gets the standard look, which is reported.
- Buttons, labels, check boxes, option buttons, group boxes, lists, drop-downs, scroll bars and spinners stay form controls when a file is loaded from or saved to `.xls`. They keep their name, text and font, state, linked cell, cells with entries, limits, place, and print and lock settings. Macros assigned to them, controls inside groups and ActiveX controls are left out and reported.
- When only cells of a loaded `.xls` file change, its shapes keep their original records when it is saved as `.xls` again, also after it was saved in another format in between.

Column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock and surface charts, their 3-D variants, pie-of-pie and bar-of-pie charts, and combinations of columns, lines and areas, stay charts that follow their cells. They keep their place, size, name and link, title, axis titles, scales including logarithmic ones, gridlines, tick marks, number formats, legend, data labels, series and point colors, markers, smooth lines, drop, high-low, series and leader lines, up/down bars, exploded slices, secondary axes and the values they showed last. 3-D charts also keep their view, bar shapes, walls, floor and the axis of their series, surfaces the colors of their bands, and split pies keep which slices stand in the second plot. The format ties the corners of charts and shapes to cells, so their size changes a little when Excel gives columns and rows without a set size other dimensions, for example on a scaled display.

- Newer chart types such as waterfall and treemap, other combinations of charts, and series that aren't a single row or column of cells in the workbook have no writer yet. The chart is reported and left out.
- A title beside the alternative text, the decorative mark, gradients, transparency, shadows and own positions of the title, legend or plot area are left out of a chart, and so is the own place of trendline labels. Limits of a date axis are left out when it counts years, when they lie beyond what the format can count (about the year 2079 for days and 7361 for months), or when both fall in the same day or month. A logarithmic axis always gets the base 10. The fill and border behind a 3-D plot area are left out. They are reported as approximations. The automatic band colors of a surface that is turned far can be slightly darker than in the XLSX file.
- `.xls` has room for 56 colors in a workbook. When the cells and charts use more, a chart takes the closest one, which is reported.

Pages of an `.xls` file are laid out like those of the `.xlsx` it was saved from: the default font, column widths, page size and orientation, margins, and the fonts of chart titles, legends and axes are kept. Data labels take the font of the chart when the file is read back. What saving to `.xls` leaves out is missing from the pages too:

- Headers and footers keep their text and their pictures. Pictures that only the first page or even pages show, and images in a format `.xls` can't hold, are reported and left out; the text stays. A cropped or recolored picture is saved whole and in its own colors, which is reported.
- Custom table styles are reported and left out, so the cells of such a table keep only their own formatting.

A formula that was never calculated has no result in the file. PDF export calculates it for the page when the formula is supported, as it does for `.xlsx` and `.xlsb`, and reports the others. It doesn't when `WorksheetRead` is `Bounded`.

Conditional formatting rules keep their font style and color, borders and fill. A number format, font name or font size set by a rule, and a gradient fill, are reported.

Details that describe the Excel version or its last calculation rather than the workbook, such as `calcId`, the calculation feature list and revision identifiers, are left out without a report. Compatibility version 2 is reported when a formula calls `LEN`, `MID`, `FIND`, `SEARCH` or `REPLACE`, because it changes how they count characters such as emoji.

XLSX supports more features and larger limits than BIFF8. Before native XLS output, OfficeIMO checks workbook structure, grid and payload limits, formulas, charts/drawings/images, pivots, connections/query tables, threaded comments, unsupported VML, macro/signature content, and other unsupported destination features. A failed preflight leaves existing output unchanged.

### Preserve imported BIFF8 workbooks

Imported BIFF8 sources retain the original compound-file graph during supported
native edits, including chart sheets, VBA projects, embedded content and records
that the editable model only partially represents. Supported encrypted sources
use the same preservation path after password-to-open decoding.

The preserving profile supports:

- new, deleted and changed cells, including value/type changes and long Unicode or rich text;
- supported scalar, shared and fixed-array formulas, cached results and calculation policies;
- fonts, number formats, fills, borders, alignment and protection through the native style encoders;
- worksheet rename, addition, removal and reorder, including local-name scope and native formula references;
- plain and password-to-open output, repeated saves and password rotation.

Unchanged opaque formula tokens and group definitions remain native. Editing a
shared member materializes the remaining members without replacing their formulas
with cached literals. Array operations retain the declared range; an opaque array
cannot be partially replaced. A removed worksheet's VBA document module is removed,
a new worksheet receives a distinct host identity, and retained modules keep their
source. VBA code is not executed or rewritten to interpret sheet names embedded
inside arbitrary macro text.

BIFF8 still limits worksheets to 65,536 rows and 256 columns and uses a 56-entry
color palette. New colors reuse safely unreferenced slots; opaque artwork or
formatting can reserve existing slots. Unsupported formula grammar, changes to
retained artwork, signed compound sources, unprojected sheet kinds and unsupported
save-time repair or property edits fail preflight before changing output. This
profile does not make arbitrary BIFF content editable or extend BIFF8's limits.

The native Excel controls contain ten worksheets, four chart sheets and an inert
VBA project with matching host identities. Plain and encrypted cell and worksheet
lifecycle controls reopen without repair; native Save As readback verifies tab
order, cross-sheet results and retained/new/removed document hosts. Automated checks
also compare retained streams and records, cover independent-producer inputs and
exercise repeated saves, formula groups, palette allocation, output limits and
cancellation. Macro execution and editing chart content have separate contracts.

### Encrypted output

Native encrypted XLS output uses classic BIFF8 RC4/MD5 with a 1–15 UTF-16-code-unit
password. Sources with protected auxiliary entries retain RC4 CryptoAPI and their
encrypted stream/storage descriptors on password rotation. These entries have no
clear payload copy in OfficeIMO encrypted output; explicit plaintext saves decode
them. The protection intent survives an in-memory plaintext snapshot so a later
encrypted save does not silently downgrade it. Retained pivot-cache and revision BIFF streams use the same encryption
session with independent stream-position accounting and the format's plaintext
record exceptions. VBA and some compound metadata remain unencrypted according
to the format. Supported CryptoAPI input also restores encrypted summary metadata
and nested storage for subsequent native preservation saves. See the
[password-to-open contract](officeimo.excel-guide.md#password-to-open-output)
for security limits and the native XLSB profile. Workbook/sheet protection is a
separate contract.

The [native formula corpus](../Sources/OfficeIMO.TestAssets/Documents/ExcelFormulaOperandCorpus/manifest.json)
qualifies 24 aggregate, range-returning, lookup, financial, IF and CHOOSE cases,
plus direct and nested fixed-array cases, in plain and password-encrypted XLS and XLSB. Excel recalculates
the controls and saves readbacks with the expected values. Native operand classes
retain whole-range and array semantics; unsupported writer grammar remains subject
to the preflight described above.

Native Excel opens the encrypted pivot control with its total of 13,210 and
retained chart, and opens and saves a writable copy of the revision control.
Revision-history UI editing is not qualified on macOS. Native Excel also opens
and saves the encrypted CryptoAPI document-property control, retaining its title,
subject, charts and plaintext VBA hosts. The [native encryption corpus](../Sources/OfficeIMO.TestAssets/Documents/ExcelNativeEncryptionCorpus/README.md)
qualifies a Mac Excel-produced CryptoAPI workbook containing an embedded XLSX
package. Import restores its encrypted compound storage, accepts an identical
native clear mirror, and rejects conflicting copies. Plain and password-rotated
edits open in Excel without repair prompts; native recalculation and SaveAs
readbacks retain values, formulas, properties and the embedded package. Unchanged
cell formatting retains original native XF indices, including opaque theme/font
metadata. This cohort does not qualify arbitrary embedded-server activation.
Native-producer encrypted document properties remain unqualified: Mac Excel
rejects the encryption-option calls and saves plaintext property streams. The
corpus guide records the remaining Windows producer checks.

## Detailed import assessment

```csharp
using OfficeIMO;
using OfficeIMO.Excel;

OfficeConversionReport report = null!;
using ExcelDocument document = ExcelDocument.Load("input.xls", new() { OnReport = r => report = r });
foreach (OfficeDiagnostic diagnostic in report.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
report.ThrowIfLoss();
```

Load options use `MaxInputBytes` and `ReportUnsupportedContent`. Conversion diagnostics describe recognized source features and any loss during projection into the editable document. File conversion always enables unsupported-content discovery, so a loss policy cannot be bypassed by disabling diagnostic reporting. Import limits are selected from the detected physical content, even when a source has a misleading extension.

## Validation

The dependency-free automated lane covers normal path/stream load, explicit report load, native write/readback, conversion policy, atomic output, and preflight behavior. Optional desktop Excel validation is skipped unless `OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION` is enabled. When enabled, missing Windows, Excel, or required corpus inputs fail rather than silently passing.
