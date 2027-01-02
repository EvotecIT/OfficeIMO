using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Excel.OpenDocument;

/// <summary>Explicit conversions between OfficeIMO Excel and native OpenDocument spreadsheet models.</summary>
public static partial class ExcelOdsConverterExtensions {
    internal static OdfConversionResult<OdsDocument> ConvertToOdsWithEvidence(this ExcelDocument source,
        ExcelOdsExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => ConvertToOdsWithEvidenceCore(source, options));

    private static OdfConversionResult<OdsDocument> ConvertToOdsWithEvidenceCore(ExcelDocument source, ExcelOdsExportOptions? options) {
        ArgumentNullException.ThrowIfNull(source);
        ExcelOdsExportOptions effective = ExcelOdsExportOptions.CreateEffective(options);
        ExcelWorkbookInfo snapshot = source.Inspect();
        OdsDocument target = OdsDocument.Create();
        var report = new OdfConversionReport(source.SourceFormat.ToString().ToUpperInvariant(), "ODS");
        target.Properties.Title = snapshot.Title;
        target.Properties.Author = snapshot.Author;
        target.Properties.Subject = snapshot.Subject;
        ExportWorkbookDefaultFont(source, target);
        double columnDigitWidth = GetColumnDigitWidth(source);
        NamedRangeConversionPlan namedRangePlan = BuildNamedRangeConversionPlan(snapshot.NamedRanges);

        int cells = 0, formulas = 0, formulaTranslationFailures = 0, styles = 0, hyperlinks = 0, unsupportedHyperlinks = 0, hyperlinkTooltips = 0, comments = 0, richComments = 0, threadedComments = 0, merges = 0;
        int rows = 0, columns = 0, convertedValidations = 0, skippedValidations = 0, overlappingValidationAssignments = 0;
        int tables = 0, filters = 0, formulasWithoutResult = 0, unsupportedStyles = 0, skippedStyles = 0, convertedConditionalRules = 0, incompleteConditionalRules = 0, unsupportedConditionalRules = 0, unmappedConditionalRules = 0;
        var conditionalStyleNames = new Dictionary<string, string>(StringComparer.Ordinal);
        var conditionalFormats = new List<(OdsSheet Sheet, XElement Formats)>();
        var shapeStyles = new Dictionary<string, string>(StringComparer.Ordinal);
        long materializedCells = 0, skippedCells = 0, skippedRows = 0, skippedColumns = 0, skippedMerges = 0;
        bool truncated = false;
        var dataStyles = new Dictionary<uint, string>();
        var textStyles = new Dictionary<uint, string?>();
        var timeStyles = new Dictionary<uint, (bool TimeOnly, bool Elapsed, DateTime DayZero)>();
        var convertedCellsBySheet = new Dictionary<string, HashSet<(int Row, int Column)>>(StringComparer.Ordinal);
        int worksheetOrdinal = 0;
        foreach (ExcelWorksheetInfo worksheet in snapshot.Worksheets) {
            worksheetOrdinal++;
            OdsSheet sheet = target.AddSheet(worksheet.Name);
            var materializedCoordinates = new HashSet<(int Row, int Column)>();
            var validationAssignments = new Dictionary<(int Row, int Column), string>();
            sheet.Hidden = worksheet.Hidden;
            foreach (ExcelColumnInfo column in worksheet.Columns) {
                if (column.EndIndex > effective.MaxColumns) {
                    skippedColumns += Math.Max(0, column.EndIndex - Math.Max(effective.MaxColumns + 1, column.StartIndex) + 1L);
                    truncated = true;
                }
                int first = Math.Max(1, column.StartIndex);
                int last = Math.Min(column.EndIndex, effective.MaxColumns);
                if (first > last) continue;
                foreach (OdsColumn converted in sheet.ColumnRange(first - 1L, last - first + 1L)) {
                    // ODF has no width of zero. Excel shows nothing of such a column, so it is hidden.
                    converted.Hidden = column.Hidden || column.StoredWidth <= 0D;
                    if (column.StoredWidth > 0D) converted.Width = OfficeLength.Points(ExcelWidthToPoints(column.StoredWidth.Value, columnDigitWidth));
                }
                columns += last - first + 1;
            }
            foreach (ExcelRowInfo row in worksheet.Rows) {
                if (row.Index < 1 || row.Index > effective.MaxRows) { skippedRows++; truncated = true; continue; }
                OdsRow converted = sheet.Row(row.Index - 1L);
                converted.Hidden = row.Hidden || row.StoredHeight <= 0D;
                if (row.StoredHeight > 0D) converted.Height = OfficeLength.Points(row.StoredHeight.Value);
                rows++;
            }

            foreach (ExcelCellInfo cell in worksheet.Cells) {
                if (cell.Row < 1 || cell.Column < 1 || cell.Row > effective.MaxRows || cell.Column > effective.MaxColumns ||
                    materializedCells >= effective.MaxCells) {
                    skippedCells++;
                    truncated = true;
                    continue;
                }
                materializedCells++;
                materializedCoordinates.Add((cell.Row, cell.Column));
                OdsCell converted = sheet.Cell(cell.Row - 1L, cell.Column - 1L);
                if (!string.IsNullOrWhiteSpace(cell.Formula)) {
                    string rewrittenFormula = namedRangePlan.RewriteFormula(cell.Formula!, worksheet.Name);
                    var translation = SpreadsheetAddressConverter.ExcelFormulaToOpenFormula(rewrittenFormula);
                    if (translation.IsSuccessful) {
                        converted.Formula = translation.Formula;
                        formulas++;
                    } else {
                        formulaTranslationFailures++;
                    }
                }
                // The snapshot falls back to the formula text when no result was saved; that text is not the cell's value.
                bool withoutResult = cell.Formula != null && !cell.HasStoredValue
                    && (cell.Value is null or "" || cell.Value is string shown && (shown == cell.Formula || shown == cell.StoredFormula));
                if (withoutResult) formulasWithoutResult++;
                else if (!SetOdsValue(converted, GetOdsValue(cell, source.DateSystem, timeStyles))) unsupportedStyles++;
                if (cell.Hyperlink != null && !string.IsNullOrWhiteSpace(cell.Hyperlink.Target)) {
                    string? href = null;
                    if (cell.Hyperlink.IsExternal) {
                        href = cell.Hyperlink.Target;
                    } else if (namedRangePlan.TryResolveHyperlinkName(cell.Hyperlink.Target, worksheet.Name,
                                   out string outputName)) {
                        href = "#" + outputName;
                    } else {
                        string address = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(cell.Hyperlink.Target);
                        if (address.Length > 0) href = "#" + address;
                    }
                    if (href != null) {
                        converted.SetHyperlink(withoutResult ? string.Empty : ValueText(cell.Value), href);
                        hyperlinks++;
                    } else {
                        unsupportedHyperlinks++;
                    }
                    if (!string.IsNullOrWhiteSpace(cell.Hyperlink.Tooltip)) hyperlinkTooltips++;
                }
                if (effective.IncludeBasicStyles && cell.Style != null) {
                    ApplyExcelStyle(target, converted, cell.Style, dataStyles, textStyles, withoutResult || cell.StoredValueType == "e" ? null : cell.Value as string, ref unsupportedStyles);
                    styles++;
                } else if (cell.Style != null) {
                    skippedStyles++;
                }
                if (worksheet.NoteOutsideThreads(cell) is { } note) {
                    converted.AddAnnotation(note.Text, note.Author);
                    comments++;
                    if (note.RichTextRuns.Any(HasRichTextFormatting)) richComments++;
                }
                cells++;
            }

            var threadedAnnotations = new Dictionary<(int Row, int Column), List<ExcelThreadedCommentInfo>>();
            foreach (ExcelThreadedCommentInfo threaded in worksheet.ThreadedComments) {
                if (!ExcelReference.TryParse(threaded.CellReference, out ExcelReference? reference)
                    || reference!.Kind != ExcelReferenceKind.Cell
                    || reference.IsQualified
                    || reference.Start.Row < 1
                    || reference.Start.Column < 1
                    || reference.Start.Row > effective.MaxRows
                    || reference.Start.Column > effective.MaxColumns) {
                    skippedCells++;
                    truncated = true;
                    continue;
                }
                var coordinate = (reference.Start.Row, reference.Start.Column);
                if (!threadedAnnotations.TryGetValue(coordinate, out List<ExcelThreadedCommentInfo>? annotationThread)) {
                    if (!materializedCoordinates.Contains(coordinate)) {
                        if (materializedCells >= effective.MaxCells) {
                            skippedCells++;
                            truncated = true;
                            continue;
                        }
                        materializedCoordinates.Add(coordinate);
                        materializedCells++;
                    }
                    annotationThread = new List<ExcelThreadedCommentInfo>();
                    threadedAnnotations.Add(coordinate, annotationThread);
                }
                annotationThread.Add(threaded);
                threadedComments++;
            }
            foreach (KeyValuePair<(int Row, int Column), List<ExcelThreadedCommentInfo>> entry in threadedAnnotations
                .OrderBy(item => item.Key.Row).ThenBy(item => item.Key.Column)) {
                OdsCell cell = sheet.Cell(entry.Key.Row - 1L, entry.Key.Column - 1L);
                ExcelThreadedCommentInfo first = entry.Value[0];
                string text = FormatThreadedCommentTranscript(entry.Value, includeMetadataForSingleRoot: cell.Annotation != null);
                if (cell.Annotation != null) {
                    cell.Annotation.Text = cell.Annotation.Text + "\n\nThreaded discussion:\n" + text;
                } else {
                    cell.AddAnnotation(text, first.Author, first.Created?.ToUniversalTime(), first.Id);
                }
            }

            int validationOrdinal = 0;
            foreach (ExcelDataValidation validation in worksheet.Validations) {
                validationOrdinal++;
                if (!TryCreateOdsValidationCondition(validation, source.DateSystem, formula => namedRangePlan.RewriteFormula(formula, worksheet.Name),
                    out OdsValidationConditionSyntax? condition)) {
                    skippedValidations++;
                    continue;
                }
                string? customBaseCellAddress = null;
                if ((condition!.FirstOperand?.IndexOf('[') >= 0 || condition.SecondOperand?.IndexOf('[') >= 0)
                    && !TryFormatExcelValidationBaseCell(validation.Range, worksheet.Name,
                        out customBaseCellAddress)) {
                    skippedValidations++;
                    continue;
                }

                string validationName = "validation_" + worksheetOrdinal.ToString(CultureInfo.InvariantCulture)
                    + "_" + validationOrdinal.ToString(CultureInfo.InvariantCulture);
                bool assigned = false;
                bool validationIncomplete = false;
                bool validationLimitReached = false;
                foreach (string a1Range in validation.Ranges) {
                    if (validationLimitReached) break;
                    if (!SpreadsheetRangeReference.TryParse(a1Range, SpreadsheetAddressDialect.ExcelA1, out SpreadsheetRangeReference? parsed)
                        || !parsed!.Start.IsCell || parsed.Start.SheetName != null
                        || (parsed.End != null && (!parsed.End.IsCell || parsed.End.SheetName != null))) {
                        validationIncomplete = true;
                        continue;
                    }
                    SpreadsheetCellReference end = parsed.End ?? parsed.Start;
                    long firstRow = parsed.Start.Row!.Value;
                    int firstColumn = parsed.Start.Column!.Value;
                    long lastRow = end.Row!.Value;
                    int lastColumn = end.Column!.Value;
                    if (firstRow > lastRow || firstColumn > lastColumn
                        || firstRow > effective.MaxRows || firstColumn > effective.MaxColumns) {
                        validationIncomplete = true;
                        truncated = true;
                        continue;
                    }
                    if (lastRow > effective.MaxRows || lastColumn > effective.MaxColumns) {
                        validationIncomplete = true;
                        truncated = true;
                    }
                    lastRow = Math.Min(lastRow, effective.MaxRows);
                    lastColumn = Math.Min(lastColumn, effective.MaxColumns);
                    for (long row = firstRow; row <= lastRow; row++) {
                        for (int column = firstColumn; column <= lastColumn; column++) {
                            var coordinate = (checked((int)row), column);
                            if (!materializedCoordinates.Contains(coordinate)) {
                                if (materializedCells >= effective.MaxCells) {
                                    truncated = true;
                                    validationIncomplete = true;
                                    validationLimitReached = true;
                                    break;
                                }
                                materializedCoordinates.Add(coordinate);
                                materializedCells++;
                            }
                            if (validationAssignments.TryGetValue(coordinate, out string? previousValidation)
                                && !string.Equals(previousValidation, validationName, StringComparison.Ordinal)) {
                                overlappingValidationAssignments++;
                            }
                            validationAssignments[coordinate] = validationName;
                            sheet.Cell(row - 1L, column - 1L).ValidationName = validationName;
                            assigned = true;
                        }
                        if (validationLimitReached) break;
                    }
                }
                if (assigned) {
                    OdsValidation convertedValidation = target.AddValidation(validationName, condition!, validation.AllowBlank);
                    if (customBaseCellAddress != null) convertedValidation.BaseCellAddress = customBaseCellAddress;
                    if (validation.Type == ExcelDataValidationType.List) {
                        convertedValidation.DisplayList = validation.SuppressDropDown
                            ? OdsValidationDisplayList.None
                            : OdsValidationDisplayList.Unsorted;
                    }
                    if (validation.PromptTitle != null || validation.Prompt != null) {
                        convertedValidation.SetHelpMessage(validation.PromptTitle, validation.Prompt, validation.ShowInputMessage);
                    } else if (validation.ShowInputMessage) {
                        convertedValidation.EnsureHelpMessage();
                    }
                    OdsValidationMessageType messageType = ParseOdsValidationMessageType(validation.ErrorStyle);
                    if (validation.ErrorTitle != null || validation.Error != null) {
                        convertedValidation.SetErrorMessage(
                            validation.ErrorTitle,
                            validation.Error,
                            messageType,
                            validation.ShowErrorMessage);
                    } else if (validation.ShowErrorMessage || messageType != OdsValidationMessageType.Stop) {
                        convertedValidation.EnsureErrorMessage(messageType, validation.ShowErrorMessage);
                    }
                    convertedValidations++;
                }
                if (!assigned || validationIncomplete) {
                    skippedValidations++;
                }
            }

            foreach (ExcelMergedRangeInfo merged in worksheet.MergedRanges) {
                if (merged.StartRow < 1 || merged.StartColumn < 1 || merged.StartRow > effective.MaxRows ||
                    merged.StartColumn > effective.MaxColumns || merged.EndRow > effective.MaxRows ||
                    merged.EndColumn > effective.MaxColumns) {
                    skippedMerges++;
                    truncated = true;
                    continue;
                }
                long rowSpan = merged.EndRow - merged.StartRow + 1L;
                long columnSpan = merged.EndColumn - merged.StartColumn + 1L;
                long mergeCells = checked(rowSpan * columnSpan);
                if (mergeCells > OdsSheet.DefaultMaxMergeCells) {
                    skippedMerges++;
                    truncated = true;
                    continue;
                }
                long remaining = effective.MaxCells - materializedCells;
                long newlyMaterializedCells = 0;
                for (int row = merged.StartRow; row <= merged.EndRow && newlyMaterializedCells <= remaining; row++) {
                    for (int column = merged.StartColumn; column <= merged.EndColumn; column++) {
                        if (!materializedCoordinates.Contains((row, column))) newlyMaterializedCells++;
                        if (newlyMaterializedCells > remaining) break;
                    }
                }
                if (newlyMaterializedCells > remaining) {
                    skippedMerges++;
                    truncated = true;
                    continue;
                }
                if (effective.IncludeBasicStyles && materializedCoordinates.Contains((merged.StartRow, merged.StartColumn))) {
                    ApplyMergedOutline(sheet.Cell(merged.StartRow - 1L, merged.StartColumn - 1L),
                        columnSpan > 1L && materializedCoordinates.Contains((merged.StartRow, merged.EndColumn)) ? sheet.Cell(merged.StartRow - 1L, merged.EndColumn - 1L) : null,
                        rowSpan > 1L && materializedCoordinates.Contains((merged.EndRow, merged.StartColumn)) ? sheet.Cell(merged.EndRow - 1L, merged.StartColumn - 1L) : null);
                }
                sheet.MergeCells(merged.StartRow - 1L, merged.StartColumn - 1L, rowSpan, columnSpan, mergeCells);
                for (int row = merged.StartRow; row <= merged.EndRow; row++) {
                    for (int column = merged.StartColumn; column <= merged.EndColumn; column++) {
                        materializedCoordinates.Add((row, column));
                    }
                }
                materializedCells += newlyMaterializedCells;
                merges++;
            }
            ExcelConditionalFormatExport conditions = ConvertExcelConditionalFormats(source.Sheets[worksheetOrdinal - 1], target, sheet, effective,
                namedRangePlan, conditionalStyleNames, materializedCoordinates, ref materializedCells);
            convertedConditionalRules += conditions.Converted;
            incompleteConditionalRules += conditions.Incomplete;
            unsupportedConditionalRules += conditions.Unsupported;
            unmappedConditionalRules += conditions.Unmapped;
            if (conditions.Formats != null) conditionalFormats.Add((sheet, conditions.Formats));
            convertedCellsBySheet.Add(worksheet.Name, materializedCoordinates);
            ConvertExcelTextOutsideCells(source.Sheets[worksheetOrdinal - 1], worksheetOrdinal, target, sheet, effective, shapeStyles,
                materializedCoordinates, ref materializedCells, ref truncated, report);
            tables += worksheet.Tables.Count;
            if (worksheet.AutoFilter != null) filters++;
            if (worksheet.FrozenRowCount > 0 || worksheet.FrozenColumnCount > 0 || worksheet.RightToLeft || !worksheet.ShowGridlines) {
                report.Add("worksheet-views", OdfConversionMappingStatus.Unsupported, 1,
                    "Frozen panes and Excel-specific worksheet view settings are not represented by the current ODS typed surface.");
            }
            if (worksheet.Protection != null) report.Add("worksheet-protection", OdfConversionMappingStatus.Unsupported, 1);
        }

        // Charts and pivots copy text from the converted cells, so it is made writable first.
        int replacedTexts = target.ReplaceInvalidXmlCharacters();
        var omittedCharts = new Dictionary<string, int>(StringComparer.Ordinal);
        int changedBarShapes = 0, changedBubbleSizes = 0;
        int convertedCharts = ConvertExcelCharts(source, target, effective, convertedCellsBySheet,
            ref materializedCells, ref truncated, out int sourceChartFrames,
            omittedCharts, ref replacedTexts, ref changedBarShapes, ref changedBubbleSizes);
        var omittedPivots = new Dictionary<string, int>(StringComparer.Ordinal);
        int convertedPivots = ConvertExcelPivots(source, snapshot, target, effective, convertedCellsBySheet, omittedPivots, out int filteredPivots);
        // The conditional formats follow the rows of their sheet, which are complete now.
        foreach ((OdsSheet sheet, XElement formats) in conditionalFormats) sheet.Element.Add(formats);
        foreach (NamedRangeConversionEntry named in namedRangePlan.Entries) {
            target.AddNamedRange(named.OutputName, named.Address, SpreadsheetAddressConverter.WholeRangeBaseCellAddress(named.Address));
        }
        if (snapshot.ActiveWorksheetIndex.GetValueOrDefault() > 0) {
            report.Add("worksheet-views", OdfConversionMappingStatus.Unsupported, 1,
                "The active Excel worksheet is not represented by the current ODS typed surface; ODS consumers will select their default sheet.");
        }
        int namedRanges = namedRangePlan.Entries.Count;
        int builtInNames = namedRangePlan.BuiltInCount;
        int unsupportedNamedExpressions = namedRangePlan.UnsupportedExpressionCount;
        int disambiguatedNames = namedRangePlan.DisambiguatedCount;

        AddConverted(report, "worksheets", snapshot.Worksheets.Count);
        if (convertedConditionalRules > 0) report.Add("conditional-formatting",
            OdfConversionMappingStatus.Approximated, convertedConditionalRules,
            "Conditional-formatting rules are listed with their sheet the way LibreOffice stores them, and comparisons and formulas also as ODF style maps. Of several conditions on the same cells only the first true one applies.");
        if (incompleteConditionalRules > 0) report.Add("conditional-formatting-looks", OdfConversionMappingStatus.Approximated, incompleteConditionalRules,
            "Borders and number formats of conditional-formatting rules, and borders and right-to-left direction of data bars, were not transferred.");
        if (unmappedConditionalRules > 0) report.Add("conditional-formatting-style-maps", OdfConversionMappingStatus.Approximated, unmappedConditionalRules,
            "These rules cover too many cells to repeat them as ODF style maps, so only applications that read the list of LibreOffice show them.");
        AddUnsupported(report, "conditional-formatting", unsupportedConditionalRules,
            "Reversed and custom icon sets and conditional-formatting rules whose formula OpenDocument cannot hold were not transferred.");
        AddConverted(report, "cells", cells);
        AddConverted(report, "rows", rows);
        if (columns > 0) report.Add("column-layout", OdfConversionMappingStatus.Approximated, columns,
            "Excel character-unit column widths are converted to approximate physical widths.");
        AddConverted(report, "merges", merges);
        AddConverted(report, "hyperlinks", hyperlinks);
        AddUnsupported(report, "hyperlinks", unsupportedHyperlinks,
            "Internal hyperlink targets that are neither cell addresses nor transferred named ranges were omitted.");
        AddUnsupported(report, "hyperlink-tooltips", hyperlinkTooltips,
            "Excel hyperlink ScreenTips have no equivalent in the current ODS hyperlink model.");
        AddConverted(report, "named-ranges", namedRanges);
        if (disambiguatedNames > 0) report.Add("sheet-local-named-ranges", OdfConversionMappingStatus.Approximated, disambiguatedNames,
            "Excel names that collide after ODS workbook-scope projection were made unique, and affected formulas and internal hyperlinks were rewritten to the converted names.");
        if (formulas > 0) report.Add("formulas", OdfConversionMappingStatus.Approximated, formulas,
            "Formula syntax is parsed and translated to OpenFormula; cached values are retained.");
        if (formulaTranslationFailures > 0) report.Add("formulas", OdfConversionMappingStatus.Skipped, formulaTranslationFailures,
            "Formula syntax without a safe OpenFormula representation was omitted; the cached cell value was retained.");
        if (formulasWithoutResult > 0) report.Add("formula-results", OdfConversionMappingStatus.Approximated, formulasWithoutResult,
            "Formulas saved without a result have no value to show until the ODS file is recalculated.");
        if (styles > 0) report.Add("cell-styles", OdfConversionMappingStatus.Approximated, styles,
            "Bold, italic, font, foreground, fill, and common number formats are mapped; other Excel style details are omitted.");
        if (skippedStyles > 0) report.Add("cell-styles", OdfConversionMappingStatus.Skipped, skippedStyles,
            "Cell styles were omitted because IncludeBasicStyles is disabled.");
        if (unsupportedStyles > 0) report.Add("cell-format-details", OdfConversionMappingStatus.Unsupported, unsupportedStyles);
        AddConverted(report, "comments", comments - richComments);
        if (richComments > 0) report.Add("comments", OdfConversionMappingStatus.Approximated, richComments,
            "Legacy Excel comment text and authors are retained, but rich-text run formatting is flattened in ODS annotations.");
        if (threadedComments > 0) report.Add("threaded-comments", OdfConversionMappingStatus.Approximated, threadedComments,
            "Each cell thread was flattened into one schema-valid ODS annotation transcript that retains comment bodies and available author, timestamp, identity, parent, and resolved-state metadata.");
        AddConverted(report, "validations", convertedValidations);
        if (skippedValidations > 0) report.Add("validations", OdfConversionMappingStatus.Unsupported, skippedValidations,
            "Unsupported validation rules and ranges, plus assignments clipped by configured conversion limits, were not mapped completely.");
        AddUnsupported(report, "validation-overlaps", overlappingValidationAssignments,
            "ODF cells can reference only one validation rule; where Excel rules overlap, the later workbook rule was retained for that cell.");
        AddUnsupported(report, "structured-tables", tables, "Table cells remain; Excel table semantics and styles are not translated.");
        AddUnsupported(report, "filters", filters, "Filter state is not translated.");
        AddUnsupported(report, "built-in-names", builtInNames, "Excel print-area and print-title names are not translated.");
        AddUnsupported(report, "named-expressions", unsupportedNamedExpressions,
            "Excel defined names that contain constants or formulas instead of representable A1 ranges are not translated to ODS.");
        if (convertedCharts > 0) report.Add("charts", OdfConversionMappingStatus.Approximated, convertedCharts,
            "Column, bar, line, area, pie, doughnut, radar, scatter, stock and bubble charts keep their linked cells, empty cells, title, approximate placement, series kinds, second value axis, depth, and point fills, hatches and outlines. Other styling, axis settings, viewing angles, legends and interactions are not transferred.");
        if (changedBarShapes > 0) report.Add("chart-bar-shapes", OdfConversionMappingStatus.Approximated, changedBarShapes,
            "Cones and pyramids that taper towards the largest value of the chart became complete cones and pyramids, the only form ODF has.");
        if (changedBubbleSizes > 0) report.Add("chart-bubble-sizes", OdfConversionMappingStatus.Approximated, changedBubbleSizes,
            "ODF always sizes bubbles by their area. A bubble scale, sizes shown as widths and bubbles with negative sizes are not kept.");
        int sourceChartObjects = sourceChartFrames +
            Math.Max(0, snapshot.ChartPartCount - source.CountReferencedClassicChartParts());
        foreach (KeyValuePair<string, int> omission in omittedCharts) AddUnsupported(report, "charts", omission.Value, omission.Key);
        AddUnsupported(report, "charts", Math.Max(0, sourceChartObjects - convertedCharts - omittedCharts.Values.Sum()),
            "Excel 2016 charts, charts that no worksheet shows, and charts beyond the configured limits are not translated.");
        if (convertedPivots > 0) report.Add("pivot-tables", OdfConversionMappingStatus.Approximated, convertedPivots,
            "Pivots become ODF data pilots with their fields, values, page filters, hidden items, and number, date and hand-picked groups. Excel cache, style, layout, sorting, subtotal, value caption and interaction details are not transferred.");
        if (filteredPivots > 0) report.Add("pivot-filters", OdfConversionMappingStatus.Approximated, filteredPivots,
            "Label, value and date filters of pivots become the items that they hide or the source records that they show. Both stay as they are when the source data changes.");
        foreach (KeyValuePair<string, int> omission in omittedPivots) AddUnsupported(report, "pivot-tables", omission.Value, omission.Key);
        AddUnsupported(report, "pivot-tables", Math.Max(0, snapshot.PivotTablePartCount - convertedPivots - omittedPivots.Values.Sum()),
            "Pivots that belong to no worksheet or whose definition cannot be read are not translated.");
        AddUnsupported(report, "slicers", snapshot.SlicerPartCount, null);
        AddUnsupported(report, "timelines", snapshot.TimelinePartCount, null);
        AddUnsupported(report, "slicer-binding-metadata", snapshot.SlicerBindingMetadataPartCount,
            "OfficeIMO slicer binding metadata is not represented in ODS.");
        AddUnsupported(report, "timeline-binding-metadata", snapshot.TimelineBindingMetadataPartCount,
            "OfficeIMO timeline binding metadata is not represented in ODS.");
        AddUnsupported(report, "connections", snapshot.ConnectionPartCount, null);
        AddUnsupported(report, "query-tables", snapshot.QueryTablePartCount, null);
        if (truncated) report.Add("expansion-limits", OdfConversionMappingStatus.Skipped, 1,
            $"Configured limits omitted content or assignments, including {skippedCells} cells, {skippedRows} rows, {skippedColumns} columns, and {skippedMerges} merges.");
        replacedTexts += target.ReplaceInvalidXmlCharacters();
        if (replacedTexts > 0) report.Add("text-characters", OdfConversionMappingStatus.Approximated, replacedTexts,
            "Control characters and unpaired surrogates, which XML cannot hold, were replaced with U+FFFD.");
        return new OdfConversionResult<OdsDocument>(target, report).ApplyPolicy(effective.LossPolicy);
    }

    internal static OdfConversionResult<ExcelDocument> ConvertToExcelWithEvidence(this OdsDocument source,
        OdsExcelExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.OpenDocument, () => ConvertToExcelWithEvidenceCore(source, options));

    private static OdfConversionResult<ExcelDocument> ConvertToExcelWithEvidenceCore(OdsDocument source, OdsExcelExportOptions? options) {
        ArgumentNullException.ThrowIfNull(source);
        OdsExcelExportOptions effective = OdsExcelExportOptions.CreateEffective(options);
        ExcelDocument target = ExcelDocument.Create(new MemoryStream());
        var report = new OdfConversionReport("ODS", "XLSX");
        target.Properties.Title = source.Properties.Title;
        target.Properties.Author = source.Properties.Author;
        target.Properties.Subject = source.Properties.Subject;
        ImportWorkbookDefaultFont(source, target);
        double columnDigitWidth = GetColumnDigitWidth(target);
        var sourceLayout = new ExcelSourceLayout(columnDigitWidth);
        var dataStyles = source.DataStyles.GroupBy(style => style.Name, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
        IReadOnlyDictionary<string, string> textFormats = ReadOdsTextFormats(source);
        var sourceValidations = source.Validations
            .GroupBy(validation => validation.Name, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
        var sheetTargets = source.Sheets.Select(ods => (Source: ods, Target: target.AddSheet(ods.Name))).ToList();
        // Excel writes one table for each scenario, under names other scenarios may use. References mean the first.
        var sheetNameMap = sheetTargets.GroupBy(pair => pair.Source.Name, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.First().Target.Name, StringComparer.Ordinal);
        OdsNamedRangeConversionPlan namedRangePlan = BuildOdsNamedRangeConversionPlan(source.NamedRanges, sheetNameMap);
        CultureInfo textCaseCulture = OdfTextCultureResolver.Resolve(source.Properties.Language);

        long expandedCells = 0;
        // What the outlines of merged areas leave of the cell limit.
        long cellBudget = effective.MaxCells;
        int cells = 0, formulas = 0, formulaTranslationFailures = 0, styles = 0, hyperlinks = 0, externalHyperlinks = 0, comments = 0, sourceComments = 0, combinedComments = 0, metadataTranscriptComments = 0, merges = 0, rowLayouts = 0, columnLayouts = 0;
        int invalidValues = 0, approximatedValues = 0, normalizedDateTimeOffsets = 0, validations = 0, convertedValidations = 0, unsupportedValidationAssignments = 0, sortedValidationLists = 0, unsupportedHyperlinks = 0, unsupportedMeasurements = 0, unsupportedDataStyleFormats = 0, approximatedDataStyleFormats = 0, skippedStyles = 0, renamedSheets = 0, worksheetCount = 0;
        int approximatedFontFamilyLists = 0, unsupportedFontFamilies = 0;
        int approximatedTextDecorations = 0, unsupportedCapitalization = 0, unsupportedCellLayout = 0;
        int unsupportedInheritedBlankStyles = 0, unmaterializedBlankTailRows = 0, paintedBlankTailRows = 0;
        int printRanges = 0, unsupportedPrintRanges = 0;
        int pageLayouts = 0, unsupportedPageSettings = 0, printTitles = 0, pageBreaks = 0, omittedPageBreaks = 0;
        int unsupportedRowGroups = 0, unsupportedColumnGroups = 0;
        int filteredRows = 0, filteredColumns = 0;
        int forcedVisibleWorksheets = 0;
        int shapeTexts = 0, headerFooters = 0, longHeaderFooters = 0, omittedTexts = 0;
        var headerFields = new HashSet<XElement>();
        var chartTargets = new List<(OdsSheet Source, ExcelSheet Target)>();
        var pivotConvertedCells = new Dictionary<string, List<long>>(StringComparer.Ordinal);
        var pivotSheets = new HashSet<string>(StringComparer.Ordinal);
        foreach (OdsDataPilotTable pivot in source.DataPilotTables) {
            foreach (string? address in new[] { pivot.SourceRangeAddress, pivot.TargetRangeAddress }) {
                if (SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? range)
                    && !string.IsNullOrEmpty(range?.Start.SheetName)) pivotSheets.Add(range!.Start.SheetName!);
            }
        }
        bool truncated = false;
        long repeatedCharacters = 0;
        long maxRepeatedCharacters = MaxRepeatedCharactersPerCell *
            Math.Min(Math.Max(effective.MaxCells, 1_000_000L), long.MaxValue / MaxRepeatedCharactersPerCell);
        ExcelSheet? activeTarget = null;
        ExcelSheet? firstTarget = null;
        var conditionalLooks = new OdsConditionalLooks(source);
        // Every rule names its cells, so many rules for scattered cells could otherwise grow far beyond the sheet.
        long conditionalReferencesLeft = effective.MaxCells;
        var conditionalPlans = new Dictionary<string, IReadOnlyList<OdsConditionalStylePlan>?>(StringComparer.Ordinal);
        var convertedConditionalStyles = new HashSet<string>(StringComparer.Ordinal);
        // Styles with a cell where conditions of the sheet itself arrived in place of theirs, and with one where that is not so.
        var repeatedConditionalStyles = new HashSet<string>(StringComparer.Ordinal);
        var unrepeatedConditionalStyles = new HashSet<string>(StringComparer.Ordinal);
        var blankConditionalStyles = new HashSet<string>(StringComparer.Ordinal);
        int conditionalTargetLimitFailures = 0, sheetConditions = 0, unsupportedSheetConditions = 0;
        var paintedDefaultStyles = new Dictionary<string, bool>(StringComparer.Ordinal);
        var cellEdges = new Dictionary<string, OdsCellEdges>(StringComparer.Ordinal);
        var edgeStyleIndexes = new Dictionary<(uint BaseStyle, string Key), uint>();
        int approximatedEdges = 0, pictures = 0, omittedPictures = 0;
        // Cells that only have a look give way to the values that follow, also those of later sheets.
        long[] sheetValues = sheetTargets.Select(pair => CountValueCells(pair.Source, effective)).ToArray();
        long valuesAhead = 0L;
        long RoomForLooks() => cellBudget - expandedCells - valuesAhead;
        int sheetPosition = 0;
        foreach (var pair in sheetTargets) {
            OdsSheet odsSheet = pair.Source;
            ExcelSheet sheet = pair.Target;
            valuesAhead = 0L;
            for (int index = sheetPosition; index < sheetValues.Length; index++) valuesAhead = SaturatingAdd(valuesAhead, sheetValues[index]);
            sheetPosition++;
            chartTargets.Add((odsSheet, sheet));
            List<long>? pivotCells = null;
            if (pivotSheets.Contains(odsSheet.Name) && !pivotConvertedCells.ContainsKey(odsSheet.Name)) {
                pivotCells = new List<long>();
                pivotConvertedCells.Add(odsSheet.Name, pivotCells);
            }
            var validationTargets = new Dictionary<string, List<string>>(StringComparer.Ordinal);
            void AddValidationTarget(string name, string reference) {
                if (!validationTargets.TryGetValue(name, out List<string>? targets)) validationTargets.Add(name, targets = new List<string>());
                targets.Add(reference);
            }
            var sheetComments = new List<(int Row, int Column, string Text, string Author)>();
            var conditionalTargets = new Dictionary<string, OdsConditionalCells>(StringComparer.Ordinal);
            var layoutStyleIndexes = new Dictionary<(uint BaseStyle, ExcelHorizontalAlignment? Horizontal,
                ExcelVerticalAlignment? Vertical, bool? Wrap), uint>();
            OdsSheetConditions listedConditions = effective.IncludeBasicStyles ? ReadSheetConditions(sheet, odsSheet, effective, conditionalLooks,
                formula => ExcelDocument.ReplaceSheetNameReferences(namedRangePlan.RewriteFormula(formula), sheetNameMap), ref conditionalReferencesLeft) : new OdsSheetConditions();
            firstTarget ??= sheet;
            worksheetCount++;
            if (!string.Equals(sheet.Name, odsSheet.Name, StringComparison.Ordinal)) renamedSheets++;
            sheet.Hidden(odsSheet.Hidden);
            if (!odsSheet.Hidden && activeTarget == null) activeTarget = sheet;
            unsupportedRowGroups += odsSheet.Element.Descendants(OdfNamespaces.Table + "table-row-group").Count();
            unsupportedColumnGroups += odsSheet.Element.Descendants(OdfNamespaces.Table + "table-column-group").Count();
            filteredRows += odsSheet.Element.Descendants(OdfNamespaces.Table + "table-row").Count(row =>
                (string?)row.Attribute(OdfNamespaces.Table + "visibility") == "filter");
            filteredColumns += odsSheet.Element.Descendants(OdfNamespaces.Table + "table-column").Count(column =>
                (string?)column.Attribute(OdfNamespaces.Table + "visibility") == "filter");

            IReadOnlyList<OdsColumnRun> columnRuns = odsSheet.ColumnRuns;
            var blankStyleCache = new Dictionary<string, bool>(StringComparer.Ordinal);
            bool AffectsBlankCell(string? styleName) =>
                HasVisibleBlankCellStyle(source, styleName, blankStyleCache);
            var paintedBlankStyleCache = new Dictionary<string, bool>(StringComparer.Ordinal);
            // Office suites pad each used row to the sheet edge with one styled blank run.
            // Expanding that padding creates thousands of empty cells and printed pages.
            bool IsStyledBlankTail(IReadOnlyList<OdsCellRun> runs, int index) {
                OdsCellRun run = runs[index];
                return index == runs.Count - 1 && run.StyleName != null && IsBlankCellRun(run) &&
                    SaturatingAdd(run.StartColumn, run.RepeatCount) >= MinimumProducerSheetColumns;
            }
            bool IsInertBlankTail(IReadOnlyList<OdsCellRun> runs, int index) =>
                IsStyledBlankTail(runs, index) && !PaintsBlankCell(source, runs[index].StyleName, paintedBlankStyleCache);
            // Pivot conversion needs the cells of every DataPilot source and output range on this sheet.
            long retainedTailColumns = GetDataPilotColumnExtent(source, odsSheet.Name);
            var visibleBlankColumnStyles = new List<(long Start, long End)>();
            foreach (OdsColumnRun column in columnRuns) {
                if (column.StartColumn >= effective.MaxColumns) break;
                if (AffectsBlankCell(column.DefaultCellStyleName))
                    visibleBlankColumnStyles.Add((column.StartColumn,
                        Math.Min(SaturatingAdd(column.StartColumn, column.RepeatCount), effective.MaxColumns)));
            }
            OdfStyle? defaultCellStyle = source.Styles.FindDefault(OdfStyleFamily.TableCell);
            XElement? defaultCellProperties = defaultCellStyle?.Element.Element(OdfNamespaces.Style + "table-cell-properties");
            bool hasDefaultCellStyle = defaultCellProperties != null &&
                (defaultCellProperties.HasAttributes || defaultCellProperties.HasElements);
            bool hasPopulatedDefaultCellStyle = defaultCellStyle != null &&
                (defaultCellStyle.Element.Elements().Any(properties => properties.HasAttributes || properties.HasElements) ||
                 defaultCellStyle.Element.Attribute(OdfNamespaces.Style + "data-style-name") != null);
            double? uniformDefaultColumnWidth = effective.MaxColumns == 16_384
                ? TryGetUniformColumnWidth(columnRuns, columnDigitWidth) : null;
            double? defaultColumnWidth = uniformDefaultColumnWidth ??
                (effective.MaxColumns == 16_384 ? TryGetDominantColumnWidth(columnRuns, columnDigitWidth) : null);
            if (defaultColumnWidth.HasValue) sheet.DefaultColumnWidth(ExcelColumnWidth.Characters(defaultColumnWidth.Value));
            if (uniformDefaultColumnWidth.HasValue)
                columnLayouts = (int)Math.Min(int.MaxValue, (long)columnLayouts + effective.MaxColumns);
            var columnWidths = new Dictionary<int, ExcelColumnWidth>();
            foreach (OdsColumnRun columnRun in uniformDefaultColumnWidth.HasValue
                ? Array.Empty<OdsColumnRun>() : columnRuns) {
                long columnEnd = SaturatingAdd(columnRun.StartColumn, columnRun.RepeatCount);
                long lastExclusive = Math.Min(columnEnd, effective.MaxColumns);
                if (defaultColumnWidth.HasValue && !columnRun.Hidden && columnRun.Width.HasValue
                    && TryGetPoints(columnRun.Width, out double defaultPoints)
                    && Math.Abs(PointsToExcelWidth(defaultPoints, columnDigitWidth) - defaultColumnWidth.Value) <= 0.0001D) {
                    columnLayouts = (int)Math.Min(int.MaxValue,
                        (long)columnLayouts + Math.Max(0, lastExclusive - columnRun.StartColumn));
                    if (columnEnd > effective.MaxColumns) truncated = true;
                    continue;
                }
                for (long column = columnRun.StartColumn; column < lastExclusive; column++) {
                    if (!columnRun.Hidden && !columnRun.Width.HasValue) continue;
                    int excelColumn = checked((int)column + 1);
                    if (columnRun.Hidden) sheet.ColumnHidden(excelColumn, true);
                    if (columnRun.Width.HasValue) {
                        if (TryGetPoints(columnRun.Width, out double points)) {
                            double characters = PointsToExcelWidth(points, columnDigitWidth);
                            if (characters > 0D) columnWidths[excelColumn] = ExcelColumnWidth.Characters(characters);
                            else sheet.ColumnWidth(excelColumn, ExcelColumnWidth.Characters(characters));
                        }
                        else unsupportedMeasurements++;
                    }
                    columnLayouts++;
                }
                if (columnEnd > effective.MaxColumns) truncated = true;
            }
            if (columnWidths.Count > 0) sheet.SetColumnWidths(columnWidths);

            IReadOnlyList<OdsRowRun> rowRuns = odsSheet.GetRowRuns(columnRuns);
            sourceLayout.PrintedEnds[sheet.Name] = FindPrintedEnd(source, rowRuns, paintedBlankStyleCache);
            if (odsSheet.Element.Attribute(OdfNamespaces.Table + "print") is { } print && !OdfBoolean.ReadCompatible(print.Value, true)) sourceLayout.UnprintedSheets.Add(sheet.Name);
            int materializedRowLayouts = 0;
            double? uniformDefaultRowHeight = effective.MaxRows == 1_048_576
                ? TryGetUniformRowHeight(rowRuns) : null;
            if (uniformDefaultRowHeight.HasValue) sheet.DefaultRowHeight(OfficeIMO.OfficeLength.Points(uniformDefaultRowHeight.Value));
            // The rows and columns that content, painted cells and print ranges take. Blank padding that runs to a sheet edge
            // does not count. Few sheets need to know.
            (long Rows, long Columns)? usedArea = null;
            (long Rows, long Columns) GetUsedArea() {
                (long rows, long columns) = GetPrintRangeExtent(odsSheet, effective);
                foreach (OdsRowRun run in rowRuns) {
                    IReadOnlyList<OdsCellRun> runs = run.CellRuns;
                    if (RunsToSheetEnd(run) && runs.All(IsBlankCellRun)) continue;
                    int last = runs.Count - 1;
                    while (last >= 0 && (IsStyledBlankTail(runs, last) || IsBlankCellRun(runs[last]) &&
                        !PaintsBlankCell(source, runs[last].StyleName, paintedBlankStyleCache))) last--;
                    if (last < 0) continue;
                    rows = Math.Max(rows, SaturatingAdd(run.StartRow, run.RepeatCount));
                    columns = Math.Max(columns, SaturatingAdd(runs[last].StartColumn, Math.Max(runs[last].RepeatCount, runs[last].ColumnSpan)));
                }
                return (rows, columns);
            }
            bool PaintsDefault(string? styleName) {
                if (styleName == null) return false;
                if (!paintedDefaultStyles.TryGetValue(styleName, out bool paints))
                    paintedDefaultStyles.Add(styleName, paints = PaintsBlankCell(source, styleName, paintedBlankStyleCache) && !HasConditionalStyle(source, styleName));
                return paints;
            }
            bool paintsDefaults = effective.IncludeBasicStyles && (columnRuns.Any(column => PaintsDefault(column.DefaultCellStyleName)) ||
                rowRuns.Any(row => PaintsDefault(row.DefaultCellStyleName)));
            (long Rows, long Columns) defaultPaintArea = paintsDefaults ? GetUsedArea() : (0L, 0L);
            // A large area of such cells would only make the workbook heavy.
            if (defaultPaintArea.Rows > 0L && defaultPaintArea.Columns > Math.Min(effective.MaxCells / 4L, MaximumDefaultPaintedCells) / defaultPaintArea.Rows) paintsDefaults = false;
            // The columns with a painted default, joined where they touch.
            var paintedDefaultColumns = new List<(long Start, long End)>();
            if (paintsDefaults) foreach (OdsColumnRun column in columnRuns.Where(column => PaintsDefault(column.DefaultCellStyleName))) {
                long end = SaturatingAdd(column.StartColumn, column.RepeatCount);
                int previous = paintedDefaultColumns.Count - 1;
                if (previous >= 0 && paintedDefaultColumns[previous].End == column.StartColumn) paintedDefaultColumns[previous] = (paintedDefaultColumns[previous].Start, end);
                else paintedDefaultColumns.Add((column.StartColumn, end));
            }
            // Both lists run from left to right, so one pass finds a blank cell in such a column.
            bool HasBlankInPaintedColumn(IReadOnlyList<OdsCellRun> runs) {
                int painted = 0;
                foreach (OdsCellRun run in runs) {
                    long end = Math.Min(defaultPaintArea.Columns, SaturatingAdd(run.StartColumn, run.RepeatCount));
                    while (painted < paintedDefaultColumns.Count && paintedDefaultColumns[painted].End <= run.StartColumn) painted++;
                    if (painted == paintedDefaultColumns.Count) return false;
                    if (paintedDefaultColumns[painted].Start < end && !run.IsCovered && !IsSignificant(run)) return true;
                }
                return false;
            }
            // The height of the unused rows below the data is the default one when every other row has its own.
            OdsRowRun? unusedRows = !uniformDefaultRowHeight.HasValue && rowRuns.Count > 1 && effective.MaxRows == 1_048_576 ? rowRuns[rowRuns.Count - 1] : null;
            if (unusedRows != null && (unusedRows.Hidden || !RunsToSheetEnd(unusedRows) || !unusedRows.Height.HasValue ||
                    !TryGetPoints(unusedRows.Height, out double unusedHeight) || unusedHeight <= 0D ||
                    !unusedRows.CellRuns.All(IsBlankCellRun) || rowRuns.Any(static run => !run.Height.HasValue))) unusedRows = null;
            // No row in Excel is higher than 409 points.
            if (unusedRows != null) sheet.DefaultRowHeight(OfficeLength.Points(Math.Min(409D, unusedRows.Height!.Value.ToPoints())));
            foreach (OdsRowRun rowRun in rowRuns) {
                IReadOnlyList<OdsCellRun> cellRuns = rowRun.CellRuns;
                // A rule on empty cells often runs to the end of the sheet. It takes a range and no cells.
                foreach (OdsCellRun blank in cellRuns.Where(static cell => cell.ValidationName != null && !cell.IsCovered && !IsSignificant(cell))) {
                    long lastRow = Math.Min(SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount), effective.MaxRows);
                    long lastColumn = Math.Min(SaturatingAdd(blank.StartColumn, blank.RepeatCount), effective.MaxColumns);
                    if (lastRow < SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount) || lastColumn < SaturatingAdd(blank.StartColumn, blank.RepeatCount)) truncated = true;
                    if (lastRow <= rowRun.StartRow || lastColumn <= blank.StartColumn) continue;
                    string first = SpreadsheetAddressConverter.ToA1((int)rowRun.StartRow + 1, (int)blank.StartColumn + 1);
                    string last = SpreadsheetAddressConverter.ToA1((int)lastRow, (int)lastColumn);
                    AddValidationTarget(blank.ValidationName!, first == last ? first : first + ":" + last);
                    validations = (int)Math.Min(int.MaxValue, validations + (lastRow - rowRun.StartRow) * (lastColumn - blank.StartColumn));
                }
                bool hiddenRowRun = rowRun.Hidden;
                OfficeLength? rowHeight = rowRun.Height;
                // Producer ODS files commonly encode the unused tail as one very large empty row run.
                // No worksheet output depends on expanding that run.
                bool inertTail = cellRuns.Count > 0 && IsInertBlankTail(cellRuns, cellRuns.Count - 1);
                bool ignorableTail = inertTail && cellRuns[cellRuns.Count - 1].StartColumn >= retainedTailColumns;
                // A fill or border that runs to the sheet edge becomes the format of the row. Conditional styles need cells.
                OdsCellRun? paintedTail = effective.IncludeBasicStyles && cellRuns.Count > 0 && !inertTail &&
                    IsStyledBlankTail(cellRuns, cellRuns.Count - 1) ? cellRuns[cellRuns.Count - 1] : null;
                if (paintedTail != null && (!RunsToSheetEdge(paintedTail) || paintedTail.StartColumn < retainedTailColumns ||
                        paintedTail.StartColumn >= effective.MaxColumns || HasConditionalStyle(source, paintedTail.StyleName)))
                    paintedTail = null;
                // Cells stay across the used columns, since pages show the format of cells. The rest of the row is its format.
                if (paintedTail != null) usedArea ??= GetUsedArea();
                long firstRowFormatColumn = paintedTail == null ? 0L : Math.Max(paintedTail.StartColumn, usedArea!.Value.Columns);
                // The same padding below the data covers every remaining row, and nothing prints there.
                long paddingStart = paintedTail != null && !hiddenRowRun && RunsToSheetEnd(rowRun)
                    ? Math.Max(rowRun.StartRow, usedArea!.Value.Rows) : long.MaxValue;
                if (paddingStart < SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount)) {
                    long count = Math.Min(SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount), effective.MaxRows) - paddingStart;
                    if (count > 0) paintedBlankTailRows = (int)Math.Min(int.MaxValue, paintedBlankTailRows + count);
                    if (SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount) > effective.MaxRows) truncated = true;
                    if (paddingStart == rowRun.StartRow) continue;
                }
                // Blank cells between the content show the fill and borders that their row or column gives them.
                long paintedColumns = 0L;
                if (paintsDefaults && rowRun.StartRow < defaultPaintArea.Rows) {
                    paintedColumns = defaultPaintArea.Columns;
                    if (!PaintsDefault(rowRun.DefaultCellStyleName) && !HasBlankInPaintedColumn(cellRuns)) paintedColumns = 0L;
                }
                bool emptyRun = !hiddenRowRun && paintedColumns == 0L
                    && cellRuns.Where((cellRun, index) => !(ignorableTail && index == cellRuns.Count - 1))
                        .All(cellRun => cellRun.IsCovered || !IsSignificant(cellRun));
                if (emptyRun && (!rowHeight.HasValue || uniformDefaultRowHeight.HasValue || rowRun == unusedRows)) {
                    long count = Math.Min(SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount), effective.MaxRows)
                        - rowRun.StartRow;
                    if (unsupportedInheritedBlankStyles < int.MaxValue && rowRun.StartRow < effective.MaxRows &&
                        (cellRuns.Any(cellRun => !cellRun.IsCovered && cellRun.StartColumn < effective.MaxColumns &&
                            HasInheritedStyleOnBlankRun(rowRun, cellRun, visibleBlankColumnStyles, hasDefaultCellStyle, AffectsBlankCell)) ||
                         HasInheritedStyleOnUnserializedTail(rowRun, cellRuns, visibleBlankColumnStyles,
                             hasDefaultCellStyle, effective.MaxColumns, AffectsBlankCell)))
                        unsupportedInheritedBlankStyles = (int)Math.Min(int.MaxValue, (long)unsupportedInheritedBlankStyles + count);
                    if (inertTail && count > 0)
                        unmaterializedBlankTailRows = (int)Math.Min(int.MaxValue, (long)unmaterializedBlankTailRows + count);
                    if (uniformDefaultRowHeight.HasValue && count > 0)
                        rowLayouts = (int)Math.Min(int.MaxValue, (long)rowLayouts + count);
                    if (SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount) > effective.MaxRows) truncated = true;
                    continue;
                }
                long rowEnd = SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount);
                long lastRowExclusive = Math.Min(Math.Min(rowEnd, effective.MaxRows), paddingStart);
                if (rowEnd > effective.MaxRows) truncated = true;
                bool emptyLayoutRun = (hiddenRowRun || rowHeight.HasValue) &&
                    cellRuns.Where((cellRun, index) => !(ignorableTail && index == cellRuns.Count - 1))
                        .All(cellRun => cellRun.IsCovered || !IsSignificant(cellRun));
                if (emptyLayoutRun) {
                    long layoutEnd = Math.Min(lastRowExclusive,
                        SaturatingAdd(rowRun.StartRow,
                            effective.MaxRowLayoutRows - materializedRowLayouts));
                    if (layoutEnd < lastRowExclusive) { lastRowExclusive = layoutEnd; truncated = true; }
                }
                bool inheritedUnserializedTail = HasInheritedStyleOnUnserializedTail(rowRun, cellRuns,
                    visibleBlankColumnStyles, hasDefaultCellStyle, effective.MaxColumns, AffectsBlankCell);
                // A repeated row reuses the same cell and column definitions for every logical row.
                bool[]? inheritedBlankStyles = null;
                if (lastRowExclusive - rowRun.StartRow > 1 &&
                    unsupportedInheritedBlankStyles < int.MaxValue) {
                    inheritedBlankStyles = new bool[cellRuns.Count];
                    for (int cellIndex = 0; cellIndex < cellRuns.Count; cellIndex++) {
                        OdsCellRun blankRun = cellRuns[cellIndex];
                        if (!blankRun.IsCovered && !IsSignificant(blankRun) &&
                            blankRun.StartColumn < effective.MaxColumns)
                            inheritedBlankStyles[cellIndex] = HasInheritedStyleOnBlankRun(rowRun, blankRun,
                                visibleBlankColumnStyles, hasDefaultCellStyle, AffectsBlankCell);
                    }
                }
                var cellLengths = new long?[cellRuns.Count];
                // Repeated cells show the same formatted text.
                var cellTexts = new Dictionary<(int Run, string? Style), List<ExcelRichTextRun>?>();
                // The text budget only shrinks, so a run whose copy didn't fit once is never visited again.
                List<int> activeRuns = Enumerable.Range(0, cellRuns.Count).ToList();
                var rejectedRuns = new HashSet<int>();
                bool layoutOnly = false;
                for (long row = rowRun.StartRow; row < lastRowExclusive; row++) {
                    int excelRow = checked((int)row + 1);
                    bool needsIndividualLayout = hiddenRowRun || rowHeight.HasValue && !uniformDefaultRowHeight.HasValue;
                    bool canMaterializeLayout = !needsIndividualLayout ||
                        materializedRowLayouts < effective.MaxRowLayoutRows;
                    if (needsIndividualLayout && canMaterializeLayout) materializedRowLayouts++;
                    else if (needsIndividualLayout) truncated = true;
                    if (hiddenRowRun && canMaterializeLayout) { sheet.RowHidden(excelRow, true); rowLayouts++; }
                    if (rowHeight.HasValue && !uniformDefaultRowHeight.HasValue && canMaterializeLayout) {
                        if (TryGetPoints(rowHeight, out double points)) sheet.RowHeight(excelRow, OfficeIMO.OfficeLength.Points(points));
                        else unsupportedMeasurements++;
                        rowLayouts++;
                    } else if (rowHeight.HasValue && uniformDefaultRowHeight.HasValue) {
                        rowLayouts++;
                    }
                    if (layoutOnly) continue;

                    long expandedBeforeRow = expandedCells;
                    int blankStylesBeforeRow = unsupportedInheritedBlankStyles;
                    int blankTailsBeforeRow = unmaterializedBlankTailRows;
                    foreach (int cellIndex in activeRuns) {
                        OdsCellRun cellRun = cellRuns[cellIndex];
                        long cellColumnEnd = SaturatingAdd(cellRun.StartColumn, cellRun.RepeatCount);
                        long lastColumnExclusive = Math.Min(cellColumnEnd, effective.MaxColumns);
                        if (cellColumnEnd > effective.MaxColumns) truncated = true;
                        if (cellRun.IsCovered) continue;
                        if (inertTail && cellIndex == cellRuns.Count - 1) {
                            long retainedEnd = Math.Min(lastColumnExclusive, retainedTailColumns);
                            if (retainedEnd < lastColumnExclusive && unmaterializedBlankTailRows < int.MaxValue)
                                unmaterializedBlankTailRows++;
                            lastColumnExclusive = retainedEnd;
                        }
                        if (cellRun.StartColumn >= lastColumnExclusive) continue;
                        bool formatsRow = paintedTail != null && cellIndex == cellRuns.Count - 1 && firstRowFormatColumn < lastColumnExclusive;
                        if (formatsRow) lastColumnExclusive = firstRowFormatColumn + 1;
                        bool paintsDefault = !IsSignificant(cellRun) && row < defaultPaintArea.Rows && cellRun.StartColumn < paintedColumns;
                        if (paintsDefault) {
                            lastColumnExclusive = Math.Min(lastColumnExclusive, paintedColumns);
                        } else if (!IsSignificant(cellRun)) {
                            if (unsupportedInheritedBlankStyles < int.MaxValue &&
                                (inheritedBlankStyles?[cellIndex] ?? HasInheritedStyleOnBlankRun(rowRun, cellRun,
                                    visibleBlankColumnStyles, hasDefaultCellStyle, AffectsBlankCell)))
                                unsupportedInheritedBlankStyles++;
                            continue;
                        }
                        bool onlyLook = IsBlankCellRun(cellRun);
                        bool continuesSourceCell = cellIndex > 0 && cellRun.SharesSourceCell(cellRuns[cellIndex - 1]);
                        for (long column = cellRun.StartColumn; column < lastColumnExclusive; column++) {
                            if (paintsDefault && !PaintsDefault(OdsSheet.GetDefaultCellStyleName(rowRun, column, columnRuns))) continue;
                            if (onlyLook ? RoomForLooks() <= 0L : expandedCells >= cellBudget) { truncated = true; break; }
                            bool isCopy = row > rowRun.StartRow || column > cellRun.StartColumn || continuesSourceCell;
                            if (isCopy) {
                                long length = cellLengths[cellIndex] ??= (continuesSourceCell ? cellLengths[cellIndex - 1] : null)
                                    ?? GetRepeatedLength(cellRun);
                                if (length > maxRepeatedCharacters - repeatedCharacters) {
                                    truncated = true;
                                    rejectedRuns.Add(cellIndex);
                                    break;
                                }
                                repeatedCharacters += length;
                            }
                            expandedCells++;
                            if (!onlyLook) valuesAhead--;
                            OdsCellRun styledCellRun = cellRun.StyleName == null
                                ? cellRun.WithInheritedStyle(OdsSheet.GetDefaultCellStyleName(rowRun, column, columnRuns))
                                : cellRun;
                            int excelColumn = checked((int)column + 1);
                            ExcelCell converted = sheet.Cell(excelRow, excelColumn);
                            ExcelValueProjectionStatus valueStatus = SetExcelValue(converted, cellRun);
                            if (valueStatus == ExcelValueProjectionStatus.Invalid) invalidValues++;
                            else if (valueStatus == ExcelValueProjectionStatus.Approximated) approximatedValues++;
                            else if (valueStatus == ExcelValueProjectionStatus.TimeZoneNormalized) normalizedDateTimeOffsets++;
                            if (!string.IsNullOrWhiteSpace(cellRun.Formula)) {
                                var translation = SpreadsheetAddressConverter.OpenFormulaToExcel(cellRun.Formula!);
                                if (translation.IsSuccessful) {
                                    converted.Formula(ExcelDocument.ReplaceSheetNameReferences(namedRangePlan.RewriteFormula(translation.Formula), sheetNameMap));
                                    formulas++;
                                } else {
                                    formulaTranslationFailures++;
                                }
                            }
                            if (!string.IsNullOrWhiteSpace(cellRun.HyperlinkHref)) {
                                string href = cellRun.HyperlinkHref!;
                                bool convertedHyperlink = false;
                                if (OdfUriReference.TryDecodeFragment(href, out string fragment)) {
                                    string location = ExcelDocument.ReplaceSheetNameReferences(SpreadsheetAddressConverter.OpenAddressToExcel(fragment), sheetNameMap);
                                    if (location.Length == 0 && namedRangePlan.TryResolveName(fragment, out string outputName)) {
                                        location = outputName;
                                    }
                                    if (location.Length > 0) {
                                        sheet.SetInternalLink(excelRow, excelColumn, location, cellRun.Text, style: true);
                                        convertedHyperlink = true;
                                    } else {
                                        unsupportedHyperlinks++;
                                    }
                                } else if (!href.StartsWith("#", StringComparison.Ordinal) && Uri.TryCreate(href.Replace('\\', '/'), UriKind.RelativeOrAbsolute, out _)) {
                                    sheet.SetHyperlink(excelRow, excelColumn, href, cellRun.Text, style: true);
                                    convertedHyperlink = true;
                                } else {
                                    unsupportedHyperlinks++;
                                }
                                if (cellRun.Value.Kind != OdsCellValueKind.Empty) _ = SetExcelValue(converted, cellRun);
                                if (!string.IsNullOrWhiteSpace(cellRun.Formula)) {
                                    var translation = SpreadsheetAddressConverter.OpenFormulaToExcel(cellRun.Formula!);
                                    if (translation.IsSuccessful) {
                                        converted.Formula(ExcelDocument.ReplaceSheetNameReferences(namedRangePlan.RewriteFormula(translation.Formula), sheetNameMap));
                                    }
                                }
                                if (convertedHyperlink) {
                                    hyperlinks++;
                                    if (IsExternalOdfHref(href)) externalHyperlinks++;
                                }
                            }
                            OdsCellEdges? mergedEdges = null;
                            string edgeKey = string.Empty;
                            bool hasCellStyle = styledCellRun.EffectiveStyleName != null || hasPopulatedDefaultCellStyle;
                            if (effective.IncludeBasicStyles && hasCellStyle) {
                                unsupportedMeasurements += ApplyOdsStyle(converted, styledCellRun, dataStyles, textFormats,
                                    layoutStyleIndexes,
                                    out bool unsupportedDataStyleFormat, ref approximatedDataStyleFormats, ref approximatedFontFamilyLists,
                                    ref unsupportedFontFamilies, ref approximatedTextDecorations,
                                    ref unsupportedCapitalization, ref unsupportedCellLayout, textCaseCulture);
                                if (unsupportedDataStyleFormat) unsupportedDataStyleFormats++;
                                styles++;
                                if (styledCellRun.EffectiveStyleName != null)
                                    CollectOdsConditionalTarget(source, conditionalLooks, styledCellRun.EffectiveStyleName, excelRow, excelColumn,
                                        conditionalPlans, conditionalTargets, listedConditions,
                                        repeatedConditionalStyles, unrepeatedConditionalStyles);
                                edgeKey = styledCellRun.EffectiveStyleName ?? string.Empty;
                                if (!cellEdges.TryGetValue(edgeKey, out OdsCellEdges? edges)) cellEdges.Add(edgeKey, edges = ReadCellEdges(source, styledCellRun.EffectiveStyleName));
                                if (edges.Approximated) approximatedEdges++;
                                bool merged = cellRun.RowSpan > 1 || cellRun.ColumnSpan > 1;
                                if (merged) mergedEdges = edges;
                                if (!edges.IsEmpty) ApplyCellEdges(sheet, excelRow, excelColumn, edgeKey, edges, left: true, right: cellRun.ColumnSpan <= 1, top: true, bottom: cellRun.RowSpan <= 1,
                                    own: true, edgeStyleIndexes);
                            } else if (hasCellStyle) {
                                skippedStyles++;
                            }
                            if (effective.IncludeBasicStyles && cellRun.Element.HasElements) {
                                (int, string?) textKey = (cellIndex, styledCellRun.EffectiveStyleName);
                                if (!cellTexts.TryGetValue(textKey, out List<ExcelRichTextRun>? textRuns)) cellTexts.Add(textKey, textRuns = ReadCellTextRuns(source, styledCellRun));
                                if (textRuns != null) {
                                    sheet.SetRichText(excelRow, excelColumn, textRuns);
                                    // A line break in the text turned wrapping on.
                                    if (styledCellRun.WrapOption == "no-wrap") sheet.CellWrapText(excelRow, excelColumn, false);
                                    if (styledCellRun.TextCase is { } textCase and not global::OfficeIMO.Drawing.OfficeTextCase.None) converted.TransformTextCase(textCase, textCaseCulture);
                                }
                            }
                            // Blank cells were added above as ranges.
                            if (cellRun.ValidationName != null && IsSignificant(cellRun)) {
                                validations++;
                                AddValidationTarget(cellRun.ValidationName, SpreadsheetAddressConverter.ToA1(excelRow, excelColumn));
                            }
                            if (cellRun.Annotations.Count > 0) {
                                OdsAnnotation first = cellRun.Annotations[0];
                                bool preserveSingleMetadata = cellRun.Annotations.Count == 1
                                    && (!string.IsNullOrWhiteSpace(first.Name) || first.Date.HasValue);
                                string commentText = cellRun.Annotations.Count == 1 && !preserveSingleMetadata
                                    ? first.Text
                                    : OdfTextCodec.JoinBounded(cellRun.Annotations.Select(FormatAnnotationForExcel), "\n\n");
                                // Excel has no note without text, so an empty one stays with the unconverted source features.
                                if (commentText.Length > 0) {
                                    sheetComments.Add((excelRow, excelColumn, commentText,
                                        string.IsNullOrWhiteSpace(first.Creator) ? "OfficeIMO" : first.Creator!));
                                    comments += cellRun.Annotations.Count;
                                    if (!isCopy) sourceComments += cellRun.Annotations.Count;
                                }
                                if (cellRun.Annotations.Count > 1) combinedComments += cellRun.Annotations.Count;
                                else if (preserveSingleMetadata) metadataTranscriptComments++;
                            }
                            cells++;
                            pivotCells?.Add(((long)excelRow << 15) | (uint)excelColumn);

                            if (cellRun.RowSpan > 1 || cellRun.ColumnSpan > 1) {
                                long mergeLastRow = SaturatingAdd(row, cellRun.RowSpan);
                                long mergeLastColumn = SaturatingAdd(column, cellRun.ColumnSpan);
                                if (mergeLastRow <= effective.MaxRows && mergeLastColumn <= effective.MaxColumns) {
                                    string start = SpreadsheetAddressConverter.ToA1(excelRow, excelColumn);
                                    string end = SpreadsheetAddressConverter.ToA1(
                                        checked((int)mergeLastRow), checked((int)mergeLastColumn));
                                    sheet.Range(start + ":" + end).Merge();
                                    if (mergedEdges != null) {
                                        int? outlineCells = ApplyMergedEdges(sheet, excelRow, excelColumn, (int)mergeLastRow, (int)mergeLastColumn, edgeKey, mergedEdges,
                                            edgeStyleIndexes, RoomForLooks());
                                        if (outlineCells is int drawn) cellBudget -= drawn;
                                        else truncated = true;
                                    }
                                    merges++;
                                } else truncated = true;
                            }
                            if (formatsRow && column == firstRowFormatColumn) {
                                // The columns before the padding that have no cell get an empty one, within the same limit.
                                long emptyCells = column - (expandedCells - expandedBeforeRow - 1);
                                if (emptyCells <= RoomForLooks()) {
                                    expandedCells += emptyCells;
                                    sheet.MoveCellFormatToRow(excelRow, excelColumn);
                                    // The cell is gone. A row that keeps no other cell still counts as one.
                                    if (expandedCells - 1 > expandedBeforeRow) expandedCells--;
                                } else truncated = true;
                            }
                        }
                        // At the limit, reading goes on until a cell that no longer fits shows that something is left out.
                        if (truncated && expandedCells >= cellBudget) break;
                    }
                    if (unsupportedInheritedBlankStyles < int.MaxValue && inheritedUnserializedTail)
                        unsupportedInheritedBlankStyles++;
                    if (truncated && expandedCells >= cellBudget) break;
                    if (rejectedRuns.Count > 0) {
                        activeRuns.RemoveAll(rejectedRuns.Contains);
                        rejectedRuns.Clear();
                    }
                    if (expandedCells == expandedBeforeRow) {
                        // A row that adds no cell is followed only by rows that add none. They repeat its findings
                        // and carry nothing but their height and visibility.
                        long remainingRows = lastRowExclusive - row - 1;
                        unsupportedInheritedBlankStyles = (int)Math.Min(int.MaxValue, unsupportedInheritedBlankStyles +
                            remainingRows * (unsupportedInheritedBlankStyles - blankStylesBeforeRow));
                        unmaterializedBlankTailRows = (int)Math.Min(int.MaxValue, unmaterializedBlankTailRows +
                            remainingRows * (unmaterializedBlankTailRows - blankTailsBeforeRow));
                        if (!needsIndividualLayout) {
                            if (rowHeight.HasValue) rowLayouts = (int)Math.Min(int.MaxValue, rowLayouts + remainingRows);
                            break;
                        }
                        layoutOnly = true;
                        long layoutEnd = SaturatingAdd(row + 1, effective.MaxRowLayoutRows - materializedRowLayouts);
                        if (layoutEnd < lastRowExclusive) { lastRowExclusive = layoutEnd; truncated = true; }
                    }
                }
                if (truncated && expandedCells >= cellBudget) break;
            }

            sheet.AddImportedComments(sheetComments, default);
            ConvertOdsTextOutsideCells(source, odsSheet, sheet, effective, ref shapeTexts, ref headerFooters, ref longHeaderFooters, ref omittedTexts, headerFields, ref truncated);
            ConvertOdsPictures(source, odsSheet, sheet, effective, ref pictures, ref omittedPictures, ref truncated);
            unsupportedPageSettings += ApplyOdsPageLayout(source, odsSheet, sheet, ref pageLayouts);
            ApplyOdsPageFlow(source, odsSheet, sheet, effective, ref printTitles, ref pageBreaks, ref omittedPageBreaks);
            ApplyOdsPrintRanges(odsSheet, sheet, effective, ref printRanges, ref unsupportedPrintRanges);

            foreach (KeyValuePair<string, List<string>> entry in validationTargets) {
                string references = string.Join(" ", entry.Value.Distinct(StringComparer.Ordinal));
                if (!sourceValidations.TryGetValue(entry.Key, out OdsValidation? validation)
                    || !TryApplyOdsValidation(sheet, odsSheet.Name, references, validation,
                        formula => ExcelDocument.ReplaceSheetNameReferences(namedRangePlan.RewriteFormula(formula), sheetNameMap))) {
                    unsupportedValidationAssignments += entry.Value.Count;
                    continue;
                }
                ApplyOdsValidationMessages(sheet, entry.Value[0].Split(':')[0], validation);
                if (validation.ParsedCondition?.ValueKind == OdsValidationValueKind.List
                    && validation.DisplayList == OdsValidationDisplayList.SortAscending) sortedValidationLists++;
                convertedValidations++;
            }
            conditionalTargetLimitFailures += ApplyOdsConditionalStyles(sheet, conditionalPlans, conditionalTargets, convertedConditionalStyles,
                precedingRules: listedConditions.Rules.Count, ref conditionalReferencesLeft);
            AddConditionalRules(sheet, listedConditions.Rules);
            sheetConditions += listedConditions.Converted;
            unsupportedSheetConditions += listedConditions.Unsupported;
            // Blank cells are not copied, so nothing is known yet about a style that only they have.
            if (listedConditions.Rules.Count > 0 && listedConditions.Unsupported == 0)
                blankConditionalStyles.UnionWith(odsSheet.Element.Descendants().Attributes().Where(static attribute => attribute.Name == OdfNamespaces.Table + "style-name" &&
                    attribute.Parent!.Name.LocalName is "table-cell" or "covered-table-cell" || attribute.Name == OdfNamespaces.Table + "default-cell-style-name").Select(static attribute => attribute.Value));
        }

        if (target.Sheets.Count == 0) activeTarget = target.AddSheet("Sheet1");
        else if (activeTarget == null) {
            activeTarget = firstTarget!;
            activeTarget.Hidden(false);
            forcedVisibleWorksheets++;
        }
        if (activeTarget != null) target.ActiveSheet(activeTarget);

        expandedCells += effective.MaxCells - cellBudget;
        int convertedCharts = ConvertOdsCharts(source, chartTargets, effective, ref expandedCells, ref truncated, out int changedStockMarks);
        var omittedPivots = new Dictionary<string, int>(StringComparer.Ordinal);
        int convertedPivots = ConvertOdsDataPilots(source, chartTargets, effective, pivotConvertedCells, omittedPivots);

        foreach (NamedRangeConversionEntry named in namedRangePlan.Entries) {
            target.SetNamedRange(named.OutputName, named.Address, save: false,
                validationMode: ExcelDefinedNameValidationMode.Strict);
        }
        int namedRanges = namedRangePlan.Entries.Count;

        AddConverted(report, "worksheets", worksheetCount);
        AddConverted(report, "cells", cells);
        AddConverted(report, "row-layout", rowLayouts);
        AddUnsupported(report, "row-groups", unsupportedRowGroups,
            "ODS row-group structure was flattened; collapsed groups became hidden Excel rows.");
        AddUnsupported(report, "column-groups", unsupportedColumnGroups,
            "ODS column-group structure was flattened; collapsed groups became hidden Excel columns.");
        AddUnsupported(report, "filtered-visibility", filteredRows + filteredColumns,
            "Filtered ODS rows and columns became hidden Excel rows and columns without their filter rules.");
        if (columnLayouts > 0) report.Add("column-layout", OdfConversionMappingStatus.Approximated, columnLayouts,
            "Physical ODF column widths are converted to approximate Excel character widths.");
        AddConverted(report, "merges", merges);
        AddConverted(report, "hyperlinks", hyperlinks);
        AddUnsupported(report, "hyperlinks", unsupportedHyperlinks,
            "Internal hyperlink fragments that are neither cell addresses nor transferred named ranges were omitted.");
        AddConverted(report, "comments", comments - combinedComments - metadataTranscriptComments);
        if (combinedComments > 0) report.Add("comments", OdfConversionMappingStatus.Approximated, combinedComments,
            "Multiple annotations on one ODS cell were combined into one Excel legacy comment.");
        if (metadataTranscriptComments > 0) report.Add("comments", OdfConversionMappingStatus.Approximated,
            metadataTranscriptComments,
            "ODS annotation timestamps and stable names were retained in the Excel legacy comment transcript because legacy comments have no equivalent metadata fields.");
        AddConverted(report, "named-ranges", namedRanges);
        if (namedRangePlan.RenamedCount > 0) report.Add("named-range-names",
            OdfConversionMappingStatus.Approximated, namedRangePlan.RenamedCount,
            "ODF names that are not legal Excel defined names were sanitized, and formulas and internal hyperlinks were rewritten to the emitted names.");
        if (formulas > 0) report.Add("formulas", OdfConversionMappingStatus.Approximated, formulas,
            "OpenFormula syntax is parsed and translated to Excel A1 syntax; cached ODS values remain independently represented.");
        if (formulaTranslationFailures > 0) report.Add("formulas", OdfConversionMappingStatus.Skipped, formulaTranslationFailures,
            "Formula syntax without a safe Excel A1 representation was omitted; the cached cell value was retained.");
        if (styles > 0) report.Add("cell-styles", OdfConversionMappingStatus.Approximated, styles,
            "Fonts, fills, borders, alignment and number formats of cells are mapped to the nearest Excel ones.");
        if (approximatedEdges > 0) report.Add("cell-borders", OdfConversionMappingStatus.Approximated, approximatedEdges,
            "Two different diagonal lines in one cell, unreadable borders and text turned by more than 90 degrees have no Excel counterpart.");
        if (sheetConditions > 0) report.Add("conditional-formatting", OdfConversionMappingStatus.Approximated, sheetConditions,
            "Conditions keep their rule and the fill and font of their style, and color scales, data bars and icon sets their thresholds and colors.");
        AddUnsupported(report, "conditional-formatting", unsupportedSheetConditions,
            "Custom icon sets and conditional formats with a formula, cells or a style that Excel cannot hold were not transferred.");
        if (approximatedFontFamilyLists > 0) report.Add("font-family-fallbacks", OdfConversionMappingStatus.Approximated,
            approximatedFontFamilyLists, "Excel cell styles retain the first ODF font family but cannot retain the authored fallback list.");
        AddUnsupported(report, "font-families", unsupportedFontFamilies,
            "Malformed ODF font-family syntax was omitted instead of being emitted as an invalid Excel typeface name.");
        if (approximatedTextDecorations > 0) report.Add("text-decorations", OdfConversionMappingStatus.Approximated,
            approximatedTextDecorations,
            "ODF underline and line-through variants without an exact Excel equivalent were mapped to the nearest native decoration.");
        AddUnsupported(report, "text-capitalization", unsupportedCapitalization,
            "ODF small caps cannot be represented by an Excel native cell style and were omitted.");
        if (skippedStyles > 0) report.Add("cell-styles", OdfConversionMappingStatus.Skipped, skippedStyles,
            "Cell styles were omitted because IncludeBasicStyles is disabled.");
        if (renamedSheets > 0) report.Add("worksheet-names", OdfConversionMappingStatus.Approximated, renamedSheets,
            "Worksheet names that are not valid in XLSX were sanitized; formulas and named-range text may still use the source names.");
        if (forcedVisibleWorksheets > 0) report.Add("worksheet-visibility", OdfConversionMappingStatus.Approximated,
            forcedVisibleWorksheets, "The first worksheet was made visible because XLSX requires at least one visible worksheet.");
        AddConverted(report, "validations", convertedValidations);
        if (convertedCharts > 0) report.Add("charts", OdfConversionMappingStatus.Approximated, convertedCharts,
            "Column, bar, line, area, pie, doughnut, radar, scatter, stock and bubble charts keep their categories, numbers, empty cells, title, approximate placement, series kinds, second value axis, depth, and point fills, hatches and outlines. Combined three-dimensional charts become flat. Other styling, axis settings, viewing angles, legends and live source links are not transferred.");
        if (changedStockMarks > 0) report.Add("chart-stock-marks", OdfConversionMappingStatus.Approximated, changedStockMarks,
            "Excel shows opening and closing values together only as bars, so the ticks of these ODF stock charts became bars.");
        if (convertedPivots > 0) report.Add("pivot-tables", OdfConversionMappingStatus.Approximated, convertedPivots,
            "Data pilots become Excel pivot tables with their fields, values, page filters, hidden items, and number and date groups. ODF subtotal, sort, layout, and filter-button presentation settings are not transferred.");
        foreach (KeyValuePair<string, int> omission in omittedPivots) AddUnsupported(report, "pivot-tables", omission.Value, omission.Key);
        int convertedConditionalMapCount = convertedConditionalStyles.Sum(styleName => conditionalPlans[styleName]!.Count);
        if (convertedConditionalMapCount > 0) report.Add("source-conditional-style-maps",
            OdfConversionMappingStatus.Approximated, convertedConditionalMapCount,
            "Ordered numeric cell-content comparisons and literal numeric between/not-between conditions, each with direct fill or supported font styling, are mapped to Excel differential styles with stop-if-true priority. Other applied-style properties and ODF evaluation details are not transferred.");
        AddUnsupported(report, "conditional-formatting-cell-limits", conditionalTargetLimitFailures,
            "The cells of a conditional style on one sheet need more references than MaxCells allows and got no Excel conditional-formatting rule.");
        if (unsupportedValidationAssignments > 0) report.Add("validations", OdfConversionMappingStatus.Unsupported,
            unsupportedValidationAssignments,
            "Only explicit lists, scalar whole-number, decimal, text-length, constant-date, and whole-second time conditions, and bounded local-cell custom formulas have an exact Excel mapping.");
        AddUnsupported(report, "validation-display-lists", sortedValidationLists,
            "Excel preserves the authored validation-list order but cannot request ODF's ascending display order.");
        AddUnsupported(report, "invalid-values", invalidValues, "Invalid typed lexemes were transferred as display text.");
        if (approximatedValues > 0) report.Add("approximated-values", OdfConversionMappingStatus.Approximated, approximatedValues,
            "Whole numbers with more digits than Excel can hold were rounded, and numbered errors that Excel does not have became #VALUE!.");
        AddUnsupported(report, "date-time-offsets", normalizedDateTimeOffsets,
            "Offset-bearing ODF date/time values were normalized to their UTC instant before Excel serial storage; Excel cannot retain the authored offset.");
        AddUnsupported(report, "relative-measurements", unsupportedMeasurements,
            "Relative or unsupported ODF row, column, or text measurements could not be projected to fixed Excel sizes and were omitted.");
        AddUnsupported(report, "cell-layout", unsupportedCellLayout,
            "ODF cell alignment or wrapping outside the mapped subset was not transferred to Excel.");
        AddUnsupported(report, "blank-cell-styles", unsupportedInheritedBlankStyles,
            "Blank ODF cells styled only through row, column, or family defaults were not materialized in Excel.");
        if (shapeTexts > 0) report.Add("shapes", OdfConversionMappingStatus.Approximated, shapeTexts,
            "ODS shapes with text became Excel text boxes of the same size, fill, outline and text formatting; their form was not transferred.");
        AddConverted(report, "images", pictures);
        AddUnsupported(report, "images", omittedPictures, "Linked, turned and grouped pictures, and those in a format Excel cannot hold, were not transferred.");
        if (headerFooters > 0) report.Add("headers-footers", OdfConversionMappingStatus.Approximated, headerFooters,
            "ODS headers and footers keep their text and their page, date, time, sheet and file name fields; the title and file names without their extension became plain text, and text formatting was not transferred.");
        AddUnsupported(report, "headers-footers", longHeaderFooters,
            "ODS headers or footers longer than the 255 characters Excel accepts were omitted.");
        AddUnsupported(report, "text-outside-cells", omittedTexts,
            "Form field captions and values, alternative text, and lists or tables inside ODS cells have no place in the XLSX conversion and were omitted.");
        AddConverted(report, "page-layouts", pageLayouts);
        AddUnsupported(report, "page-layouts", unsupportedPageSettings,
            "ODS paper sizes that Excel does not list, and scaling outside 10 to 400 percent or to a total number of pages, were not transferred.");
        AddConverted(report, "print-titles", printTitles);
        AddConverted(report, "page-breaks", pageBreaks);
        AddUnsupported(report, "page-breaks-beyond-limit", omittedPageBreaks, "Excel keeps no more than 1026 manual page breaks in each direction of a sheet.");
        AddConverted(report, "print-ranges", printRanges);
        AddUnsupported(report, "print-ranges", unsupportedPrintRanges,
            "ODF print ranges that reference another sheet, are not cell ranges, or fall outside the configured row and column limits were not applied to the Excel print area.");
        AddUnsupported(report, "blank-cell-tail-styles", unmaterializedBlankTailRows,
            "Blank cells that pad a row to the sheet edge with a style that paints no fill, border, diagonal or shadow were not materialized in Excel; their text formatting would apply only to text typed later.");
        AddUnsupported(report, "blank-row-tail-styles", paintedBlankTailRows,
            "Fills and borders of the blank rows that run from the last used row to the end of the sheet were not written to Excel.");
        AddUnsupported(report, "cell-format-details", unsupportedDataStyleFormats,
            $"ODF data styles with components Excel does not have, or that exceed Excel's {OdsDataStyle.MaxExcelNumberFormatCodeLength}-character custom number-format limit, were omitted.");
        if (approximatedDataStyleFormats > 0) report.Add("cell-format-details", OdfConversionMappingStatus.Approximated, approximatedDataStyleFormats,
            "Percentages without a percent sign got one, because Excel shows the bare fraction otherwise. Whole numbers show the decimals that a format always has, where ODF puts a blank. Names of months and days in a language Excel has no number for follow the language of the reader.");
        if (truncated) report.Add("expansion-limits", OdfConversionMappingStatus.Skipped, 1,
            "Content outside the configured row, column, or expanded-cell limits was not materialized.");
        AddUnmappedOdfFindings(source.InspectFeatures(), report, formulas, convertedValidations,
            externalHyperlinks, sourceComments, namedRanges, convertedConditionalMapCount + repeatedConditionalStyles.Union(blankConditionalStyles)
                .Where(name => !unrepeatedConditionalStyles.Contains(name) && !convertedConditionalStyles.Contains(name))
                .Sum(name => source.Styles.Find(OdfStyleFamily.TableCell, name)?.ConditionalMaps.Count ?? 0), convertedCharts,
            source.DataPilotTables.Count, headerFields.Count);
        // Files whose sheets are all left out print anyway.
        if (sourceLayout.UnprintedSheets.Count == source.Sheets.Count) sourceLayout.UnprintedSheets.Clear();
        AddUnsupported(report, "sheet-printing", sourceLayout.UnprintedSheets.Count,
            "Excel has no setting that keeps a sheet out of printing, so these sheets print from the workbook.");
        target = Normalize(target);
        target.SourceFilePath = source.FilePath ?? ReadStoredFileName(source);
        target.SourceLayout = sourceLayout;
        return new OdfConversionResult<ExcelDocument>(target, report).ApplyPolicy(effective.LossPolicy);
    }

    private const int MaxRepeatedCharactersPerCell = 64;
    private const int CommentShapeCharacters = 1024;

    /// <summary>The characters one more copy of a repeated cell adds. A note counts its worksheet drawing shape as well.</summary>
    private static long GetRepeatedLength(OdsCellRun cell) {
        long length = Math.Max(cell.Text.Length, cell.Value.LexicalValue.Length) +
            (long)(cell.Formula?.Length ?? 0) + (cell.HyperlinkHref?.Length ?? 0);
        foreach (OdsAnnotation annotation in cell.Annotations)
            length += CommentShapeCharacters + FormatAnnotationForExcel(annotation).Length + (annotation.Creator?.Length ?? 0);
        return length;
    }

    private const long MaximumDefaultPaintedCells = 250_000L;

    private static bool IsSignificant(OdsCellRun cell) => cell.Value.Kind != OdsCellValueKind.Empty ||
        cell.Formula != null || cell.StyleName != null || cell.HyperlinkHref != null ||
        cell.Annotations.Count > 0 || cell.RowSpan > 1 || cell.ColumnSpan > 1;

    private static bool HasInheritedStyleOnBlankRun(OdsRowRun row, OdsCellRun cell,
        IReadOnlyList<(long Start, long End)> visibleColumns, bool hasDefaultCellStyle,
        Func<string?, bool> affectsBlankCell) {
        if (affectsBlankCell(row.DefaultCellStyleName) || hasDefaultCellStyle) return true;
        long cellEnd = SaturatingAdd(cell.StartColumn, cell.RepeatCount);
        return HasVisibleBlankColumnInRange(visibleColumns, cell.StartColumn, cellEnd);
    }

    private static bool HasInheritedStyleOnUnserializedTail(OdsRowRun row,
        IReadOnlyList<OdsCellRun> cells, IReadOnlyList<(long Start, long End)> visibleColumns,
        bool hasDefaultCellStyle, int maximumColumns, Func<string?, bool> affectsBlankCell) {
        long serializedEnd = cells.Count == 0 ? 0 :
            SaturatingAdd(cells[cells.Count - 1].StartColumn, cells[cells.Count - 1].RepeatCount);
        if (serializedEnd >= maximumColumns) return false;
        if (affectsBlankCell(row.DefaultCellStyleName) || hasDefaultCellStyle) return true;
        return HasVisibleBlankColumnInRange(visibleColumns, serializedEnd, maximumColumns);
    }

    private static bool HasVisibleBlankColumnInRange(IReadOnlyList<(long Start, long End)> columns,
        long start, long end) {
        int low = 0, high = columns.Count;
        while (low < high) {
            int middle = low + (high - low) / 2;
            if (columns[middle].End <= start) low = middle + 1;
            else high = middle;
        }
        return low < columns.Count && columns[low].Start < end;
    }

    private const int MinimumProducerSheetColumns = 1_024;
    // The shortest sheet the first ODF spreadsheet applications wrote.
    private const int MinimumProducerSheetRows = 32_000;

    // Sheets have 1,024 or 16,384 columns. A single cell in the last column, or a run that ends elsewhere, is not padding.
    private static bool RunsToSheetEdge(OdsCellRun run) => run.RepeatCount > 1 &&
        SaturatingAdd(run.StartColumn, run.RepeatCount) is MinimumProducerSheetColumns or >= 16_384;

    private static bool RunsToSheetEnd(OdsRowRun run) => run.RepeatCount > 1 &&
        SaturatingAdd(run.StartRow, run.RepeatCount) >= MinimumProducerSheetRows;

    private static (long Rows, long Columns) GetPrintRangeExtent(OdsSheet source, OdsExcelExportOptions options) {
        long rows = 0, columns = 0;
        foreach (string token in SplitOdfAddressList(source.PrintRanges ?? string.Empty)) {
            if (!SpreadsheetRangeReference.TryParse(token, SpreadsheetAddressDialect.OpenDocument, out SpreadsheetRangeReference? range) ||
                range == null) continue;
            foreach (SpreadsheetCellReference corner in new[] { range.Start, range.End ?? range.Start }) {
                if (!TryGetPrintCell(corner, options, out int row, out int column)) continue;
                rows = Math.Max(rows, row);
                columns = Math.Max(columns, column);
            }
        }
        return (rows, columns);
    }

    private static long GetDataPilotColumnExtent(OdsDocument source, string sheetName) {
        long extent = 0;
        foreach (OdsDataPilotTable pivot in source.DataPilotTables) {
            foreach (string? address in new[] { pivot.SourceRangeAddress, pivot.TargetRangeAddress }) {
                if (!SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument,
                        out SpreadsheetRangeReference? range) || range == null) continue;
                foreach (SpreadsheetCellReference endpoint in new[] { range.Start, range.End ?? range.Start }) {
                    if (!string.Equals(endpoint.SheetName ?? range.Start.SheetName, sheetName, StringComparison.Ordinal)) continue;
                    // A whole-row reference spans every column.
                    extent = Math.Max(extent, endpoint.Column ?? int.MaxValue);
                }
            }
        }
        return extent;
    }

    private static void ApplyOdsPrintRanges(OdsSheet source, ExcelSheet target,
        OdsExcelExportOptions options, ref int converted, ref int unsupported) {
        string? ranges = source.PrintRanges;
        if (string.IsNullOrWhiteSpace(ranges)) return;
        var areas = new List<string>();
        foreach (string token in SplitOdfAddressList(ranges!)) {
            if (SpreadsheetRangeReference.TryParse(token, SpreadsheetAddressDialect.OpenDocument,
                    out SpreadsheetRangeReference? range) && range != null &&
                (range.Start.SheetName == null || string.Equals(range.Start.SheetName, source.Name, StringComparison.Ordinal)) &&
                (range.End?.SheetName == null || string.Equals(range.End.SheetName, source.Name, StringComparison.Ordinal)) &&
                TryGetPrintCell(range.Start, options, out int startRow, out int startColumn) &&
                TryGetPrintCell(range.End ?? range.Start, options, out int endRow, out int endColumn)) {
                areas.Add(SpreadsheetAddressConverter.ToA1(Math.Min(startRow, endRow), Math.Min(startColumn, endColumn)) + ":" +
                    SpreadsheetAddressConverter.ToA1(Math.Max(startRow, endRow), Math.Max(startColumn, endColumn)));
            } else {
                unsupported++;
            }
        }
        if (areas.Count == 0) return;
        target.PageSetup.PrintArea = string.Join(",", areas);
        converted += areas.Count;
    }

    private static bool TryGetPrintCell(SpreadsheetCellReference cell, OdsExcelExportOptions options,
        out int row, out int column) {
        row = column = 0;
        if (!cell.IsCell || cell.Row!.Value > options.MaxRows || cell.Column!.Value > options.MaxColumns) return false;
        row = (int)cell.Row.Value;
        column = cell.Column.Value;
        return true;
    }

    // ODF address lists separate entries with spaces; quoted sheet names may contain spaces.
    private static IEnumerable<string> SplitOdfAddressList(string value) {
        var current = new System.Text.StringBuilder();
        bool quoted = false;
        foreach (char character in value) {
            if (character == '\'') quoted = !quoted;
            if (!quoted && char.IsWhiteSpace(character)) {
                if (current.Length > 0) yield return current.ToString();
                current.Clear();
                continue;
            }
            current.Append(character);
        }
        if (current.Length > 0) yield return current.ToString();
    }

    /// <summary>The cells within the row and column limits that hold more than a look.</summary>
    private static long CountValueCells(OdsSheet sheet, OdsExcelExportOptions options) {
        long count = 0L;
        foreach (OdsRowRun row in sheet.GetRowRuns()) {
            long rows = Math.Min(row.RepeatCount, options.MaxRows - row.StartRow);
            if (rows <= 0L) break;
            long columns = 0L;
            foreach (OdsCellRun cell in row.CellRuns) {
                if (cell.StartColumn >= options.MaxColumns) break;
                if (!cell.IsCovered && !IsBlankCellRun(cell)) columns += Math.Min(cell.RepeatCount, options.MaxColumns - cell.StartColumn);
            }
            count = SaturatingAdd(count, columns * rows);
        }
        return count;
    }

    private static bool IsBlankCellRun(OdsCellRun run) => !run.IsCovered &&
        run.Value.Kind == OdsCellValueKind.Empty && run.Formula == null &&
        run.HyperlinkHref == null && run.Annotations.Count == 0 && run.RowSpan <= 1 && run.ColumnSpan <= 1;

    private static bool HasConditionalStyle(OdsDocument source, string? styleName) =>
        source.Styles.FindInPart(OdfStyleFamily.TableCell, styleName!, "content.xml") is { } style &&
        source.Styles.Resolve(style).Any(candidate => candidate.Element.Elements(OdfNamespaces.Style + "map").Any());

    private static bool PaintsBlankCell(OdsDocument source, string? styleName, IDictionary<string, bool> cache) {
        if (string.IsNullOrWhiteSpace(styleName)) return false;
        if (cache.TryGetValue(styleName!, out bool paints)) return paints;
        OdfStyle? style = source.Styles.FindInPart(OdfStyleFamily.TableCell, styleName!, "content.xml");
        paints = style == null || PaintsBlankCell(source.Styles.Resolve(style)
            .Concat(source.Styles.FindDefault(OdfStyleFamily.TableCell) is { } familyDefault
                ? new[] { familyDefault } : Array.Empty<OdfStyle>()));
        cache[styleName!] = paints;
        return paints;
    }

    // The most specific style that declares a property wins, down to the table-cell family default.
    private static bool PaintsBlankCell(IEnumerable<OdfStyle> chain) {
        var effective = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (OdfStyle candidate in chain) {
            // Conditional maps can paint once a value is typed, and the converter maps them per cell.
            if (candidate.Element.Elements(OdfNamespaces.Style + "map").Any()) return true;
            XElement? properties = candidate.Element.Element(OdfNamespaces.Style + "table-cell-properties");
            if (properties == null) continue;
            if (properties.HasElements) return true;
            foreach (XAttribute attribute in properties.Attributes()) {
                if (!effective.ContainsKey(attribute.Name.LocalName)) effective.Add(attribute.Name.LocalName, attribute.Value.Trim());
            }
        }
        return effective.Any(property => property.Key == "background-color"
            ? !string.Equals(property.Value, "transparent", StringComparison.OrdinalIgnoreCase)
            : (property.Key.StartsWith("border", StringComparison.Ordinal) || property.Key.StartsWith("diagonal", StringComparison.Ordinal) ||
               property.Key == "shadow") &&
              property.Value.Length > 0 && !string.Equals(property.Value, "none", StringComparison.OrdinalIgnoreCase));
    }

    private static bool HasVisibleBlankCellStyle(OdsDocument source, string? styleName,
        IDictionary<string, bool> cache) {
        if (string.IsNullOrWhiteSpace(styleName)) return false;
        if (cache.TryGetValue(styleName!, out bool visible)) return visible;
        OdfStyle? style = source.Styles.FindInPart(OdfStyleFamily.TableCell, styleName!, "content.xml");
        visible = style != null && source.Styles.Resolve(style).Any(candidate => {
            XElement? properties = candidate.Element.Element(OdfNamespaces.Style + "table-cell-properties");
            return properties != null && (properties.HasAttributes || properties.HasElements);
        });
        cache[styleName!] = visible;
        return visible;
    }

    private static bool TryGetPoints(OfficeLength? length, out double points) {
        points = length?.ToPoints() ?? 0D;
        return length.HasValue;
    }

    private static double? TryGetUniformRowHeight(IReadOnlyList<OdsRowRun> runs) {
        if (runs.Count == 0 || runs[0].StartRow != 0
            || SaturatingAdd(runs[runs.Count - 1].StartRow, runs[runs.Count - 1].RepeatCount) != 1_048_576) return null;
        double? height = null;
        foreach (OdsRowRun run in runs) {
            if (run.Hidden || !run.Height.HasValue || !TryGetPoints(run.Height, out double points)
                || points <= 0 || points > 409 ||
                (height.HasValue && Math.Abs(height.Value - points) > 0.0001D)) return null;
            height = points;
        }
        return height;
    }

    private static double? TryGetUniformColumnWidth(IReadOnlyList<OdsColumnRun> runs, double columnDigitWidth) {
        if (runs.Count == 0 || runs[0].StartColumn != 0
            || SaturatingAdd(runs[runs.Count - 1].StartColumn, runs[runs.Count - 1].RepeatCount) != 16_384) return null;
        double? width = null;
        foreach (OdsColumnRun run in runs) {
            if (run.Hidden || !run.Width.HasValue || !TryGetPoints(run.Width, out double points)) return null;
            double converted = PointsToExcelWidth(points, columnDigitWidth);
            if (converted <= 0 || converted > 255 ||
                (width.HasValue && Math.Abs(width.Value - converted) > 0.0001D)) return null;
            width = converted;
        }
        return width;
    }

    private static double? TryGetDominantColumnWidth(IReadOnlyList<OdsColumnRun> runs, double columnDigitWidth) {
        if (runs.Count < 2 || runs[0].StartColumn != 0) return null;
        OdsColumnRun tail = runs[runs.Count - 1];
        if (tail.RepeatCount < 4096 || SaturatingAdd(tail.StartColumn, tail.RepeatCount) != 16_384
            || tail.Hidden || !tail.Width.HasValue || !TryGetPoints(tail.Width, out double tailPoints)) return null;
        double width = PointsToExcelWidth(tailPoints, columnDigitWidth);
        if (width <= 0 || width > 255) return null;
        foreach (OdsColumnRun run in runs) {
            if (run.Hidden || !run.Width.HasValue || !TryGetPoints(run.Width, out double points)) return null;
            double converted = PointsToExcelWidth(points, columnDigitWidth);
            if (converted <= 0 || converted > 255) return null;
        }
        return width;
    }

    private static string FormatAnnotationForExcel(OdsAnnotation annotation) {
        var header = new List<string>();
        if (!string.IsNullOrWhiteSpace(annotation.Creator)) header.Add(annotation.Creator!);
        if (annotation.Date.HasValue) header.Add(annotation.Date.Value.ToString("u", CultureInfo.InvariantCulture));
        if (!string.IsNullOrWhiteSpace(annotation.Name)) header.Add("Id: " + annotation.Name);
        return header.Count == 0 ? annotation.Text : "[" + string.Join(" — ", header) + "]\n" + annotation.Text;
    }

    private static string FormatThreadedCommentTranscript(
        IReadOnlyList<ExcelThreadedCommentInfo> comments,
        bool includeMetadataForSingleRoot = false) {
        if (!includeMetadataForSingleRoot && comments.Count == 1
            && string.IsNullOrWhiteSpace(comments[0].ParentId) && !comments[0].Done) {
            return comments[0].Text;
        }
        var builder = new StringBuilder();
        for (int index = 0; index < comments.Count; index++) {
            ExcelThreadedCommentInfo comment = comments[index];
            if (index > 0) builder.Append("\n\n");
            builder.Append(string.IsNullOrWhiteSpace(comment.ParentId) ? "Comment" : "Reply");
            if (!string.IsNullOrWhiteSpace(comment.Author)) builder.Append(" by ").Append(comment.Author);
            if (comment.Created.HasValue) builder.Append(" — ").Append(comment.Created.Value.ToUniversalTime().ToString("u", CultureInfo.InvariantCulture));
            if (comment.Done) builder.Append(" — resolved");
            if (!string.IsNullOrWhiteSpace(comment.Id)) builder.Append("\nId: ").Append(comment.Id);
            if (!string.IsNullOrWhiteSpace(comment.ParentId)) builder.Append("\nParent: ").Append(comment.ParentId);
            builder.Append('\n').Append(comment.Text);
        }
        return builder.ToString();
    }

    private static string ValueText(object? value) => OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, CultureInfo.InvariantCulture) ?? string.Empty;
    // A stored Excel width includes the padding of the cell, so it is the width of the column in digits of the default font.
    private static double ExcelWidthToPoints(double width, double digitWidth) => Math.Max(0D, width * digitWidth * 72D / 96D);
    private static double PointsToExcelWidth(double points, double digitWidth) => Math.Max(0D, Math.Min(255D, points * 96D / 72D / digitWidth));

    private static long SaturatingAdd(long left, long right) => right > long.MaxValue - left ? long.MaxValue : left + right;

    private static bool IsExternalOdfHref(string href) =>
        !string.IsNullOrWhiteSpace(href) && !href.StartsWith("#", StringComparison.Ordinal)
        && (href.StartsWith("//", StringComparison.Ordinal) || Uri.TryCreate(href, UriKind.Absolute, out _));

    private static ExcelDocument Normalize(ExcelDocument document) {
        using var stream = new MemoryStream();
        document.Save(stream);
        document.Dispose();
        using var detachedInput = new MemoryStream(stream.ToArray(), writable: false);
        return ExcelDocument.Load(detachedInput);
    }
}
