using OfficeIMO.Excel.IWork;
using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

/// <summary>Projects Apple Numbers sources into editable OfficeIMO Excel workbooks.</summary>
public static partial class ExcelIWorkConverter {
    private static NumbersToExcelResult ProjectNumbers(IWorkSourceDocument source,
        IWorkConversionOptions? options = null, bool renderSourcePadding = false) {
        CancellationToken cancellationToken = source.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        IWorkConversionOptions settings = (options ?? new IWorkConversionOptions()).Clone();
        IWorkConversionMode mode = settings.Mode;
        IWorkPreviewAsset? preview = mode == IWorkConversionMode.VisualOnly
            ? source.PreferredRasterPreview
            : null;
        if (mode == IWorkConversionMode.VisualOnly && preview == null) {
            throw new NotSupportedException("The Numbers source has no embedded raster preview.");
        }

        IWorkNumbersProjection projection = source.ReadNumbers();
        string? destinationLimitation = mode == IWorkConversionMode.VisualOnly
            ? null
            : FindExcelProjectionLimitation(projection, settings.NormalizeWorksheetNames,
                settings.AllowPartialEditableReconstruction, cancellationToken);
        bool hasEditableContent = projection.HasEditableContent
            || settings.AllowPartialEditableReconstruction && projection.HasRecoverableContent;
        bool editable = mode != IWorkConversionMode.VisualOnly && hasEditableContent
            && destinationLimitation == null;
        IReadOnlyList<IWorkDiagnostic> destinationDiagnostics = !hasEditableContent
                || destinationLimitation == null
            ? Array.Empty<IWorkDiagnostic>()
            : new[] { new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
                "IWORK_NUMBERS_EXCEL_DESTINATION_UNSUPPORTED", destinationLimitation) };
        if (editable
            && projection.Sheets.SelectMany(sheet => sheet.Tables)
            .Any(table => table.Cells.Any(cell => HasUnsupportedRichText(table, cell)))) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
                    "IWORK_NUMBERS_EXCEL_RICH_TEXT_PARTIAL",
                    "Mixed formula-result styles, incomplete rich-text formatting, paragraph layout, list markers, mixed run links, highlights, character tracking, or transparent colors cannot be represented in XLSX; uniform formula-result fonts and alignment are retained as whole-cell formatting. Source paragraphs and runs remain available on the iWork projection.")
            }).ToArray();
        }
        if (editable) destinationDiagnostics = destinationDiagnostics.Concat(
            WorkbookLayoutDiagnostics(projection, renderSourcePadding)).ToArray();
        if (editable && projection.Sheets.SelectMany(sheet => sheet.Tables).SelectMany(TableParagraphStyles)
            .Any(HasUnsupportedTableTextStyle)) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_TABLE_TEXT_STYLE_PARTIAL",
                    "XLSX retains supported table fonts and horizontal alignment; paragraph indents, spacing, pagination, highlights, character tracking and color transparency remain on the iWork projection.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission)
            }).ToArray();
        }
        long approximatedErrorCount = editable
            ? projection.Sheets.SelectMany(sheet => sheet.Tables).SelectMany(table => table.Cells)
                .LongCount(cell => (cell.Kind == IWorkCellKind.Error
                    || cell.Kind == IWorkCellKind.Formula && cell.ValueKind == IWorkCellKind.Error)
                    && !IsNativeExcelError(ErrorText(cell)))
            : 0;
        if (approximatedErrorCount > 0) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_ERROR_VALUE_APPROXIMATED",
                    approximatedErrorCount + " source error value(s) have no known native XLSX error mapping. Their visible source error text and complete formula expressions were retained; this does not preserve native error-value semantics.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation)
            }).ToArray();
        }
        if (editable && projection.Sheets.SelectMany(sheet => sheet.Tables).SelectMany(table => table.Cells)
            .Any(cell => cell.NumberFormat is { DecimalPlaces: null, Kind: not (IWorkNumberFormatKind.Fraction or IWorkNumberFormatKind.Duration or IWorkNumberFormatKind.DateTime or IWorkNumberFormatKind.Text) })) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_AUTOMATIC_DECIMALS_APPROXIMATED",
                    "Numbers automatic decimal formats use up to fifteen optional fractional places in XLSX; scientific formats apply them to the mantissa. Significant-digit selection, rounding and exponent presentation can differ; numeric values and formula caches are unchanged.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation)
            }).ToArray();
        }
        if (editable) destinationDiagnostics = destinationDiagnostics.Concat(ChartDiagnostics(projection)).ToArray();
        if (editable) destinationDiagnostics = destinationDiagnostics.Concat(CurrencyFormatDiagnostics(projection)).ToArray();
        if (editable) destinationDiagnostics = destinationDiagnostics.Concat(FractionFormatDiagnostics(projection)).ToArray();
        if (editable) destinationDiagnostics = destinationDiagnostics.Concat(DurationFormatDiagnostics(projection)).ToArray();
        if (editable) destinationDiagnostics = destinationDiagnostics.Concat(DateTimeFormatDiagnostics(projection)).ToArray();
        if (editable && source.LegacyXml != null && projection.Sheets.SelectMany(sheet => sheet.Tables)
            .Any(table => table.RowHeights.Count > 0 || table.ColumnWidths.Count > 0)) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_GRID_DISPLAY_APPROXIMATED",
                    "Recovered row heights and column widths are retained on the source projection. XLSX width units depend on font and display metrics, and native Excel quantizes dimensions; physical sizes can differ from source points.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation)
            }).ToArray();
        }
        if (editable && projection.Sheets.SelectMany(sheet => sheet.Tables)
            .Any(table => table.ResolveMergedBorders(cancellationToken).Any(merge => !merge.IsUniform))) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_MERGED_TABLE_BORDERS_APPROXIMATED",
                    "Merged XLSX cells use the first recovered segment of each outer edge; varying native perimeter segments remain on the source projection.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation)
            }).ToArray();
        }
        if (editable && projection.Sheets.SelectMany(sheet => sheet.Tables).SelectMany(table => TableBorderWidths(table, cancellationToken))
            .Any(width => width is not (0.5d or 1d or 2d or 3d))) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_BORDER_WIDTH_APPROXIMATED",
                    "Native border widths outside the portable 0.5, 1, 2 and 3 point profile use the nearest XLSX hair, thin, medium or thick style; colors and explicit invisible edges are retained.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation)
            }).ToArray();
        }
        if (editable && settings.FindUnacceptedDestinationOmission(destinationDiagnostics) is { } omission) {
            destinationLimitation = omission;
            editable = false;
        }
        if (editable && settings.AllowPartialEditableReconstruction &&
            (!projection.HasEditableContent || projection.Diagnostics.Any(diagnostic =>
                diagnostic.Severity != IWorkDiagnosticSeverity.Information)
                || destinationDiagnostics.Any(diagnostic => diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission))) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
                    "IWORK_PARTIAL_EDITABLE_RECONSTRUCTION",
                    "Recovered editable content was retained under the explicit partial-reconstruction policy; source and destination diagnostics describe incomplete details.")
            }).ToArray();
        }
        if (!editable && mode == IWorkConversionMode.EditableOnly) {
            throw new InvalidDataException(destinationLimitation
                ?? projection.Diagnostics.FirstOrDefault(diagnostic =>
                    diagnostic.Code is "IWORK_TABLE_FORMULA_PARTIAL" or "IWORK_NUMBERS_CHART_UNSUPPORTED")?.Message
                ?? "The Numbers source has no supported editable content.");
        }

        preview ??= editable ? null : source.PreferredRasterPreview;
        if (!editable && preview == null) {
            throw new NotSupportedException("The Numbers source has no supported editable content or embedded raster preview.");
        }

        if (!editable) settings.ValidateVisualPreview(preview);

        var worksheetMappings = new List<NumbersWorksheetMapping>();
        ExcelSheetNameValidationMode nameMode = settings.NormalizeWorksheetNames
            ? ExcelSheetNameValidationMode.Sanitize : ExcelSheetNameValidationMode.Strict;
        ExcelDocument document = ExcelDocument.Create();
        try {
            Dictionary<IWorkTable, ExcelSheet>? preparedTables = null;
            Dictionary<IWorkTableCell, string>? preparedFormulas = null;
            if (editable) {
                preparedTables = CreateTableWorksheets(document, projection, worksheetMappings, nameMode, cancellationToken);
                preparedFormulas = BindExcelFormulas(projection, preparedTables, settings.AllowPartialEditableReconstruction,
                    cancellationToken, out string? formulaLimitation, out int omittedExpressions, out long boundedBodyFormulaCount);
                if (formulaLimitation != null && !settings.AllowPartialEditableReconstruction) {
                    if (mode == IWorkConversionMode.EditableOnly) throw new NotSupportedException(formulaLimitation);
                    preview = source.PreferredRasterPreview;
                    if (preview == null) throw new NotSupportedException(formulaLimitation + " The source has no raster preview.");
                    settings.ValidateVisualPreview(preview);
                    destinationDiagnostics = new[] { new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
                        "IWORK_NUMBERS_EXCEL_DESTINATION_UNSUPPORTED", formulaLimitation) };
                    document.Dispose(); document = ExcelDocument.Create(); worksheetMappings.Clear(); editable = false;
                } else {
                    if (omittedExpressions > 0) {
                        destinationDiagnostics = destinationDiagnostics.Concat(new[] { new IWorkDiagnostic(
                            IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_EXCEL_FORMULA_OMITTED",
                            omittedExpressions + " formula expression(s) could not be bound within XLSX limits. Supported cached values remain as constants.",
                            lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission) }).ToArray();
                    }
                    if (boundedBodyFormulaCount > 0) {
                        destinationDiagnostics = destinationDiagnostics.Concat(new[] { new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
                            "IWORK_NUMBERS_TABLE_BODY_RANGE_APPROXIMATED",
                            boundedBodyFormulaCount + " formula(s) use explicit ranges over the current Numbers table body, excluding header columns or header/footer rows. Native named-axis labels and automatic table expansion are not preserved.",
                            lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation) }).ToArray();
                    }
                }
            }
            if (editable) {
                // All worksheets share one workbook stylesheet; keep its lookup and save scope
                // across the entire projection instead of repeating work for each source table.
                using IDisposable? styleBatch = preparedTables!.Count > 0
                    ? preparedTables.Values.First().BeginStyleBatch() : null;
                for (int sheetIndex = 0; sheetIndex < projection.Sheets.Count; sheetIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    IWorkNumbersSheet sourceSheet = projection.Sheets[sheetIndex];
                    for (int tableIndex = 0; tableIndex < sourceSheet.Tables.Count; tableIndex++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        IWorkTable table = sourceSheet.Tables[tableIndex];
                        ExcelSheet sheet = preparedTables![table];
                        ApplyTableStyles(sheet, table, cancellationToken);
                        sheet.AddThreadedComments(RootComments(table, cancellationToken));
                        foreach (IWorkTableCell cell in table.Cells) {
                            cancellationToken.ThrowIfCancellationRequested();
                            string? formula = preparedFormulas!.TryGetValue(cell, out string? boundFormula) ? boundFormula : null;
                            IWorkParagraphStyle? defaultStyle = table.GetParagraphStyle(cell.Row, cell.Column);
                            bool isDuration = cell.Kind == IWorkCellKind.Duration
                                || cell.Kind == IWorkCellKind.Formula
                                    && cell.ValueKind == IWorkCellKind.Duration;
                            object? value = cell.Kind switch {
                                IWorkCellKind.Formula when cell.ValueKind == IWorkCellKind.Duration
                                    && cell.Value is double formulaSeconds => formulaSeconds / 86_400d,
                                IWorkCellKind.Formula when cell.Value != null => cell.Value,
                                IWorkCellKind.Formula => cell.DisplayText,
                                IWorkCellKind.Duration when cell.Value is double seconds => seconds / 86_400d,
                                _ => cell.Value
                            };
                            ExcelCell targetCell = sheet.Cell(cell.Row, cell.Column);
                            // Reconstructed worksheets start unfilled; explicit no-fill keeps that state.
                            if (cell.Fill?.Color is { } fillColor) targetCell.SetFillColor(OfficeColor.FromRgba(fillColor.Red, fillColor.Green, fillColor.Blue, fillColor.Alpha));
                            bool formulaWritten = false;
                            bool hasErrorValue = cell.Kind == IWorkCellKind.Error
                                || cell.Kind == IWorkCellKind.Formula
                                    && cell.ValueKind == IWorkCellKind.Error;
                            if (hasErrorValue) {
                                string errorText = ErrorText(cell);
                                if (IsNativeExcelError(errorText)) {
                                    sheet.Cell(cell.Row, cell.Column).SetError(errorText);
                                } else if (cell.Kind == IWorkCellKind.Formula
                                    && formula != null
                                    && !string.IsNullOrEmpty(formula)) {
                                    sheet.CellFormulaWithTextCache(cell.Row, cell.Column,
                                        formula!, errorText);
                                    formulaWritten = true;
                                } else {
                                    targetCell.SetValue(errorText);
                                }
                            } else if (cell.Kind == IWorkCellKind.Formula
                                && cell.ValueKind == IWorkCellKind.Text
                                && value is string cachedText
                                && cell.CachedValueIsComplete
                                && formula != null
                                && !string.IsNullOrEmpty(formula)) {
                                sheet.CellFormulaWithTextCache(cell.Row, cell.Column,
                                    formula!, cachedText);
                                formulaWritten = true;
                            } else if (cell.Kind != IWorkCellKind.Empty
                                && (cell.Kind != IWorkCellKind.Formula
                                    || cell.Value != null && cell.CachedValueIsComplete)) {
                                // SetValue(null) writes empty text; source empty cells must retain blank semantics.
                                targetCell.SetValue(value);
                            }
                            if (cell.Kind != IWorkCellKind.Formula
                                && cell.RichText is { Paragraphs.Count: > 0 } richText) {
                                string? hyperlink = UniformCellHyperlink(richText);
                                if (hyperlink != null) {
                                    sheet.SetHyperlink(cell.Row, cell.Column, hyperlink,
                                        display: null, style: false);
                                }
                                targetCell.SetRichText(ToExcelRichTextRuns(richText, false, cancellationToken, defaultStyle?.TextStyle));
                            }
                            if (cell.Kind == IWorkCellKind.Formula && formula != null
                                && !string.IsNullOrEmpty(formula) && !formulaWritten) {
                                targetCell.SetFormula(formula!);
                            }
                            if (cell.Kind == IWorkCellKind.Formula && cell.RichText is { } formulaText) {
                                ApplyUniformFormulaTextStyle(sheet, targetCell, formulaText,
                                    false, defaultStyle);
                            }
                            if (cell.VerticalAlignment is { } vertical) sheet.Cell(cell.Row, cell.Column).SetVerticalAlignment(vertical switch {
                                IWorkCellVerticalAlignment.Top => ExcelVerticalAlignment.Top,
                                IWorkCellVerticalAlignment.Middle => ExcelVerticalAlignment.Center,
                                _ => ExcelVerticalAlignment.Bottom
                            });
                            if (isDuration && cell.Value is double) targetCell.SetNumberFormat(ExcelNumberFormats.Get(ExcelNumberPreset.DurationHours));
                            if (cell.NumberFormat is { } numberFormat)
                                sheet.Cell(cell.Row, cell.Column).SetNumberFormat(numberFormat.ToSpreadsheetFormatCode());
                        }
                        foreach (var merge in table.ResolveMergedBorders(cancellationToken)) {
                            var anchor = sheet.Cell(merge.Range.FirstRow, merge.Range.FirstColumn);
                            // An absent perimeter edge must clear any physical interior edge already applied to this anchor.
                            anchor.SetBorder(ExcelCellBorders.All, ExcelBorderStyle.None);
                            ApplyTableBorders(anchor, merge.Borders);
                        }
                        foreach (IWorkTableMergeRange merge in table.MergedRanges) {
                            cancellationToken.ThrowIfCancellationRequested();
                            sheet.Range(CellReference(merge.FirstRow, merge.FirstColumn)
                                + ":" + CellReference(merge.LastRow, merge.LastColumn)).Merge();
                        }
                        if (table.DefaultRowHeight is > 0) {
                            sheet.SetDefaultRowHeightExact(table.DefaultRowHeight.Value);
                        }
                        if (table.DefaultColumnWidth is > 0) {
                            double width = PointsToExcelColumnWidth(table.DefaultColumnWidth.Value);
                            sheet.SetDefaultColumnWidthExact(width);
                        }
                        sheet.SetImportedRowLayout(table.RowHeights, table.HiddenRows, cancellationToken);
                        foreach (var column in table.ColumnWidths) {
                            cancellationToken.ThrowIfCancellationRequested();
                            sheet.SetColumnWidth(column.Key, OfficeIMO.Excel.ExcelColumnWidth.Characters(PointsToExcelColumnWidth(column.Value)));
                        }
                        foreach (int column in table.HiddenColumns) {
                            cancellationToken.ThrowIfCancellationRequested();
                            sheet.SetColumnHidden(column, true);
                        }
                    }
                }
                AddLinkedNumbersCharts(projection, preparedTables!, cancellationToken);
            } else {
                ExcelSheet sheet = document.AddSheet("Preview");
                IWorkPreviewAsset visualPreview = preview!;
                (int width, int height) = PreviewSize(visualPreview);
                sheet.AddImage(1, 1, visualPreview.GetBytes(), new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = visualPreview.MediaType,
                    Width = OfficeIMO.OfficeLength.Pixels(width),
                    Height = OfficeIMO.OfficeLength.Pixels(height),
                    Name = "Numbers visual fallback",
                    Description = "Visual fallback from the source Numbers package"
                });
            }

            destinationDiagnostics = destinationDiagnostics.Concat(worksheetMappings
                .Where(mapping => mapping.WasRenamed)
                .Select(mapping => new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
                    "IWORK_NUMBERS_WORKSHEET_RENAMED",
                    $"Source sheet {mapping.SourceSheetIndex}, table {mapping.SourceTableIndex?.ToString() ?? "text"}: worksheet '{mapping.RequestedName}' was written as '{mapping.DestinationName}'.")))
                .ToArray();
            IWorkProjectionKind kind = editable
                ? IWorkProjectionKind.EditableReconstruction
                : IWorkProjectionKind.VisualFallback;
            cancellationToken.ThrowIfCancellationRequested();
            return new NumbersToExcelResult(document, source, projection,
                projection.CreateConversionReport(kind, preview, destinationDiagnostics,
                    settings.AllowPartialEditableReconstruction), worksheetMappings);
        } catch {
            document.Dispose();
            throw;
        }
    }

    private static string ErrorText(IWorkTableCell cell) => cell.Kind == IWorkCellKind.Formula
            ? cell.CachedDisplayText
            : cell.DisplayText;

    private static bool IsNativeExcelError(string value) => value is
            "#NULL!" or "#DIV/0!" or "#VALUE!" or "#REF!" or "#NAME?"
                or "#NUM!" or "#N/A" or "#GETTING_DATA";

    private static string? FindExcelProjectionLimitation(IWorkNumbersProjection projection,
        bool normalizeWorksheetNames, bool allowPartialEditableReconstruction, CancellationToken cancellationToken) {
        long styledCellCount = 0;
        var commentAuthors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var destinationSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (IWorkNumbersSheet sheet in projection.Sheets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!FitsTextBoxesInWorksheet(sheet.TextBoxes.Count)) {
                return $"Numbers sheet '{sheet.Name}' contains more text boxes than the XLSX row limit of 1,048,576.";
            }
            if (sheet.TextBoxes.Count > 0 || sheet.Tables.Count == 0) {
                if (!normalizeWorksheetNames && !TryAddExactSheetName(sheet.Name, destinationSheetNames)) {
                    return $"Numbers sheet '{sheet.Name}' cannot be preserved as an exact XLSX worksheet name.";
                }
            }
            if (sheet.TextBoxes.Any(text => text.Length > 32_767)) {
                return $"Numbers sheet '{sheet.Name}' contains text longer than the XLSX cell limit of 32,767 characters.";
            }
            for (int tableIndex = 0; tableIndex < sheet.Tables.Count; tableIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                IWorkTable table = sheet.Tables[tableIndex];
                string tableSheetName = sheet.Tables.Count == 1 && sheet.TextBoxes.Count == 0
                    ? sheet.Name
                    : sheet.Name + " - "
                        + (table.Name.Length > 0 ? table.Name : $"Table {tableIndex + 1}");
                if (!normalizeWorksheetNames && !TryAddExactSheetName(tableSheetName, destinationSheetNames)) {
                    return $"Numbers table '{table.Name}' cannot be preserved as an exact unique XLSX worksheet name.";
                }
                if (table.RowCount == 0 || table.ColumnCount == 0) {
                    return $"Numbers table '{table.Name}' has no rows or columns and cannot be represented by the XLSX owner.";
                }
                if (table.RowCount > 1_048_576 || table.ColumnCount > 16_384) {
                    return $"Numbers table '{table.Name}' exceeds the XLSX worksheet dimensions.";
                }
                if (HasTableDefaultStyles(table)) {
                    long area = (long)table.RowCount * table.ColumnCount;
                    if (area > 100_000 || styledCellCount > 1_000_000 - area)
                        return "Numbers table style defaults exceed the bounded XLSX styled-cell budget.";
                    styledCellCount += area;
                    if (TableParagraphStyles(table).Any(style => style.TextStyle.FontSizePoints is double size
                        && (!IsFinite(size) || size < 1d || size > 409d)))
                        return $"Numbers table '{table.Name}' contains a font size outside the XLSX-supported range of 1 to 409 points.";
                    if (TableParagraphStyles(table).Any(style => style.TextStyle.FontName is { Length: > 255 }))
                        return $"Numbers table '{table.Name}' contains a font name longer than the bounded XLSX conversion limit of 255 characters.";
                }
                if (table.HasPopulatedCoveredMergeCells()) {
                    return $"Numbers table '{table.Name}' contains content in a covered merged cell that the XLSX owner cannot preserve.";
                }
                if (!allowPartialEditableReconstruction && table.ResolveMergedBorders(cancellationToken).Any(merge => !merge.IsUniform))
                    return $"Numbers table '{table.Name}' has varying borders along a merged perimeter that requires explicit partial reconstruction.";
                if (table.DefaultRowHeight is double rowHeight
                    && (!IsFinite(rowHeight) || rowHeight > 409d
                        || rowHeight <= 0d)) {
                    return $"Numbers table '{table.Name}' has a default row height outside the XLSX-supported range.";
                }
                if (table.DefaultColumnWidth is double columnWidth) {
                    double destinationWidth = PointsToExcelColumnWidth(columnWidth);
                    if (!IsFinite(columnWidth) || !IsFinite(destinationWidth)
                        || destinationWidth > 255d
                        || Math.Round(destinationWidth, 2) <= 0d) {
                        return $"Numbers table '{table.Name}' has a default column width outside the XLSX-supported range.";
                    }
                }
                if (table.RowHeights.Values.Any(height => !IsFinite(height) || height <= 0d || height > 409d)
                    || table.ColumnWidths.Values.Any(width => !IsFinite(width)
                        || !IsFinite(PointsToExcelColumnWidth(width))
                        || PointsToExcelColumnWidth(width) > 255d
                        || Math.Round(PointsToExcelColumnWidth(width), 2) <= 0d)) {
                    return $"Numbers table '{table.Name}' has individual row or column sizing outside the XLSX-supported range.";
                }
                foreach (IWorkTableCell cell in table.Cells) {
                    if (cell.Comment is { } comment && (string.IsNullOrWhiteSpace(comment.Text)
                        || string.IsNullOrWhiteSpace(comment.Author) || comment.Author != comment.Author.Trim()))
                        return $"Numbers table '{table.Name}' contains a comment outside the XLSX text or author contract.";
                    if (cell.Comment is { } authorComment) {
                        if (commentAuthors.TryGetValue(authorComment.Author, out string? existingAuthor)
                            && existingAuthor != authorComment.Author)
                            return "Numbers comment author names differ only by case and cannot be preserved by the XLSX person owner.";
                        commentAuthors[authorComment.Author] = authorComment.Author;
                    }
                    if (cell.RichText != null
                        && RichTextStyles(cell.RichText)
                            .Any(style => style.FontSizePoints is double size
                                && (!IsFinite(size) || size < 1d || size > 409d))) {
                        return $"Numbers table '{table.Name}' contains a rich-text font size outside the XLSX-supported range of 1 to 409 points.";
                    }
                    if (cell.RichText != null
                        && RichTextStyles(cell.RichText)
                            .Any(style => style.FontName is { Length: > 255 })) {
                        return $"Numbers table '{table.Name}' contains a rich-text font name longer than the bounded XLSX conversion limit of 255 characters.";
                    }
                    string? text = cell.Kind == IWorkCellKind.Error
                        ? cell.DisplayText
                        : cell.Value as string ?? (cell.Kind == IWorkCellKind.Formula ? cell.DisplayText : null);
                    if (text?.Length > 32_767) {
                        return $"Numbers table '{table.Name}' contains text longer than the XLSX cell limit of 32,767 characters.";
                    }
                    if ((cell.Kind == IWorkCellKind.DateTime
                            || cell.Kind == IWorkCellKind.Formula && cell.ValueKind == IWorkCellKind.DateTime)
                        && cell.Value is DateTime date
                        && !CanPreserveExcelDate(date)) {
                        return $"Numbers table '{table.Name}' contains a date outside the XLSX-supported range or precision.";
                    }
                }
            }
        }
        return null;
    }

    internal static bool FitsTextBoxesInWorksheet(int textBoxCount) =>
        textBoxCount >= 0 && textBoxCount <= 1_048_576;

    private static bool CanPreserveExcelDate(DateTime value) {
        if (value < DateTime.FromOADate(2d)) return false;
        try {
            double serial = ExcelDateSystemConverter.ToSerial(value, ExcelDateSystem.NineteenHundred);
            DateTime reconstructed = ExcelDateSystemConverter.FromSerial(serial, ExcelDateSystem.NineteenHundred);
            return reconstructed.Ticks == value.Ticks;
        } catch (ArgumentException) {
            return false;
        }
    }

    private static bool TryAddExactSheetName(string name, HashSet<string> existing) {
        if (string.IsNullOrEmpty(name) || name.Length > 31
            || !string.Equals(name, name.Trim().Trim('\'', ' '), StringComparison.Ordinal)
            || name.IndexOfAny(new[] { ':', '\\', '/', '?', '*', '[', ']' }) >= 0) {
            return false;
        }
        return existing.Add(name);
    }

    private static double PointsToExcelColumnWidth(double points) {
        double pixels = points * 96d / 72d;
        return pixels <= 12d ? pixels / 12d : (pixels - 5d) / 7d;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static (int Width, int Height) PreviewSize(IWorkPreviewAsset preview) {
        double width = preview.PixelWidth.GetValueOrDefault(800);
        double height = preview.PixelHeight.GetValueOrDefault(1040);
        double scale = Math.Min(1d, Math.Min(1600d / width, 1600d / height));
        return (Math.Max(1, (int)Math.Round(width * scale, MidpointRounding.AwayFromZero)),
            Math.Max(1, (int)Math.Round(height * scale, MidpointRounding.AwayFromZero)));
    }

    private static string CellReference(int row, int column) {
        string letters = string.Empty;
        int value = column;
        while (value > 0) {
            int remainder = (value - 1) % 26;
            letters = (char)('A' + remainder) + letters;
            value = (value - remainder - 1) / 26;
        }
        return letters + row.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }
}
