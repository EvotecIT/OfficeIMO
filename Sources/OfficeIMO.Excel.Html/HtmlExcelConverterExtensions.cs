using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

/// <summary>
/// Extension methods for importing semantic OfficeIMO Excel HTML.
/// </summary>
public static partial class HtmlExcelConverterExtensions {
    private const int ExcelCellTextCharacterLimit = 32_767;
    private const int ExcelFormulaCharacterLimit = 8_192;

    internal static HtmlToExcelResult ConvertToExcelWithEvidence(this HtmlConversionDocument document, HtmlExcelExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        const HtmlCssMediaContext mediaContext = HtmlCssMediaContext.Screen;
        IHtmlDocument adapterDocument = document.CreateNativeDocumentForConversion(mediaContext);
        HtmlExcelExportOptions resolved = HtmlExcelExportOptions.CreateEffective(options);
        var budget = new HtmlImportBudget(resolved.Limits);
        bool targetSemantic = resolved.Mode != HtmlImportMode.Generic
            && (resolved.Mode == HtmlImportMode.Semantic
                || OfficeHtmlSemanticEnvelope.Inspect(adapterDocument, "excel").IsPresent
                || adapterDocument.QuerySelector("section.officeimo-sheet") != null);
        HtmlEditableLayoutProjection? editableLayout = resolved.ImportEditableLayoutRegions && !targetSemantic
            && HtmlEditableLayoutProjector.MayContainEditableLayoutRegions(document, HtmlEditableLayoutRegionKinds.All)
            ? HtmlEditableLayoutProjector.ProjectPreservingMixedInlineContent(
                document, renderOptions: new HtmlRenderOptions { ImageNormalizationBudget = budget },
                mediaContext: mediaContext, preserveNestedImagePlacement: false,
                preserveMixedInlineEdgeSequences: false)
            : null;
        HtmlSemanticDocument semanticDocument = editableLayout == null
            ? document.CreateSemanticDocumentForConversion(mediaContext)
            : HtmlEditableLayoutProjector.BuildRemainingSemanticDocument(editableLayout, mediaContext, document.Limits);
        IEnumerable<HtmlDiagnostic> diagnostics = editableLayout == null
            ? document.Diagnostics
            : document.Diagnostics.Concat(editableLayout.Diagnostics);
        return ImportDocument(adapterDocument, semanticDocument, document.Trust, resolved, budget, diagnostics, editableLayout,
            document.HyperlinkUrlPolicy, document.BaseUri ?? document.FallbackBaseUri);
    }

    private static HtmlToExcelResult ImportDocument(
        IHtmlDocument document,
        HtmlSemanticDocument semanticDocument,
        HtmlInputTrust trust,
        HtmlExcelExportOptions options,
        HtmlImportBudget budget,
        IEnumerable<HtmlDiagnostic>? initialDiagnostics = null,
        HtmlEditableLayoutProjection? editableLayout = null,
        HtmlUrlPolicy? hyperlinkPolicy = null,
        Uri? baseUri = null) {
        ExcelDocument workbook = ExcelDocument.Create();
        var result = new HtmlToExcelResult(workbook);
        if (initialDiagnostics != null) {
            foreach (HtmlDiagnostic diagnostic in initialDiagnostics) result.AddImportDiagnostic(diagnostic);
        }
        OfficeHtmlSemanticEnvelopeInfo envelope = OfficeHtmlSemanticEnvelope.Inspect(document, "excel");
        IReadOnlyList<IElement> sheetSections = OfficeHtmlSemanticEnvelope
            .SelectOwnedContainers(document, envelope, "section.officeimo-sheet");
        bool useSemantic = options.Mode != HtmlImportMode.Generic
            && (options.Mode == HtmlImportMode.Semantic || envelope.IsPresent || sheetSections.Count > 0);
        if (useSemantic && !envelope.IsSupported) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticSchemaUnsupported,
                "The semantic HTML envelope does not use a supported Excel source and schema version.",
                OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Failure,
                detail: "source=" + envelope.ActualSource + "; version=" + envelope.SchemaVersion);
            workbook.AddSheet("Imported");
            return result;
        }
        if (useSemantic && !envelope.CanRestoreTargetSpecific(trust)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticRestorationTrustRequired,
                "Target-specific Excel restoration was not applied because the v2 envelope requires caller-trusted input.",
                OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Approximation,
                detail: "restoration=" + envelope.RestorationMode);
            options.ImportTypedCellValues = false;
            ImportGenericDocument(semanticDocument, workbook, result, options, budget, editableLayout);
            return result;
        }

        if (!useSemantic) {
            ImportGenericDocument(semanticDocument, workbook, result, options, budget, editableLayout);
            return result;
        }

        if (envelope.IsPresent && envelope.IsLegacy) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticSchemaLegacy,
                "Legacy Excel semantic HTML without an explicit schema version was imported using version 1 compatibility rules.",
                OfficeDiagnosticSeverity.Information);
        }

        if (sheetSections.Count == 0) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticContentMissing,
                "No semantic Excel sheet sections were found.", OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Failure);
            workbook.AddSheet("Imported");
            return result;
        }

        ApplyFormulaTrustBoundary(document, trust, options, result);

        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (IElement section in sheetSections) {
            if (!budget.TryReserveSemanticContainer(out string containerLimit)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                    "Additional semantic worksheets were omitted because the shared import limit was reached.",
                    OfficeDiagnosticSeverity.Error, OfficeConversionLossKind.Omission, detail: containerLimit);
                break;
            }

            ExcelSheet sheet = workbook.AddSheet(GetUniqueSheetName(GetSheetName(section), usedNames));
            var importedFormulaCells = new HashSet<long>();
            result.Sheets++;
            ImportTable(section, sheet, result, options, budget, importedFormulaCells);
            if (options.ImportFormulas) {
                ImportFormulas(section, sheet, result, budget, importedFormulaCells);
            }

            if (options.ImportComments) {
                ImportComments(section, sheet, result, budget);
            }

            if (options.IncludeImages || options.ImportChartInventory) {
                ImportDrawings(section, sheet, options, result, budget, hyperlinkPolicy, baseUri);
            }

            ApplySheetVisibility(section, sheet);
        }

        return result;
    }

    private static void ApplyFormulaTrustBoundary(
        IHtmlDocument document,
        HtmlInputTrust trust,
        HtmlExcelExportOptions options,
        HtmlToExcelResult result) {
        if (!options.ImportFormulas
            || trust == HtmlInputTrust.Trusted
            || options.ImportUntrustedFormulas) {
            return;
        }

        bool containsFormulaMetadata = document.QuerySelectorAll("[data-officeimo-value-kind]")
            .Any(element => string.Equals(
                element.GetAttribute("data-officeimo-value-kind"),
                "formula",
                StringComparison.OrdinalIgnoreCase))
            || document.QuerySelector("section.officeimo-formulas li[data-officeimo-cell]") != null;
        options.ImportFormulas = false;
        if (!containsFormulaMetadata) {
            return;
        }

        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticRestorationTrustRequired,
            "Excel formulas were imported as visible text because formula restoration requires caller-trusted input or an explicit AllowUntrustedFormulas opt-in.",
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Approximation);
    }

    private static ExcelDocument GetWorkbookOrThrow(HtmlToExcelResult result) {
        if (result.Succeeded) return result.Value;

        result.Value.Dispose();
        throw new HtmlConversionException(result.Report.NativeDiagnostics);
    }

    private static void ApplySheetVisibility(IElement section, ExcelSheet sheet) {
        string? visibility = section.GetAttribute("data-officeimo-visibility");
        if (string.IsNullOrWhiteSpace(visibility)) {
            return;
        }

        if (visibility!.Equals("veryHidden", StringComparison.OrdinalIgnoreCase)) {
            sheet.VeryHidden(true);
        } else if (visibility.Equals("hidden", StringComparison.OrdinalIgnoreCase)) {
            sheet.Hidden(true);
        }
    }

    private static void ImportTable(
        IElement section,
        ExcelSheet sheet,
        HtmlToExcelResult result,
        HtmlExcelExportOptions options,
        HtmlImportBudget budget,
        HashSet<long> importedFormulaCells) {
        IElement? table = section.Children.FirstOrDefault(child => IsElement(child, "table"));
        if (table == null) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticBlockMissing,
                "Sheet '" + sheet.Name + "' did not contain a direct semantic table.", lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        if (!HasDirectTableCells(table)) return;

        if (!budget.TryReserveTable(out string tableLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                "Sheet '" + sheet.Name + "' table was omitted because the shared import limit was reached.",
                lossKind: OfficeConversionLossKind.Omission, detail: tableLimit);
            return;
        }

        ReadRangeOrigin(section.GetAttribute("data-officeimo-range"), out int firstRow, out int firstColumn);
        ImportTableGrid(table, sheet, result, options, budget, firstRow, firstColumn, importedFormulaCells, useSemanticValues: true);
    }

    private static void ReadRangeOrigin(string? range, out int row, out int column) {
        row = 1;
        column = 1;
        if (string.IsNullOrWhiteSpace(range)) {
            return;
        }

        string firstReference = range!.Split(':')[0].Trim();
        if (TryParseCellReference(firstReference, out int parsedRow, out int parsedColumn)) {
            row = parsedRow;
            column = parsedColumn;
        }
    }

    private static void ImportFormulas(
        IElement section,
        ExcelSheet sheet,
        HtmlToExcelResult result,
        HtmlImportBudget budget,
        HashSet<long> importedFormulaCells) {
        foreach (IElement item in section.QuerySelectorAll("section.officeimo-formulas li[data-officeimo-cell]")) {
            string? reference = item.GetAttribute("data-officeimo-cell");
            if (!TryParseCellReference(reference, out int row, out int column)) {
                AddInvalidCellCoordinateDiagnostic(result, reference, "formula");
                continue;
            }

            long cellKey = GetImportCellKey(row, column);
            if (importedFormulaCells.Contains(cellKey)) {
                continue;
            }

            string formula = item.QuerySelector("code")?.TextContent ?? string.Empty;
            if (formula.Length == 0) {
                continue;
            }

            string annotationLimit = string.Empty;
            if (!IsWithinExcelFieldLimit(formula, budget, ExcelFormulaCharacterLimit, "ExcelFormulaCharacterLimit", out string metadataLimit)
                || !budget.TryReserveAnnotation(out annotationLimit)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded,
                    "A formula was omitted because the shared semantic metadata limit was reached.",
                    lossKind: OfficeConversionLossKind.Omission,
                    detail: metadataLimit.Length > 0 ? metadataLimit : annotationLimit);
                continue;
            }

            sheet.Cell(row, column).Formula(formula);
            importedFormulaCells.Add(cellKey);
            result.Formulas++;
        }
    }

    private static bool IsSemanticEmptyCell(IElement cell) =>
        string.Equals(cell.GetAttribute("data-officeimo-empty"), "true", StringComparison.OrdinalIgnoreCase);

    private static void ImportComments(IElement section, ExcelSheet sheet, HtmlToExcelResult result, HtmlImportBudget budget) {
        foreach (IElement item in section.QuerySelectorAll("section.officeimo-comments li[data-officeimo-cell]")) {
            string? reference = item.GetAttribute("data-officeimo-cell");
            if (!TryParseCellReference(reference, out int row, out int column)) {
                AddInvalidCellCoordinateDiagnostic(result, reference, "comment");
                continue;
            }

            string text = item.QuerySelector("p")?.TextContent?.Trim() ?? string.Empty;
            if (text.Length == 0) {
                continue;
            }

            string annotationLimit = string.Empty;
            if (!IsWithinExcelFieldLimit(text, budget, ExcelCellTextCharacterLimit, "ExcelCellTextCharacterLimit", out string metadataLimit)
                || !budget.TryReserveAnnotation(out annotationLimit)) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded,
                    "A cell comment was omitted because the shared semantic metadata limit was reached.",
                    lossKind: OfficeConversionLossKind.Omission,
                    detail: metadataLimit.Length > 0 ? metadataLimit : annotationLimit);
                continue;
            }

            sheet.AddComment(row, column, text, ReadAuthor(item));
            result.Comments++;
        }
    }

    private static void ImportDrawings(IElement section, ExcelSheet sheet, HtmlExcelExportOptions options, HtmlToExcelResult result, HtmlImportBudget budget, HtmlUrlPolicy? hyperlinkPolicy, Uri? baseUri) {
        var drawings = new List<ExcelDrawingImportItem>();
        int fallbackOrder = 0;
        if (options.IncludeImages) {
            foreach (IElement item in section.QuerySelectorAll("section.officeimo-images li")) {
                drawings.Add(new ExcelDrawingImportItem(item, ExcelDrawingImportKind.Image, ReadOptionalIntAttribute(item, "data-officeimo-layer-index"), fallbackOrder++));
            }
        }

        if (options.ImportChartInventory) {
            foreach (IElement item in section.QuerySelectorAll("section.officeimo-charts li")) {
                drawings.Add(new ExcelDrawingImportItem(item, ExcelDrawingImportKind.Chart, ReadOptionalIntAttribute(item, "data-officeimo-layer-index"), fallbackOrder++));
            }
        }

        string range = section.GetAttribute("data-officeimo-range") ?? sheet.UsedRange.Address;
        int chartIndex = 0;
        foreach (ExcelDrawingImportItem drawing in drawings.OrderBy(item => item.LayerIndex ?? item.FallbackOrder).ThenBy(item => item.FallbackOrder)) {
            if (drawing.Kind == ExcelDrawingImportKind.Image) {
                ImportImage(drawing.Element, sheet, result, budget, hyperlinkPolicy, baseUri);
            } else {
                ImportChart(drawing.Element, sheet, result, budget, range, ref chartIndex);
            }
        }
    }

    private static void ImportImage(IElement item, ExcelSheet sheet, HtmlToExcelResult result, HtmlImportBudget budget, HtmlUrlPolicy? hyperlinkPolicy, Uri? baseUri) {
        IElement? image = item.QuerySelector("img[src]");
        if (image == null || !HtmlImageDataUri.TryParse(image.GetAttribute("src"), out HtmlImageDataUri dataUri)) {
            return;
        }
        if (!TryPrepareExcelImage(dataUri, result, budget, image.GetAttribute("src"),
                out byte[] bytes, out string contentType, out HtmlImportBudgetReservation imageReservation)) return;
        using HtmlImportBudgetReservation imageReservationScope = imageReservation;

        ReadImagePlacement(item, budget, result, out int row, out int column, out OfficeLength width, out OfficeLength height, out OfficeLength offsetX, out OfficeLength offsetY);
        string name = NormalizeText(item.QuerySelector(".officeimo-feature-label")?.TextContent);
        string description = NormalizeText(item.QuerySelector("p")?.TextContent);
        if (description.Length == 0) {
            description = NormalizeText(image.GetAttribute("alt"));
        }

        // The anchor depends on the rotation, so the picture is added already turned.
        double rotation = ReadImageRotation(item, budget, result);
        ExcelImage importedImage;
        if (IsAbsoluteImageAnchor(item) && TryReadImagePosition(item, "x", out double xPixels) && TryReadImagePosition(item, "y", out double yPixels)) {
            int maxGeometry = (int)Math.Min(int.MaxValue, budget.Limits.MaxAbsoluteGeometry);
            xPixels = NormalizeEditableLayoutGeometry(xPixels, 0D, -maxGeometry, maxGeometry, budget, result, "image x position");
            yPixels = NormalizeEditableLayoutGeometry(yPixels, 0D, -maxGeometry, maxGeometry, budget, result, "image y position");
            importedImage = sheet.AddNativeAbsoluteImage(ReadImageLength(item, "x", xPixels, false, budget, result), ReadImageLength(item, "y", yPixels, false, budget, result), bytes, contentType, width, height, name: name.Length == 0 ? null : name, altText: description.Length == 0 ? null : description, rotationDegrees: rotation);
        } else if (IsAbsoluteImageAnchor(item)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentApproximated,
                "Image inventory item '" + (name.Length == 0 ? "Image" : name) + "' used an absolute anchor without semantic x/y coordinates and was restored to its fallback cell anchor.", lossKind: OfficeConversionLossKind.Approximation);
            importedImage = sheet.AddImage(row, column, bytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = contentType,
                Width = width,
                Height = height,
                OffsetX = offsetX,
                OffsetY = offsetY,
                Name = name.Length == 0 ? null : name,
                AltText = description.Length == 0 ? null : description,
                Rotation = rotation
            });
        } else if (IsTwoCellImageAnchor(item)) {
            importedImage = AddTwoCellImage(item, sheet, result, budget, bytes, contentType, row, column, width, height, offsetX, offsetY, name, description, rotation);
        } else {
            importedImage = sheet.AddImage(row, column, bytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = contentType,
                Width = width,
                Height = height,
                OffsetX = offsetX,
                OffsetY = offsetY,
                Name = name.Length == 0 ? null : name,
                AltText = description.Length == 0 ? null : description,
                Rotation = rotation
            });
        }

        ApplyImageTransforms(item, importedImage, budget, result);
        string? metadataTarget = item.GetAttribute("data-officeimo-image-hyperlink");
        if (!string.IsNullOrWhiteSpace(metadataTarget)) {
            string resolvedTarget = HtmlUrlPolicyEvaluator.ResolveUrl(metadataTarget, baseUri, hyperlinkPolicy);
            if (resolvedTarget.Length > 0) {
                ApplyImageHyperlink(importedImage, resolvedTarget, result);
            } else {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                    "A worksheet image hyperlink was omitted because its target was rejected by the URL policy.",
                    lossKind: OfficeConversionLossKind.Omission, source: metadataTarget);
            }
        }
        for (IElement? parent = image.ParentElement; parent != null; parent = parent.ParentElement) {
            if (!IsElement(parent, "a")) continue;
            ApplyImageHyperlink(importedImage, parent.GetAttribute("href"), result);
            break;
        }
        result.Images++;
        imageReservation.Commit();
    }

    private static void ApplyImageHyperlink(ExcelImage image, string? target, HtmlToExcelResult result) {
        if (string.IsNullOrWhiteSpace(target)) return;
        if (Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri)) {
            image.Hyperlink = uri;
            return;
        }
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
            "A worksheet image hyperlink was omitted because its target was not a valid URI.",
            lossKind: OfficeConversionLossKind.Omission, source: target);
    }

    private static ExcelImage AddTwoCellImage(
        IElement item,
        ExcelSheet sheet,
        HtmlToExcelResult result,
        HtmlImportBudget budget,
        byte[] bytes,
        string contentType,
        int row,
        int column,
        OfficeLength width,
        OfficeLength height,
        OfficeLength offsetX,
        OfficeLength offsetY,
        string name,
        string description,
        double rotation) {
        if (TryReadIntAttribute(item, "data-officeimo-to-row", out int toRow)
            && TryReadIntAttribute(item, "data-officeimo-to-column", out int toColumn)) {
            toRow = NormalizeImportInt(toRow, Math.Min(ExcelA1.MaxRows, row + 1), 1, ExcelA1.MaxRows, budget, result, "image ending row");
            toColumn = NormalizeImportInt(toColumn, Math.Min(ExcelA1.MaxColumns, column + 1), 1, ExcelA1.MaxColumns, budget, result, "image ending column");
            int endRow = Math.Max(row, toRow - 1);
            int endColumn = Math.Max(column, toColumn - 1);
            long anchoredCells = (long)(endRow - row + 1) * (endColumn - column + 1);
            if (anchoredCells > budget.Limits.MaxTableCells) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentApproximated,
                    "Image inventory item '" + (name.Length == 0 ? "Image" : name) + "' exceeded MaxTableCells for its two-cell anchor and was restored to its fallback cell anchor.",
                    lossKind: OfficeConversionLossKind.Approximation);
                return sheet.AddImage(row, column, bytes, new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = contentType,
                    Width = width,
                    Height = height,
                    OffsetX = offsetX,
                    OffsetY = offsetY,
                    Name = name.Length == 0 ? null : name,
                    AltText = description.Length == 0 ? null : description,
                    Rotation = rotation
                });
            }
            OfficeLength endOffsetX = ReadImageLength(item, "to-offset-x", TryReadDoubleAttribute(item, "data-officeimo-to-offset-x", out double endOffsetXPixels) ? endOffsetXPixels : 0D, false, budget, result);
            OfficeLength endOffsetY = ReadImageLength(item, "to-offset-y", TryReadDoubleAttribute(item, "data-officeimo-to-offset-y", out double endOffsetYPixels) ? endOffsetYPixels : 0D, false, budget, result);
            ExcelImage importedImage = sheet.AddImage(BuildRangeReference(row, column, endRow, endColumn), bytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = contentType,
                OffsetX = offsetX,
                OffsetY = offsetY,
                EndOffsetX = endOffsetX,
                EndOffsetY = endOffsetY,
                Name = name.Length == 0 ? null : name,
                AltText = description.Length == 0 ? null : description,
                Rotation = rotation
            });
            if (toRow <= row || toColumn <= column) {
                importedImage.SetNativeTwoCellEndingMarker(toRow, toColumn, endOffsetX, endOffsetY);
            }

            return importedImage;
        }

        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentApproximated,
            "Image inventory item '" + (name.Length == 0 ? "Image" : name) + "' used a two-cell anchor without semantic ending marker coordinates and was restored to its fallback cell anchor.", lossKind: OfficeConversionLossKind.Approximation);
        return sheet.AddImage(row, column, bytes, new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = contentType,
            Width = width,
            Height = height,
            OffsetX = offsetX,
            OffsetY = offsetY,
            Name = name.Length == 0 ? null : name,
            AltText = description.Length == 0 ? null : description,
            Rotation = rotation
        });
    }

    private static void ImportChart(IElement item, ExcelSheet sheet, HtmlToExcelResult result, HtmlImportBudget budget, string range, ref int chartIndex) {
        string title = NormalizeText(item.QuerySelector(".officeimo-feature-label")?.TextContent);
        bool hasSemanticData = TryReadChartData(item, out OfficeChartData? chartData) && chartData != null;
        bool hasUsableRange = !string.IsNullOrWhiteSpace(range) && !string.Equals(range, "A1", StringComparison.OrdinalIgnoreCase);
        if (!hasSemanticData && !hasUsableRange) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                "Chart inventory item '" + title + "' on sheet '" + sheet.Name + "' did not contain semantic chart data and no usable table range was available.", lossKind: OfficeConversionLossKind.Omission);
            return;
        }

        ReadChartDimensions(item, out int seriesCount, out int categoryCount);
        OfficeChartType type = ReadExcelChartType(item);
        bool isRadial = type == OfficeChartType.Pie || type == OfficeChartType.Doughnut;
        if (hasSemanticData && chartData!.Series.Any(series => {
                OfficeChartType effectiveType = series.ChartType ?? type;
                bool seriesIsRadial = effectiveType == OfficeChartType.Pie || effectiveType == OfficeChartType.Doughnut;
                return seriesIsRadial != isRadial;
            })) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                "Chart inventory item '" + title + "' mixed radial and non-radial series and was not imported.",
                lossKind: OfficeConversionLossKind.Omission);
            return;
        }
        OfficeChartRadialLayout radialLayout = OfficeChartRadialLayout.Default;
        if (isRadial && !OfficeHtmlChartRadialLayout.TryRead(item, out radialLayout)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ContentOmitted,
                "Chart inventory item contained invalid radial geometry and was not imported.",
                lossKind: OfficeConversionLossKind.Omission);
            return;
        }
        ReadChartPlacement(item, chartIndex, budget, result, out int row, out int column, out int width, out int height);
        OfficeLength chartWidth = ReadImageLength(item, "width",
            TryReadDoubleAttribute(item, "data-officeimo-width", out double widthPixels) ? widthPixels : width,
            true, budget, result, kind: "chart");
        OfficeLength chartHeight = ReadImageLength(item, "height",
            TryReadDoubleAttribute(item, "data-officeimo-height", out double heightPixels) ? heightPixels : height,
            true, budget, result, kind: "chart");
        if (!budget.TryReserveChartWithShape(seriesCount, categoryCount, out HtmlImportBudgetReservation reservation, out string chartLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                "Chart inventory item '" + title + "' was omitted because the shared chart limit was reached.",
                lossKind: OfficeConversionLossKind.Omission,
                detail: chartLimit);
            return;
        }

        using (reservation) {
            try {
                ExcelChart chart;
                if (hasSemanticData) {
                    chart = sheet.AddChart(type, chartData!, new OfficeIMO.Excel.ExcelChartOptions { Row = row, Column = column, Width = chartWidth, Height = chartHeight, Title = title.Length == 0 ? null : title });
                } else {
                    chart = sheet.AddChart(type, range, new OfficeIMO.Excel.ExcelChartOptions { Row = row, Column = column, Width = chartWidth, Height = chartHeight, Title = title.Length == 0 ? null : title });
                }
                if (isRadial) chart.RadialLayout(radialLayout);
                if (hasSemanticData && type == OfficeChartType.Waterfall) chart.WaterfallTotals = ReadWaterfallTotals(item, chartData!.Categories.Count);

                reservation.Commit();
                result.Charts++;
                chartIndex++;
            } catch (Exception ex) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.ArtifactCreationFailed,
                    "Chart inventory item '" + title + "' could not be restored as a native chart: " + ex.Message,
                    lossKind: OfficeConversionLossKind.Omission, detail: ex.GetType().Name);
            }
        }
    }

    private static void ReadChartDimensions(IElement item, out int series, out int categories) {
        IElement? table = item.QuerySelector("table.officeimo-chart-data");
        if (table == null) {
            series = 1;
            categories = 1;
            return;
        }

        List<IElement> rows = table.QuerySelectorAll("tr").ToList();
        series = Math.Max(1, rows.Count - 1);
        categories = rows.Count == 0
            ? 1
            : Math.Max(1, rows[0].Children.Count(child => IsElement(child, "th") || IsElement(child, "td")) - 1);
    }

    private static IReadOnlyList<IReadOnlyList<int>> ReadWaterfallTotals(IElement item, int points) =>
        item.QuerySelectorAll("table.officeimo-chart-data tr").Skip(1).Select(row => (IReadOnlyList<int>)(row.GetAttribute("data-officeimo-chart-totals") ?? string.Empty)
            .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(text => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int point) ? point : -1)
            .Where(point => point >= 0 && point < points).Distinct().ToArray()).ToArray();

    private static bool TryReadChartData(IElement item, out OfficeChartData? chartData) {
        chartData = null;
        IElement? table = item.QuerySelector("table.officeimo-chart-data");
        if (table == null) {
            return false;
        }

        List<IElement> rows = table.QuerySelectorAll("tr").ToList();
        if (rows.Count < 2) {
            return false;
        }

        List<string> categories = rows[0]
            .Children
            .Where(child => IsElement(child, "th") || IsElement(child, "td"))
            .Skip(1)
            .Select(cell => NormalizeText(cell.TextContent))
            .ToList();
        if (categories.Count == 0) {
            return false;
        }

        var series = new List<OfficeSeries>();
        foreach (IElement row in rows.Skip(1)) {
            List<IElement> cells = row.Children.Where(child => IsElement(child, "th") || IsElement(child, "td")).ToList();
            if (cells.Count < 2) {
                return false;
            }

            string name = NormalizeText(cells[0].TextContent);
            bool hasXValues = cells.Skip(1).Any(cell => cell.GetAttribute("data-officeimo-x") != null);
            if (!hasXValues && cells.Count != categories.Count + 1) {
                return false;
            }

            int pointCount = hasXValues ? cells.Count - 1 : categories.Count;
            var values = new double[pointCount];
            var xValues = new double[pointCount];
            for (int i = 0; i < pointCount; i++) {
                IElement valueCell = cells[i + 1];
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(OfficeHtmlChartValue.Read(valueCell) ?? NormalizeText(valueCell.TextContent), NumberStyles.Float, CultureInfo.InvariantCulture, out values[i])
                    || double.IsNaN(values[i])
                    || double.IsInfinity(values[i])) {
                    return false;
                }

                if (hasXValues) {
                    string? rawXValue = valueCell.GetAttribute("data-officeimo-x");
                    if (rawXValue == null
                        || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawXValue, NumberStyles.Float, CultureInfo.InvariantCulture, out xValues[i])
                        || double.IsNaN(xValues[i])
                        || double.IsInfinity(xValues[i])) {
                        return false;
                    }
                }
            }

            OfficeChartType? chartType = null;
            string? rawChartType = row.GetAttribute("data-officeimo-chart-type");
            if (!string.IsNullOrWhiteSpace(rawChartType) &&
                Enum.TryParse(rawChartType, ignoreCase: true, out OfficeChartType parsedChartType)) {
                chartType = parsedChartType;
            }

            series.Add(hasXValues
                ? new OfficeSeries(name, values) {
                    XValues = xValues,
                    ChartType = chartType,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }
                : new OfficeSeries(name, values) {
                    ChartType = chartType,
                    AxisGroup = OfficeChartAxisGroup.Primary
                });
        }

        if (series.Count == 0) {
            return false;
        }

        chartData = new OfficeChartData(categories, series);
        return true;
    }

    private static OfficeChartType ReadExcelChartType(IElement item) {
        string? chartTypeAttribute = item.GetAttribute("data-officeimo-chart-type");
        if (!string.IsNullOrWhiteSpace(chartTypeAttribute) &&
            Enum.TryParse(chartTypeAttribute, ignoreCase: true, out OfficeChartType attributeType)) {
            return attributeType;
        }

        string meta = string.Join(" ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        const string marker = "Type:";
        int index = meta.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (index >= 0) {
            string value = meta.Substring(index + marker.Length).Split(new[] { ';', ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? string.Empty;
            if (Enum.TryParse(value, ignoreCase: true, out OfficeChartType type)) {
                return type;
            }
        }

        return OfficeChartType.ColumnClustered;
    }

    private static void ReadChartPlacement(IElement item, int chartIndex, HtmlImportBudget budget, HtmlToExcelResult result, out int row, out int column, out int width, out int height) {
        row = 1 + chartIndex * 12;
        column = 6;
        width = 320;
        height = 180;
        string meta = string.Join("; ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        foreach (string part in meta.Split(';')) {
            string value = part.Trim();
            if (value.StartsWith("Cell:", StringComparison.OrdinalIgnoreCase)) {
                string[] pieces = value.Substring("Cell:".Length).Split(',');
                if (pieces.Length == 2) {
                    _ = int.TryParse(pieces[0].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out row);
                    _ = int.TryParse(pieces[1].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out column);
                }
            } else if (value.StartsWith("Size:", StringComparison.OrdinalIgnoreCase)) {
                string[] pieces = value.Substring("Size:".Length).Split('x');
                if (pieces.Length == 2) {
                    _ = int.TryParse(pieces[0].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out width);
                    _ = int.TryParse(pieces[1].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out height);
                }
            }
        }

        row = Math.Max(1, row);
        column = Math.Max(1, column);
        width = Math.Max(1, width);
        height = Math.Max(1, height);
        if (TryReadIntAttribute(item, "data-officeimo-row", out int attributeRow)) row = Math.Max(1, attributeRow);
        if (TryReadIntAttribute(item, "data-officeimo-column", out int attributeColumn)) column = Math.Max(1, attributeColumn);
        if (TryReadIntAttribute(item, "data-officeimo-width", out int attributeWidth)) width = Math.Max(1, attributeWidth);
        if (TryReadIntAttribute(item, "data-officeimo-height", out int attributeHeight)) height = Math.Max(1, attributeHeight);
        row = NormalizeImportInt(row, 1, 1, ExcelA1.MaxRows, budget, result, "chart row");
        column = NormalizeImportInt(column, 6, 1, ExcelA1.MaxColumns, budget, result, "chart column");
        int maxGeometry = (int)Math.Min(int.MaxValue, budget.Limits.MaxAbsoluteGeometry);
        width = NormalizeImportInt(width, 320, 1, maxGeometry, budget, result, "chart width");
        height = NormalizeImportInt(height, 180, 1, maxGeometry, budget, result, "chart height");
    }

    private static void ReadImagePlacement(IElement item, HtmlImportBudget budget, HtmlToExcelResult result,
        out int row, out int column, out OfficeLength width, out OfficeLength height,
        out OfficeLength offsetX, out OfficeLength offsetY) {
        row = column = 1;
        double widthPixels = 96D, heightPixels = 32D, xPixels = 0D, yPixels = 0D;
        string meta = string.Join("; ", item.QuerySelectorAll(".officeimo-feature-meta").Select(element => element.TextContent));
        foreach (string part in meta.Split(';')) {
            string value = part.Trim();
            if (value.StartsWith("Cell:", StringComparison.OrdinalIgnoreCase)) {
                string[] pieces = value.Substring("Cell:".Length).Split(',');
                if (pieces.Length == 2) {
                    _ = int.TryParse(pieces[0].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out row);
                    _ = int.TryParse(pieces[1].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out column);
                }
            } else if (value.StartsWith("Size:", StringComparison.OrdinalIgnoreCase)) {
                string[] pieces = value.Substring("Size:".Length).Split('x');
                if (pieces.Length == 2) {
                    _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(pieces[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out widthPixels);
                    _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(pieces[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out heightPixels);
                }
            } else if (value.StartsWith("Offset:", StringComparison.OrdinalIgnoreCase)) {
                string[] pieces = value.Substring("Offset:".Length).Split(',');
                if (pieces.Length == 2) {
                    _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(pieces[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out xPixels);
                    _ = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(pieces[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out yPixels);
                }
            }
        }
        if (TryReadIntAttribute(item, "data-officeimo-row", out int attributeRow)) row = attributeRow;
        if (TryReadIntAttribute(item, "data-officeimo-column", out int attributeColumn)) column = attributeColumn;
        if (TryReadDoubleAttribute(item, "data-officeimo-width", out double attributeWidth)) widthPixels = attributeWidth;
        if (TryReadDoubleAttribute(item, "data-officeimo-height", out double attributeHeight)) heightPixels = attributeHeight;
        if (TryReadDoubleAttribute(item, "data-officeimo-offset-x", out double attributeX)) xPixels = attributeX;
        if (TryReadDoubleAttribute(item, "data-officeimo-offset-y", out double attributeY)) yPixels = attributeY;
        row = NormalizeImportInt(row, 1, 1, ExcelA1.MaxRows, budget, result, "image row");
        column = NormalizeImportInt(column, 1, 1, ExcelA1.MaxColumns, budget, result, "image column");
        width = ReadImageLength(item, "width", widthPixels, true, budget, result);
        height = ReadImageLength(item, "height", heightPixels, true, budget, result);
        offsetX = ReadImageLength(item, "offset-x", xPixels, false, budget, result);
        offsetY = ReadImageLength(item, "offset-y", yPixels, false, budget, result);
    }

    private static double ReadImageRotation(IElement item, HtmlImportBudget budget, HtmlToExcelResult result) {
        if (!TryReadDoubleAttribute(item, "data-officeimo-rotation", out double rotation)) return 0D;
        if (budget.TryNormalizeRange(rotation, 0D, -budget.Limits.MaxAbsoluteGeometry, budget.Limits.MaxAbsoluteGeometry, out double normalizedRotation)) {
            return normalizedRotation;
        }
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid image rotation used the neutral fallback.", lossKind: OfficeConversionLossKind.Approximation);
        return 0D;
    }

    private static void ApplyImageTransforms(IElement item, ExcelImage image, HtmlImportBudget budget, HtmlToExcelResult result) {
        bool hasHorizontalFlip = TryReadBoolAttribute(item, "data-officeimo-flip-horizontal", out bool horizontalFlip);
        bool hasVerticalFlip = TryReadBoolAttribute(item, "data-officeimo-flip-vertical", out bool verticalFlip);
        if (hasHorizontalFlip || hasVerticalFlip) {
            image.HorizontalFlip = hasHorizontalFlip && horizontalFlip;
            image.VerticalFlip = hasVerticalFlip && verticalFlip;
        }

        double left = NormalizeCrop(item, "data-officeimo-crop-left", budget, result);
        double top = NormalizeCrop(item, "data-officeimo-crop-top", budget, result);
        double right = NormalizeCrop(item, "data-officeimo-crop-right", budget, result);
        double bottom = NormalizeCrop(item, "data-officeimo-crop-bottom", budget, result);
        NormalizeCropPair(ref left, ref right, result, "horizontal");
        NormalizeCropPair(ref top, ref bottom, result, "vertical");
        if (left > 0D || top > 0D || right > 0D || bottom > 0D) {
            image.Crop = new OfficeImageSourceCrop(left, top, right, bottom);
        }
    }

    private static void NormalizeCropPair(
        ref double first,
        ref double second,
        HtmlToExcelResult result,
        string axis) {
        if (first + second < 1D) return;
        first = 0D;
        second = 0D;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid image " + axis + " crop metadata used the zero fallback.",
            lossKind: OfficeConversionLossKind.Approximation,
            source: "image crop " + axis);
    }

    private static double NormalizeCrop(IElement item, string attributeName, HtmlImportBudget budget, HtmlToExcelResult result) {
        double value = ReadOptionalDoubleAttribute(item, attributeName) ?? 0D;
        if (budget.TryNormalizeRange(value, 0D, 0D, 1D, out double normalized)) return normalized;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid image crop metadata used the zero fallback.", lossKind: OfficeConversionLossKind.Approximation, source: attributeName);
        return 0D;
    }

    private static int NormalizeImportInt(
        int value,
        int fallback,
        int minimum,
        int maximum,
        HtmlImportBudget budget,
        HtmlToExcelResult result,
        string source) {
        if (value >= minimum && value <= maximum) return value;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "Invalid " + source + " metadata used a bounded fallback.",
            lossKind: OfficeConversionLossKind.Approximation,
            source: source,
            detail: "value=" + value.ToString(CultureInfo.InvariantCulture) + "; maximum=" + maximum.ToString(CultureInfo.InvariantCulture));
        return fallback;
    }

    private static bool IsAbsoluteImageAnchor(IElement item) =>
        string.Equals(item.GetAttribute("data-officeimo-anchor"), "absolute", StringComparison.OrdinalIgnoreCase);

    private static bool IsTwoCellImageAnchor(IElement item) =>
        string.Equals(item.GetAttribute("data-officeimo-anchor"), "twoCell", StringComparison.OrdinalIgnoreCase);

    private static int? ReadOptionalIntAttribute(IElement item, string name) =>
        TryReadIntAttribute(item, name, out int value) ? value : null;

    private static bool TryReadIntAttribute(IElement item, string name, out int value) {
        value = 0;
        string? raw = item.GetAttribute(name);
        return !string.IsNullOrWhiteSpace(raw)
            && int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
    }

    private static double? ReadOptionalDoubleAttribute(IElement item, string name) =>
        TryReadDoubleAttribute(item, name, out double value) ? value : null;

    private static bool TryReadDoubleAttribute(IElement item, string name, out double value) {
        value = 0D;
        string? raw = item.GetAttribute(name);
        return !string.IsNullOrWhiteSpace(raw)
            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
    }

    private static bool TryReadBoolAttribute(IElement item, string name, out bool value) {
        value = false;
        string? raw = item.GetAttribute(name);
        if (string.IsNullOrWhiteSpace(raw)) {
            return false;
        }

        if (raw!.Equals("1", StringComparison.Ordinal) || raw.Equals("true", StringComparison.OrdinalIgnoreCase)) {
            value = true;
            return true;
        }

        if (raw.Equals("0", StringComparison.Ordinal) || raw.Equals("false", StringComparison.OrdinalIgnoreCase)) {
            value = false;
            return true;
        }

        return false;
    }

    private static string ReadAuthor(IElement item) {
        foreach (IElement meta in item.QuerySelectorAll(".officeimo-feature-meta")) {
            string text = NormalizeText(meta.TextContent);
            if (text.StartsWith("Author:", StringComparison.OrdinalIgnoreCase)) {
                return text.Substring("Author:".Length).Trim();
            }
        }

        return "OfficeIMO";
    }

    private static bool TryParseCellReference(string? value, out int row, out int column) {
        row = 0;
        column = 0;
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        int index = 0;
        string reference = value!;
        while (index < reference.Length && char.IsLetter(reference[index])) {
            int letter = char.ToUpperInvariant(reference[index]) - 'A' + 1;
            if (letter < 1 || letter > 26 || column > (ExcelA1.MaxColumns - letter) / 26) {
                row = 0;
                column = 0;
                return false;
            }
            column = column * 26 + letter;
            index++;
        }

        for (int digitIndex = index; digitIndex < reference.Length; digitIndex++) {
            if (reference[digitIndex] < '0' || reference[digitIndex] > '9') return false;
        }

        return column > 0
            && column <= ExcelA1.MaxColumns
            && index < reference.Length
            && int.TryParse(reference.Substring(index), NumberStyles.Integer, CultureInfo.InvariantCulture, out row)
            && row > 0
            && row <= ExcelA1.MaxRows;
    }

    private static bool TrySetCellTextValue(
        ExcelSheet sheet,
        int row,
        int column,
        string text,
        HtmlToExcelResult result,
        HtmlImportBudget budget) {
        if (!IsWithinExcelFieldLimit(text, budget, ExcelCellTextCharacterLimit, "ExcelCellTextCharacterLimit", out string detail)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded,
                "Cell " + BuildCellReference(row, column) + " text was omitted because a semantic or native Excel field limit was reached.",
                lossKind: OfficeConversionLossKind.Omission, detail: detail);
            return false;
        }

        sheet.Cell(row, column).Value(text);
        return true;
    }

    private static bool IsWithinExcelFieldLimit(
        string? value,
        HtmlImportBudget budget,
        int nativeLimit,
        string nativeLimitName,
        out string detail) {
        if (!budget.IsMetadataWithinLimit(value, out detail)) return false;
        int length = value?.Length ?? 0;
        if (length <= nativeLimit) return true;
        detail = nativeLimitName + ": Actual=" + length.ToString(CultureInfo.InvariantCulture)
            + "; Limit=" + nativeLimit.ToString(CultureInfo.InvariantCulture);
        return false;
    }

    private static void AddInvalidCellCoordinateDiagnostic(
        HtmlToExcelResult result,
        string? reference,
        string contentKind) {
        if (string.IsNullOrWhiteSpace(reference)) return;
        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticValueInvalid,
            "The " + contentKind + " coordinate '" + reference + "' was outside the Excel worksheet grid and was omitted.",
            lossKind: OfficeConversionLossKind.Omission,
            detail: "Rows=1-" + ExcelA1.MaxRows.ToString(CultureInfo.InvariantCulture)
                + "; Columns=1-" + ExcelA1.MaxColumns.ToString(CultureInfo.InvariantCulture));
    }

    private static string BuildCellReference(int row, int column) {
        var letters = new StringBuilder();
        int current = column;
        while (current > 0) {
            current--;
            letters.Insert(0, (char)('A' + current % 26));
            current /= 26;
        }

        return letters.Append(row.ToString(CultureInfo.InvariantCulture)).ToString();
    }

    private static string BuildRangeReference(int startRow, int startColumn, int endRow, int endColumn) =>
        BuildCellReference(startRow, startColumn) + ":" + BuildCellReference(endRow, endColumn);

    private static bool IsElement(IElement element, string name) =>
        string.Equals(element.LocalName, name, StringComparison.OrdinalIgnoreCase);

    private static string NormalizeText(string? text) =>
        string.IsNullOrWhiteSpace(text) ? string.Empty : string.Join(" ", text!.Split((char[]?)null!, StringSplitOptions.RemoveEmptyEntries));

    private sealed class ExcelDrawingImportItem {
        internal ExcelDrawingImportItem(IElement element, ExcelDrawingImportKind kind, int? layerIndex, int fallbackOrder) {
            Element = element;
            Kind = kind;
            LayerIndex = layerIndex;
            FallbackOrder = fallbackOrder;
        }

        internal IElement Element { get; }

        internal ExcelDrawingImportKind Kind { get; }

        internal int? LayerIndex { get; }

        internal int FallbackOrder { get; }
    }

    private enum ExcelDrawingImportKind {
        Image,
        Chart
    }
}
