using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private static PdfPowerPointConversionResult ImportEditableContent(
        PdfCore.PdfDocument document,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        PdfCore.PdfDocumentReadResult logical = ReadBoundedLogicalDocument(document, options, cancellationToken);
        return ImportEditableContent(logical, options, document, cancellationToken);
    }

    private static PdfPowerPointConversionResult ImportEditableContent(
        PdfCore.PdfDocumentReadResult logical,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) =>
        ImportEditableContent(logical, options, sourceDocument: null, cancellationToken);

    private static PdfPowerPointConversionResult ImportEditableContent(
        PdfCore.PdfDocumentReadResult logical,
        PdfPowerPointExportOptions options,
        PdfCore.PdfDocument? sourceDocument,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();

        using var presentationOwner = new PresentationConstructionScope();
        PptCore.PowerPointDocument presentation = presentationOwner.Value;
        cancellationToken.ThrowIfCancellationRequested();
        OfficeDrawing? referenceDrawing = logical.Pages.Count == 0 || sourceDocument == null
            ? null
            : sourceDocument.Render.Drawing(logical.Pages[0].PageNumber);
        cancellationToken.ThrowIfCancellationRequested();
        if (referenceDrawing != null) {
            ConfigureEditableSlideSize(presentation, referenceDrawing, options.KeepSourcePageSize);
        } else if (logical.Pages.Count > 0) {
            (double width, double height) = logical.Pages[0].GetVisualPageSize();
            ConfigureEditableSlideSize(presentation, width, height, options.KeepSourcePageSize);
        }

        Dictionary<int, IReadOnlyList<PdfCore.PdfLogicalTableExtraction>> tablesByPage =
            PdfCore.PdfLogicalTableAnalysis.ExtractTables(logical, options.MaxRows ?? 0, cancellationToken)
                .GroupBy(static extraction => extraction.PageIndex)
                .ToDictionary(
                    static group => group.Key,
                    static group => (IReadOnlyList<PdfCore.PdfLogicalTableExtraction>)group.ToArray());
        var editablePages = new List<PdfPowerPointEditablePageEntry>(logical.Pages.Count);
        var tableEntries = new List<PdfPowerPointTableImportEntry>();
        var warnings = new List<PdfCore.PdfConversionWarning>();
        var links = new SlideLinks { ForOpenDocument = options.ForOpenDocument };

        for (int pageIndex = 0; pageIndex < logical.Pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalPage page = logical.Pages[pageIndex];
            OfficeDrawing? drawing = sourceDocument == null
                ? null
                : pageIndex == 0 && referenceDrawing != null
                    ? referenceDrawing
                    : sourceDocument.Render.Drawing(page.PageNumber);
            cancellationToken.ThrowIfCancellationRequested();
            int slideIndex = presentation.Slides.Count;
            PptCore.PowerPointSlide slide = presentation.AddSlide();
            links.StartSlide(hidesUnderlines: drawing != null);
            EditablePagePlacement placement = GetEditablePagePlacement(
                drawing?.Width ?? page.GetVisualPageSize().Width,
                drawing?.Height ?? page.GetVisualPageSize().Height,
                presentation.SlideSize.Width.ToPoints(),
                presentation.SlideSize.Height.ToPoints());
            IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables =
                tablesByPage.TryGetValue(pageIndex, out IReadOnlyList<PdfCore.PdfLogicalTableExtraction>? pageTables)
                    ? pageTables
                    : Array.Empty<PdfCore.PdfLogicalTableExtraction>();
            CellShape[] cells = tables.Count == 0 ? Array.Empty<CellShape>() : GetCellShapes(page, drawing, placement, links, cancellationToken);
            EditableBounds[] cellShapes = cells.Select(static cell => cell.Bounds).ToArray();
            tables = tables.Where(table => !StandsOnSeparatePanels(page, table.Table, placement, cellShapes)).ToArray();
            Dictionary<PdfCore.PdfLogicalTable, EditableBounds> tableBoundsByTable = GetEditableTableBounds(page, tables, placement, cellShapes, cancellationToken);
            IReadOnlyList<PdfCore.PdfLogicalTextBlock> artifacts = page.GetOmittedArtifactLines();
            Dictionary<PdfCore.PdfLogicalTable, NativeTable> nativeTables = CreatePageTables(
                page, tables, presentation, slide, placement, tableBoundsByTable, cells, options, cancellationToken, out TableLines tableLines);
            tables = tables.Where(table => nativeTables.ContainsKey(table.Table)).ToArray();
            List<EditableBounds> tableBounds = tables.Select(table => tableBoundsByTable[table.Table]).ToList();
            var collector = new GraphicsCollector(page, placement, tableBounds, artifacts, links, cancellationToken);
            foreach (PdfCore.PdfLogicalImage image in page.Images) CollectImagePlacements(page, image, collector, warnings);
            collector.Collect(drawing);
            IReadOnlyList<EditableText> texts = PlanEditableTextBlocks(page, placement, tableLines, artifacts, collector.Graphics, cancellationToken, out int omittedText);

            // Words matter more than decoration when a page holds more than the limit.
            int limit = options.MaxEditableObjectsPerPage;
            int textLimit = Math.Min(texts.Count, limit);
            int graphicsLimit = Math.Max(0, limit - textLimit - tables.Count);
            EditableStack stack = WriteStack(presentation, slide, page, collector.Graphics, texts.Take(textLimit).ToArray(), graphicsLimit, placement, links, warnings, cancellationToken);
            omittedText += texts.Count - textLimit + collector.UnreadableText;
            int remainingObjects = limit - textLimit - stack.Shapes - stack.Images;
            links.WritesTables = true;
            EditableTableImportCount tableImport = ImportEditableTables(
                pageIndex,
                page,
                tables,
                presentation,
                slide,
                slideIndex,
                placement,
                nativeTables,
                links,
                options,
                tableEntries,
                remainingObjects,
                cancellationToken);

            int omittedVectors = Math.Max(
                stack.OmittedShapes,
                Math.Max(0, page.UnrepresentedVectorPrimitiveCount - stack.Shapes - stack.KeptElements - collector.Settled));
            editablePages.Add(new PdfPowerPointEditablePageEntry(
                page.PageNumber,
                slideIndex,
                textLimit,
                tableImport.PrimarySlideCount,
                stack.Shapes,
                stack.Images,
                omittedText,
                tableImport.Omitted,
                omittedVectors,
                stack.OmittedImages));
            PdfPowerPointConversionReport.AddSkippedBorderWarnings(warnings, new[] { page });
            int omittedArtifactSpans = page.OmittedArtifactTextSpanCount - artifacts.Sum(static line => line.Spans.Count);
            if (omittedArtifactSpans > 0) {
                warnings.Add(new PdfCore.PdfConversionWarning(
                    "OfficeIMO.Pdf.PowerPoint",
                    "pdf-artifact-text-omitted",
                    "PDF page " + page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    "Text marked as a PDF artifact (running headers, footers or page numbers) was not imported. Set ReadOptions.IncludeArtifactText to keep it.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    details: new Dictionary<string, string> {
                        ["pageNumber"] = page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        ["construct"] = "Artifact text",
                        ["Count"] = omittedArtifactSpans.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        ["Disposition"] = "Omitted"
                    }));
            }
            if (tableLines.LooseTables > 0) {
                string number = page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
                warnings.Add(new PdfCore.PdfConversionWarning(
                    "OfficeIMO.Pdf.PowerPoint",
                    "pdf-table-placed-as-text",
                    "PDF page " + number,
                    "The rows of a table could not be told apart, so its text was placed line by line as on the page.",
                    OfficeDiagnosticSeverity.Information,
                    OfficeConversionLossKind.Approximation,
                    details: new Dictionary<string, string> {
                        ["pageNumber"] = number,
                        ["construct"] = "Tables",
                        ["Count"] = tableLines.LooseTables.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        ["Disposition"] = "Simplified"
                    }));
            }
            AddEditablePageWarnings(
                warnings,
                page.PageNumber,
                omittedText,
                omittedVectors,
                stack.OmittedImages,
                stack.LimitReached || textLimit < texts.Count || tableImport.LimitReached);
            if (sourceDocument != null) {
                cancellationToken.ThrowIfCancellationRequested();
                AddEditableRendererWarnings(
                    warnings,
                    page.PageNumber,
                    sourceDocument.Render.CapabilityDiagnostics(page.PageNumber),
                    cancellationToken);
            }
        }

        if (logical.Pages.Count == 0) {
            PptCore.PowerPointSlide slide = presentation.AddSlide();
            slide.AddTitle("PDF");
            slide.AddTextBox("No PDF pages were selected.");
        }

        cancellationToken.ThrowIfCancellationRequested();
        PdfCore.PdfTableExtractionScopeReport scope = PdfCore.PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);
        links.ResolvePages(presentation, editablePages);
        AddEditableDocumentWarnings(warnings, scope, links.CarriedCount);
        return presentationOwner.Release(new PdfPowerPointConversionResult(
            presentation,
            new PdfPowerPointConversionReport(editablePages, tableEntries, scope, warnings)));
    }

    private static void ConfigureEditableSlideSize(
        PptCore.PowerPointDocument presentation,
        OfficeDrawing? drawing,
        bool keepSourceSize) {
        if (drawing == null || drawing.Width <= 0D || drawing.Height <= 0D) return;
        ConfigureEditableSlideSize(presentation, drawing.Width, drawing.Height, keepSourceSize);
    }

    private static void ConfigureEditableSlideSize(
        PptCore.PowerPointDocument presentation,
        double sourceWidth,
        double sourceHeight,
        bool keepSourceSize) {
        if (sourceWidth <= 0D || sourceHeight <= 0D) return;
        // PowerPoint slides measure 1 to 56 inches on each side.
        if (keepSourceSize && Math.Min(sourceWidth, sourceHeight) >= 72D && Math.Max(sourceWidth, sourceHeight) <= 4032D) {
            presentation.SlideSize.Size(OfficeLength.Points(sourceWidth), OfficeLength.Points(sourceHeight));
            return;
        }
        const double maximumSlideDimensionPoints = 720D;
        double width = sourceWidth >= sourceHeight
            ? maximumSlideDimensionPoints
            : maximumSlideDimensionPoints * sourceWidth / sourceHeight;
        double height = sourceHeight >= sourceWidth
            ? maximumSlideDimensionPoints
            : maximumSlideDimensionPoints * sourceHeight / sourceWidth;
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(width),OfficeIMO.OfficeLength.Points(height));
    }

    private static EditablePagePlacement GetEditablePagePlacement(
        double pageWidth,
        double pageHeight,
        double slideWidth,
        double slideHeight) {
        double scale = Math.Min(
            slideWidth / Math.Max(1D, pageWidth),
            slideHeight / Math.Max(1D, pageHeight));
        double width = pageWidth * scale;
        double height = pageHeight * scale;
        return new EditablePagePlacement(
            (slideWidth - width) / 2D,
            (slideHeight - height) / 2D,
            scale);
    }

    private const double MaximumOutlineWidth = 1584D;

    private static void ApplyEditableShapeStyle(PptCore.PowerPointShape target, OfficeShape source, double scale) {
        if (source.Kind != OfficeShapeKind.Line) {
            target.FillColor = source.FillColor.HasValue
                ? OfficeColorTransforms.ModulateAlpha(source.FillColor.Value, source.FillOpacity ?? 1D)
                : OfficeColor.Transparent;
        }
        target.StrokeColor = source.StrokeColor.HasValue
            ? OfficeColorTransforms.ModulateAlpha(source.StrokeColor.Value, source.StrokeOpacity ?? 1D)
            : OfficeColor.Transparent;
        // A PDF can draw a line wider than DrawingML allows, for example to paint a whole page with one stroke.
        target.StrokeWidth = global::OfficeIMO.OfficeLength.Points(Math.Min(MaximumOutlineWidth, Math.Max(0D, source.StrokeWidth * scale)));
        target.StrokeDashStyle = source.StrokeDashStyle switch {
            OfficeStrokeDashStyle.Dash => OfficeStrokeDashStyle.Dash,
            OfficeStrokeDashStyle.Dot => OfficeStrokeDashStyle.Dot,
            OfficeStrokeDashStyle.DashDot => OfficeStrokeDashStyle.DashDot,
            OfficeStrokeDashStyle.DashDotDot => OfficeStrokeDashStyle.LongDashDotDot,
            _ => OfficeStrokeDashStyle.Solid
        };
    }

    private static void AddEditableImagePlacementWarning(
        ICollection<PdfCore.PdfConversionWarning> warnings,
        PdfCore.PdfLogicalImage image,
        PdfCore.PdfImagePlacementImportAssessment assessment) {
        string source = "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image";
        var details = new Dictionary<string, string> {
            ["ResourceName"] = image.ResourceName,
            ["Opacity"] = assessment.Opacity.ToString("R", CultureInfo.InvariantCulture),
            ["BlendMode"] = assessment.BlendMode.ToString()
        };
        switch (assessment.Disposition) {
            case PdfCore.PdfImagePlacementImportDisposition.SuppressInvisible:
                warnings.Add(new PdfCore.PdfConversionWarning(
                    "OfficeIMO.Pdf.PowerPoint",
                    "pdf-invisible-image-placement-suppressed",
                    source,
                    "A fully transparent PDF image placement was suppressed instead of exposing its raw image pixels.",
                    OfficeDiagnosticSeverity.Information,
                    OfficeConversionLossKind.None,
                    details: details));
                return;
            case PdfCore.PdfImagePlacementImportDisposition.SuppressOutsideVisibleArea:
                warnings.Add(new PdfCore.PdfConversionWarning(
                    "OfficeIMO.Pdf.PowerPoint",
                    "pdf-non-visible-image-placement-suppressed",
                    source,
                    "A PDF image placement with no visible page intersection was suppressed instead of exposing its raw image pixels.",
                    OfficeDiagnosticSeverity.Information,
                    OfficeConversionLossKind.None,
                    details: details));
                return;
            case PdfCore.PdfImagePlacementImportDisposition.SuppressUnplaced:
                warnings.Add(new PdfCore.PdfConversionWarning(
                    "OfficeIMO.Pdf.PowerPoint",
                    "pdf-unplaced-image-resource-not-embedded",
                    source,
                    "An extracted image resource without a visible page placement was not embedded as raw pixels.",
                    OfficeDiagnosticSeverity.Information,
                    OfficeConversionLossKind.None,
                    details: details));
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitClippedPixels:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-clip-not-safely-editable",
                    "The raw PDF image was not embedded because its clip hides source pixels that an editable PowerPoint picture could reveal.", details);
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitSoftMask:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-placement-soft-mask-not-safely-editable",
                    "The raw PDF image was not embedded because its placement soft mask cannot be reproduced safely as an editable PowerPoint picture.", details);
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedBlendMode:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-unsupported-blend-mode-not-safely-editable",
                    "The raw PDF image was not embedded because its unsupported blend mode cannot be reproduced safely as an editable PowerPoint picture.", details);
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedPaintEffect:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-paint-effect-not-safely-editable",
                    "The raw PDF image was not embedded because its PDF paint effect cannot be reproduced safely as an editable PowerPoint picture.", details);
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitUnsupportedTransform:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-transform-not-safely-editable",
                    "The raw PDF image was not embedded because its rotation or shear cannot be reproduced safely as an editable PowerPoint picture.", details);
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitUnappliedDecode:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-decode-not-safely-editable",
                    "The raw PDF image was not embedded because its PDF decode mapping is not represented by the extracted JPEG 2000 payload.", details);
                return;
            case PdfCore.PdfImagePlacementImportDisposition.OmitUnresolvedTransparencyMask:
                AddEditableImageOmissionWarning(warnings, image, "pdf-image-transparency-mask-not-resolved",
                    "The raw PDF image was not embedded because its unresolved transparency mask could hide pixels that an editable PowerPoint picture would reveal.", details);
                return;
        }

        if (assessment.HasNonDefaultOpacity) {
            bool opacityIsOmitted = assessment.MappedOpacityIsOmitted;
            details["MappedTransparencyPercent"] = assessment.MappedTransparencyPercent.ToString(CultureInfo.InvariantCulture);
            warnings.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-image-opacity-mapped",
                source,
                opacityIsOmitted
                    ? "PDF image opacity was below PowerPoint picture-transparency precision, so the image was made fully transparent."
                    : "PDF image opacity was mapped to native PowerPoint picture transparency.",
                opacityIsOmitted
                    ? OfficeDiagnosticSeverity.Warning
                    : OfficeDiagnosticSeverity.Information,
                opacityIsOmitted ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.None,
                details: details));
        }
        if (assessment.HasNonNormalBlendMode) {
            warnings.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-image-blend-mode-approximated",
                source,
                "PowerPoint does not reproduce the PDF image blend mode; the safely visible image pixels were embedded with normal compositing.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Approximation,
                details: details));
        }
    }

    private static void AddEditableImageOmissionWarning(
        ICollection<PdfCore.PdfConversionWarning> warnings,
        PdfCore.PdfLogicalImage image,
        string code,
        string message,
        IReadOnlyDictionary<string, string> details) {
        warnings.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Pdf.PowerPoint",
            code,
            "Page " + image.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Image",
            message,
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission,
            details: details));
    }

    private static bool CanReconstructEditableTextBlock(
        PdfCore.PdfLogicalTextBlock block,
        PdfCore.PdfLogicalPage page) =>
        block.Spans.Count == 0
            ? block.VisualBounds != null && block.VisualBounds.Left >= 0D && block.VisualBounds.Top >= 0D &&
                block.VisualBounds.Right <= page.GetVisualPageSize().Width &&
                block.VisualBounds.Bottom <= page.GetVisualPageSize().Height
            : block.Spans.All(span => span.CanProjectReadableText(page));

    private static void ApplyEditableTextRuns(
        PptCore.PowerPointTextBox textBox,
        PdfCore.PdfLogicalTextBlock block,
        double scale,
        SlideLinks links,
        CancellationToken cancellationToken,
        PdfCore.PdfLogicalPage? partialPage = null) {
        PptCore.PowerPointParagraph paragraph = textBox.Paragraphs[0];
        IReadOnlyList<PdfCore.PdfLogicalTextRun> sourceRuns = links.GetRuns(block);
        if (partialPage != null) {
            sourceRuns = links.GetRuns(block, block.SplitRuns(span => span.CanProjectReadableText(partialPage)))
                .Where(run => run.SourceSpan?.CanProjectReadableText(partialPage) == true).SkipWhile(static run => string.IsNullOrWhiteSpace(run.Text)).ToArray();
        }
        if (sourceRuns.Count == 0) {
            paragraph.Text = block.Text;
            PptCore.PowerPointTextRun targetRun = paragraph.Runs[0];
            targetRun.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleEditableFontSize(block.FontSize, scale));
            return;
        }

        // The box starts at the first words, so a space between them and text that is left out would move them.
        paragraph.Text = partialPage != null ? sourceRuns[0].Text.TrimStart() : sourceRuns[0].Text;
        ApplyEditableTextRunStyle(paragraph.Runs[0], sourceRuns[0], block.FontSize, scale);
        links.ApplyDrawnLine(paragraph.Runs[0], sourceRuns[0]);
        for (int runIndex = 1; runIndex < sourceRuns.Count; runIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalTextRun sourceRun = sourceRuns[runIndex];
            PptCore.PowerPointTextRun targetRun = paragraph.AddText(sourceRun.Text);
            ApplyEditableTextRunStyle(targetRun, sourceRun, block.FontSize, scale);
            links.ApplyDrawnLine(targetRun, sourceRun);
        }
    }

    private static void ApplyEditableTextRunStyle(
        PptCore.PowerPointTextRun target,
        PdfCore.PdfLogicalTextRun source,
        double fallbackFontSize,
        double scale) {
        target.FontSize = global::OfficeIMO.OfficeLength.Points(ScaleEditableFontSize(
            source.FontSize > 0D ? source.FontSize : fallbackFontSize,
            scale));
        target.FontFamily = ResolvePowerPointFontFamily(source.BaseFont);
        (bool bold, bool italic) = PdfCore.PdfFontStyleEvidence.GetNamedStyle(source.BaseFont);
        target.Bold = source.Bold || bold;
        target.Italic = source.Italic || italic;
        if (source.Color.HasValue) target.Color = source.Color.Value;
    }

    /// <summary>Writes the tables of a page that a slide can hold. The lines of the others are placed one by one.</summary>
    private static Dictionary<PdfCore.PdfLogicalTable, NativeTable> CreatePageTables(
        PdfCore.PdfLogicalPage page,
        IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables,
        PptCore.PowerPointDocument presentation,
        PptCore.PowerPointSlide slide,
        EditablePagePlacement placement,
        IReadOnlyDictionary<PdfCore.PdfLogicalTable, EditableBounds> tableBounds,
        CellShape[] cells,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken,
        out TableLines tableLines) {
        var created = new Dictionary<PdfCore.PdfLogicalTable, NativeTable>();
        tableLines = new TableLines();
        foreach (PdfCore.PdfLogicalTableExtraction extraction in tables) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalTable source = extraction.Table;
            if (created.ContainsKey(source)) continue;
            bool headerRowIncluded = options.IncludeColumnHeaderRows && HasSourceHeaderRow(extraction.Data);
            TableSegment segment = extraction.Data.Columns.Count == 0 ? default : BuildTableSegments(extraction.Data, options, cancellationToken).FirstOrDefault();
            if (!TryReadTableLines(page, source, out List<PdfCore.PdfLogicalTextBlock> lines) || segment.ColumnCount <= 0 ||
                segment.RowCount + (headerRowIncluded ? 1 : 0) <= 0) {
                tableLines.Release(lines);
                continue;
            }
            EditableBounds bounds = tableBounds[source];
            PptCore.PowerPointTable table = CreateEditableTable(slide, page, extraction, segment, headerRowIncluded, bounds, placement, isContinuation: false, options, cancellationToken);
            ApplySourceGrid(table, page, source, segment, bounds, cells, placement);
            double room = GetTableRoom(page, lines, bounds, placement, presentation.SlideSize.Height.ToPoints());
            if (!FitTable(table, bounds.Height + 2D * placement.Scale, room, out double shrink)) {
                slide.RemoveShape(table);
                tableLines.Release(lines);
                continue;
            }
            created.Add(source, new NativeTable(table, lines, shrink, room));
            tableLines.Add(lines);
        }
        return created;
    }

    private static PptCore.PowerPointTable CreateEditableTable(
        PptCore.PowerPointSlide slide,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTableExtraction extraction,
        TableSegment segment,
        bool headerRowIncluded,
        EditableBounds bounds,
        EditablePagePlacement placement,
        bool isContinuation,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        PptCore.PowerPointTable table = slide.AddTableAt(segment.RowCount + (headerRowIncluded ? 1 : 0), segment.ColumnCount,
            OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top), OfficeLength.Points(Math.Max(1D, bounds.Width)), OfficeLength.Points(Math.Max(1D, bounds.Height)));
        table.ApplyStyle(ResolveReconstructedTableStyle(options.TableStyle));
        PopulateTable(table, extraction.Table, extraction.Data, segment, headerRowIncluded, options, cancellationToken);
        ApplyEditableTableTypography(table, page, extraction.Table, GetEditableTypographyScale(page, placement.Scale), isContinuation, cancellationToken);
        return table;
    }

    private static EditableTableImportCount ImportEditableTables(
        int pageIndex,
        PdfCore.PdfLogicalPage page,
        IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables,
        PptCore.PowerPointDocument presentation,
        PptCore.PowerPointSlide primarySlide,
        int primarySlideIndex,
        EditablePagePlacement placement,
        Dictionary<PdfCore.PdfLogicalTable, NativeTable> nativeTables,
        SlideLinks links,
        PdfPowerPointExportOptions options,
        ICollection<PdfPowerPointTableImportEntry> entries,
        int remainingObjects,
        CancellationToken cancellationToken) {
        int primaryCount = 0;
        int omitted = 0;
        for (int tableIndex = 0; tableIndex < tables.Count; tableIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalTableExtraction extraction = tables[tableIndex];
            PdfCore.PdfLogicalTableData data = extraction.Data;
            if (data.Columns.Count <= 0) continue;
            bool headerRowIncluded = options.IncludeColumnHeaderRows && HasSourceHeaderRow(data);
            List<TableSegment> segments = BuildTableSegments(data, options, cancellationToken);
            for (int segmentIndex = 0; segmentIndex < segments.Count; segmentIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                TableSegment segment = segments[segmentIndex];
                int rowCount = segment.RowCount + (headerRowIncluded ? 1 : 0);
                if (rowCount <= 0 || segment.ColumnCount <= 0) continue;
                bool primary = segmentIndex == 0;
                if (remainingObjects <= 0) {
                    omitted++;
                    if (primary) primarySlide.RemoveShape(nativeTables[extraction.Table].Table);
                    continue;
                }
                PptCore.PowerPointSlide slide = primary ? primarySlide : presentation.AddSlide();
                int slideIndex = primary ? primarySlideIndex : presentation.Slides.Count - 1;
                if (!primary && options.IncludeSourceTitles) {
                    slide.AddTitle(BuildTitle(extraction, segmentIndex, segments.Count));
                }
                if (primary) {
                    NativeTable native = nativeTables[extraction.Table];
                    native.Table.BringToFront();
                    if (segments.Count == 1) {
                        ApplySourceCellText(native.Table, page, extraction.Table, native.Lines, placement, GetEditableTypographyScale(page, placement.Scale) * native.Shrink, links, cancellationToken);
                        ShrinkTableToRoom(native.Table, native.Room);
                    }
                } else CreateEditableTable(slide, page, extraction, segment, headerRowIncluded, GetContinuationTableBounds(presentation, options), placement, isContinuation: true, options, cancellationToken);
                entries.Add(new PdfPowerPointTableImportEntry(
                    pageIndex,
                    extraction.PageNumber,
                    extraction.TableIndex,
                    extraction.DetectionKind,
                    slideIndex,
                    segmentIndex,
                    segments.Count,
                    segment.RowStartIndex,
                    segment.ColumnStartIndex,
                    data.Columns.Count,
                    segment.ColumnCount,
                    segment.RowCount,
                    data.TotalRowCount,
                    data.Truncated,
                    headerRowIncluded));
                if (primary) primaryCount++;
                remainingObjects--;
            }
        }
        return new EditableTableImportCount(primaryCount, omitted, omitted > 0);
    }

    private static EditableBounds GetContinuationTableBounds(
        PptCore.PowerPointDocument presentation,
        PdfPowerPointExportOptions options) {
        double slideWidth = Math.Max(1D, presentation.SlideSize.Width.ToPoints());
        double slideHeight = Math.Max(1D, presentation.SlideSize.Height.ToPoints());
        double left = Math.Min(Math.Max(0D, options.TableLeft.ToPoints()), slideWidth - 1D);
        double top = Math.Min(Math.Max(0D, options.TableTop.ToPoints()), slideHeight - 1D);
        double width = Math.Min(Math.Max(1D, options.TableWidth.ToPoints()), slideWidth - left);
        double height = Math.Min(Math.Max(1D, options.TableHeight.ToPoints()), slideHeight - top);
        return new EditableBounds(left, top, width, height);
    }

    /// <summary>A rectangle or a rule that the page draws, which can be a cell or an edge of a table.</summary>
    private readonly record struct CellShape(EditableBounds Bounds, bool IsWhite);

    private static CellShape[] GetCellShapes(PdfCore.PdfLogicalPage page, OfficeDrawing? drawing, EditablePagePlacement placement, SlideLinks links, CancellationToken cancellationToken) {
        var collector = new GraphicsCollector(page, placement, Array.Empty<EditableBounds>(), Array.Empty<PdfCore.PdfLogicalTextBlock>(), links, cancellationToken) { KeepsRegions = false };
        collector.Collect(drawing);
        return collector.Graphics.Where(static graphic => graphic.Shape?.Shape.Kind is OfficeShapeKind.Rectangle or OfficeShapeKind.Line)
            .Select(static graphic => new CellShape(graphic.Bounds, graphic.Shape!.Shape is { Kind: OfficeShapeKind.Rectangle, FillColor: { A: byte.MaxValue, R: >= 250, G: >= 250, B: >= 250 } } shape && (shape.FillOpacity ?? 1D) >= 1D))
            .ToArray();
    }

    /// <summary>
    /// Whether lines that look like a table are text on panels side by side: a filled shape or a picture that holds only
    /// some of the columns goes on well above or below the rows.
    /// </summary>
    private static bool StandsOnSeparatePanels(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable table, EditablePagePlacement placement, EditableBounds[] shapes) {
        if (table.Columns.Count < 2 || page.RotationDegrees != 0 || string.Equals(table.DetectionKind, "tagged-structure", StringComparison.Ordinal)) return false;
        EditableBounds text = MapTableTextBounds(page, table, placement);
        IEnumerable<EditableBounds> pictures = page.Images.SelectMany(static image => image.Placements)
            .Select(image => page.TransformBoundsToVisual(image.X, image.Y, image.X + image.Width, image.Y + image.Height))
            .Select(visual => placement.Map(visual.Left, visual.Top, visual.Width, visual.Height));
        foreach (EditableBounds panel in shapes.Concat(pictures)) {
            double above = text.Top - panel.Top, below = panel.Top + panel.Height - text.Top - text.Height;
            if (panel.Width < 1D || panel.Top > text.Top + text.Height || panel.Top + panel.Height < text.Top || Math.Max(above, below) < text.Height * 0.5D) continue;
            int held = 0, free = 0;
            foreach (PdfCore.PdfLogicalTableColumn column in table.Columns) {
                PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(column.From, table.YBottom, Math.Max(column.From + 0.01D, column.To), Math.Max(table.YBottom + 0.01D, table.YTop));
                EditableBounds bounds = placement.Map(visual.Left, visual.Top, visual.Width, visual.Height);
                double overlap = Math.Min(bounds.Left + bounds.Width, panel.Left + panel.Width) - Math.Max(bounds.Left, panel.Left);
                if (overlap >= bounds.Width * 0.8D) held++;
                else if (overlap <= bounds.Width * 0.2D) free++;
            }
            if (held > 0 && free > 0) return true;
        }
        return false;
    }

    private static Dictionary<PdfCore.PdfLogicalTable, EditableBounds> GetEditableTableBounds(
        PdfCore.PdfLogicalPage page,
        IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables,
        EditablePagePlacement placement,
        EditableBounds[] cellShapes,
        CancellationToken cancellationToken) {
        var bounds = new Dictionary<PdfCore.PdfLogicalTable, EditableBounds>();
        for (int i = 0; i < tables.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (tables[i].Table.Columns.Count > 0 && !bounds.ContainsKey(tables[i].Table)) {
                bounds.Add(tables[i].Table, GrowToCellShapes(MapTableBounds(page, tables[i].Table, placement), cellShapes, placement.Scale));
            }
        }
        return bounds;
    }

    /// <summary>
    /// Text gives only the inner extent of a table. Grow it to the cell fills and rules drawn around and next to that
    /// text (a last column whose cells are wider than their text), so the native table covers the drawn grid.
    /// </summary>
    private static EditableBounds GrowToCellShapes(EditableBounds bounds, EditableBounds[] shapes, double scale) {
        EditableBounds grown = GrowToCellShapesCore(bounds, shapes, scale);
        // Never chain into unrelated rules or panels far beyond the text grid.
        double maxHorizontal = bounds.Width * 0.5D, maxVertical = Math.Max(bounds.Height * 0.25D, 12D * scale);
        double left = Math.Max(grown.Left, bounds.Left - maxHorizontal);
        double top = Math.Max(grown.Top, bounds.Top - maxVertical);
        double right = Math.Min(grown.Left + grown.Width, bounds.Left + bounds.Width + maxHorizontal);
        double bottom = Math.Min(grown.Top + grown.Height, bounds.Top + bounds.Height + maxVertical);
        return new EditableBounds(left, top, right - left, bottom - top);
    }

    private static EditableBounds GrowToCellShapesCore(EditableBounds bounds, EditableBounds[] shapes, double scale) {
        double tolerance = 2D * scale;
        EditableBounds text = bounds;
        // A panel beside the table that is as tall as all its rows is not a cell.
        shapes = shapes.Where(shape => shape.Height < text.Height * 0.8D || shape.Width <= tolerance ||
            Math.Min(shape.Left + shape.Width, text.Left + text.Width) - Math.Max(shape.Left, text.Left) > shape.Width * 0.5D).ToArray();
        for (int pass = 0; pass < 8; pass++) {
            double left = bounds.Left, top = bounds.Top, right = bounds.Left + bounds.Width, bottom = bounds.Top + bounds.Height;
            foreach (EditableBounds shape in shapes) {
                double shapeRight = shape.Left + shape.Width, shapeBottom = shape.Top + shape.Height;
                double centerY = shape.Top + shape.Height / 2D, centerX = shape.Left + shape.Width / 2D;
                bool rowAligned = centerY >= top && centerY <= bottom && shape.Height <= (bottom - top) + tolerance;
                bool columnAligned = centerX >= left && centerX <= right && shape.Width <= (right - left) + tolerance;
                bool touchesHorizontally = shape.Left <= right + tolerance && shapeRight >= left - tolerance;
                bool touchesVertically = shape.Top <= bottom + tolerance && shapeBottom >= top - tolerance;
                if (rowAligned && touchesHorizontally) {
                    left = Math.Min(left, shape.Left);
                    right = Math.Max(right, shapeRight);
                }
                if (columnAligned && touchesVertically) {
                    top = Math.Min(top, shape.Top);
                    bottom = Math.Max(bottom, shapeBottom);
                }
            }
            var grown = new EditableBounds(left, top, right - left, bottom - top);
            if (Math.Abs(grown.Left - bounds.Left) < 0.01D && Math.Abs(grown.Top - bounds.Top) < 0.01D &&
                Math.Abs(grown.Width - bounds.Width) < 0.01D && Math.Abs(grown.Height - bounds.Height) < 0.01D) return grown;
            bounds = grown;
        }
        return bounds;
    }

    private static EditableBounds MapTableBounds(
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable table,
        EditablePagePlacement placement) {
        EditableBounds textBounds = MapTableTextBounds(page, table, placement);
        // Table geometry comes from its text; the drawn cells extend about half a row beyond the first and last
        // baselines and a few points beyond the outer text, so the native table covers the source cell area.
        double rowPitch = textBounds.Height / Math.Max(1, table.Rows.Count);
        double vertical = Math.Max(2D * placement.Scale, rowPitch * 0.35D);
        double horizontal = 4D * placement.Scale;
        return new EditableBounds(
            textBounds.Left - horizontal,
            textBounds.Top - vertical,
            textBounds.Width + horizontal * 2D,
            textBounds.Height + vertical * 2D);
    }

    private static EditableBounds MapTableTextBounds(
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable table,
        EditablePagePlacement placement) {
        if (table.VisualBounds is PdfCore.PdfLogicalVisualBounds direct) {
            return placement.Map(direct.Left, direct.Top, direct.Width, direct.Height);
        }
        double left = table.Columns.Min(static column => column.From);
        double right = table.Columns.Max(static column => column.To);
        PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(
            left,
            table.YBottom,
            right,
            table.YTop);
        return placement.Map(visual.Left, visual.Top, visual.Width, visual.Height);
    }

    private static string NormalizeCellText(string? value) =>
        string.Concat((value ?? string.Empty).Where(static ch => !char.IsWhiteSpace(ch)));

    private static OfficeImageFormat ResolveImageFormat(PdfCore.PdfExtractedImage image) =>
        image.ContentType?.ToLowerInvariant() switch {
            "image/png" => OfficeImageFormat.Png,
            "image/jpeg" => OfficeImageFormat.Jpeg,
            "image/gif" => OfficeImageFormat.Gif,
            "image/bmp" => OfficeImageFormat.Bmp,
            "image/tiff" => OfficeImageFormat.Tiff,
            "image/jp2" => OfficeImageFormat.Jpeg2000,
            _ => image.FileExtension?.TrimStart('.').ToLowerInvariant() switch {
                "png" => OfficeImageFormat.Png,
                "jpg" or "jpeg" => OfficeImageFormat.Jpeg,
                "gif" => OfficeImageFormat.Gif,
                "bmp" => OfficeImageFormat.Bmp,
                "tif" or "tiff" => OfficeImageFormat.Tiff,
                "jp2" => OfficeImageFormat.Jpeg2000,
                _ => OfficeImageFormat.Unknown
            }
        };

    private static string ResolvePowerPointFontFamily(string? baseFont) {
        string? family = PdfCore.PdfFontFamilyNames.ToFamilyName(baseFont);
        if (string.IsNullOrWhiteSpace(family)) return "Arial";
        // Helvetica is not installed with Office; Arial has the same metrics.
        return family!.StartsWith("Helvetica", StringComparison.OrdinalIgnoreCase) ? "Arial" : family!;
    }

    private static void AddEditablePageWarnings(
        ICollection<PdfCore.PdfConversionWarning> warnings,
        int pageNumber,
        int omittedText,
        int omittedVectors,
        int omittedImages,
        bool limitReached) {
        string source = "PDF page " + pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (omittedText > 0) {
            warnings.Add(CreateEditableOmissionWarning(
                "pdf-text-not-reconstructed",
                source,
                "Text blocks",
                omittedText,
                pageNumber));
        }
        if (omittedVectors > 0) {
            warnings.Add(CreateEditableOmissionWarning(
                "pdf-vectors-not-reconstructed",
                source,
                "Vector primitives",
                omittedVectors,
                pageNumber));
        }
        if (omittedImages > 0) {
            warnings.Add(CreateEditableOmissionWarning(
                "pdf-images-not-reconstructed",
                source,
                "Images",
                omittedImages,
                pageNumber));
        }
        if (limitReached) {
            warnings.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-editable-object-limit-reached",
                source,
                "The per-page editable object limit was reached; remaining objects were omitted.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                details: new Dictionary<string, string> {
                    ["pageNumber"] = pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["construct"] = "Editable objects",
                    ["Disposition"] = "Omitted"
                }));
        }
    }

    private static PdfCore.PdfConversionWarning CreateEditableOmissionWarning(
        string code,
        string source,
        string construct,
        int count,
        int pageNumber) => new(
            "OfficeIMO.Pdf.PowerPoint",
            code,
            source,
            count.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " " + construct.ToLowerInvariant() +
                " could not be reconstructed safely as editable PowerPoint objects.",
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission,
            details: new Dictionary<string, string> {
                ["pageNumber"] = pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ["construct"] = construct,
                ["Count"] = count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ["Disposition"] = "Omitted"
            });

    private static void AddEditableRendererWarnings(
        ICollection<PdfCore.PdfConversionWarning> warnings,
        int pageNumber,
        IReadOnlyList<PdfCore.PdfRenderCapabilityDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        for (int i = 0; i < diagnostics.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfRenderCapabilityDiagnostic diagnostic = diagnostics[i];
            if (diagnostic.Code.Contains("font", StringComparison.OrdinalIgnoreCase)) continue;
            warnings.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                diagnostic.Code,
                "PDF page " + pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                diagnostic.Message,
                diagnostic.SupportLevel == PdfCore.PdfRenderSupportLevel.Unsupported
                    ? OfficeDiagnosticSeverity.Warning
                    : OfficeDiagnosticSeverity.Information,
                diagnostic.LossKind,
                details: new Dictionary<string, string> {
                    ["pageNumber"] = pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["construct"] = diagnostic.Capability.Feature,
                    ["supportLevel"] = diagnostic.SupportLevel.ToString(),
                    ["Disposition"] = diagnostic.SupportLevel == PdfCore.PdfRenderSupportLevel.Unsupported
                        ? "Omitted"
                        : "Simplified"
                }));
        }
    }

    private static void AddEditableDocumentWarnings(
        ICollection<PdfCore.PdfConversionWarning> warnings,
        PdfCore.PdfTableExtractionScopeReport scope,
        int carriedLinks) {
        warnings.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Pdf.PowerPoint",
            "pdf-editable-content-reconstructed",
            "Document",
            "Text blocks, detected tables, safe vector primitives, and supported images were reconstructed as separate PowerPoint objects. Original grouping, charts, and authoring intent cannot be recovered reliably from arbitrary PDFs.",
            OfficeDiagnosticSeverity.Information,
            OfficeConversionLossKind.Approximation,
            details: new Dictionary<string, string> {
                ["construct"] = "Editable content",
                ["Disposition"] = "Reconstructed"
            }));
        AddEditableDocumentOmission(warnings, "pdf-navigation-not-reconstructed", "Navigation", Math.Max(0, scope.LinkCount - carriedLinks) + scope.PageActionCount, "links and page actions");
        AddEditableDocumentOmission(warnings, "pdf-document-actions-not-reconstructed", "Document actions", scope.DocumentActionCount, "catalog and document-open actions");
        AddEditableDocumentOmission(warnings, "pdf-forms-not-reconstructed", "Forms", scope.FormContentCount, "forms and interactive controls");
        AddEditableDocumentOmission(warnings, "pdf-outlines-not-reconstructed", "Outlines", scope.OutlineCount, "outline navigation entries");
        AddEditableDocumentOmission(warnings, "pdf-attachments-not-reconstructed", "Attachments", scope.AttachmentCount, "embedded attachments");
        AddEditableDocumentOmission(warnings, "pdf-tagged-structure-not-reconstructed", "Tagged structure", scope.HasTaggedContent ? 1 : 0, "tagged accessibility structure");
        AddEditableDocumentOmission(warnings, "pdf-source-security-not-reconstructed", "Document security", scope.HasSourceSecurityState ? 1 : 0, "encryption, signature, permission, or revision state");
        AddEditableDocumentOmission(warnings, "pdf-page-labels-not-reconstructed", "Page labels", scope.PageLabelCount, "page-label rules");
        AddEditableDocumentOmission(warnings, "pdf-metadata-not-reconstructed", "Document metadata", scope.HasDocumentMetadata ? 1 : 0, "document metadata");
        AddEditableDocumentOmission(warnings, "pdf-annotations-not-reconstructed", "Annotations", scope.AnnotationCount, "annotations");
        AddEditableDocumentOmission(warnings, "pdf-groups-not-reconstructed", "Groups", scope.PagesWithOptionalContent, "pages using optional content");
        AddEditableDocumentOmission(warnings, "pdf-animations-not-reconstructed", "Animations", scope.InteractiveMediaAnnotationCount, "interactive media and animations");
        if (scope.AnalysisTruncated) {
            AddEditableDocumentOmission(warnings, "pdf-projection-analysis-truncated", "Document", 1, "bounded source-content analysis");
        }
    }

    private static void AddEditableDocumentOmission(
        ICollection<PdfCore.PdfConversionWarning> warnings,
        string code,
        string construct,
        int count,
        string description) {
        if (count <= 0) return;
        warnings.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Pdf.PowerPoint",
            code,
            "Document",
            "PDF " + description + " are not reconstructed in editable-content mode.",
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission,
            details: new Dictionary<string, string> {
                ["construct"] = construct,
                ["Count"] = count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ["Disposition"] = "Omitted"
            }));
    }

    private static double NormalizeRotation(double value) {
        double normalized = value % 360D;
        return normalized < 0D ? normalized + 360D : normalized;
    }

    private readonly record struct EditableTableImportCount(int PrimarySlideCount, int Omitted, bool LimitReached);

    private readonly record struct EditablePagePlacement(double Left, double Top, double Scale) {
        internal double MapX(double value) => Left + value * Scale;
        internal double MapY(double value) => Top + value * Scale;
        internal EditableBounds Map(double left, double top, double width, double height) =>
            new(MapX(left), MapY(top), Math.Max(0.01D, width * Scale), Math.Max(0.01D, height * Scale));
    }

    private readonly record struct EditableBounds(double Left, double Top, double Width, double Height) {
        internal EditableBounds SwapDimensionsAroundCenter() => new(
            Left + (Width - Height) / 2D,
            Top + (Height - Width) / 2D,
            Height,
            Width);

        internal EditableBounds Inflate(double amount) => new(Left - amount, Top - amount, Width + amount * 2D, Height + amount * 2D);

        internal EditableBounds Union(EditableBounds other) {
            double left = Math.Min(Left, other.Left), top = Math.Min(Top, other.Top);
            return new(left, top, Math.Max(Left + Width, other.Left + other.Width) - left, Math.Max(Top + Height, other.Top + other.Height) - top);
        }

        internal double OverlapFractionOf(EditableBounds candidate) {
            double width = Math.Min(Left + Width, candidate.Left + candidate.Width) - Math.Max(Left, candidate.Left);
            double height = Math.Min(Top + Height, candidate.Top + candidate.Height) - Math.Max(Top, candidate.Top);
            double area = Math.Max(0.0001D, candidate.Width * candidate.Height);
            return width <= 0D || height <= 0D ? 0D : width * height / area;
        }

        internal bool ContainsCenterOf(EditableBounds candidate) {
            double x = candidate.Left + candidate.Width / 2D;
            double y = candidate.Top + candidate.Height / 2D;
            return x >= Left && x <= Left + Width && y >= Top && y <= Top + Height;
        }
    }
}
