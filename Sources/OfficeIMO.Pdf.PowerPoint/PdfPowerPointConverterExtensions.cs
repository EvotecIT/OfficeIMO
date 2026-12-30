using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

/// <summary>Converts PDF pages and editable content into PowerPoint presentations.</summary>
public static partial class PdfPowerPointConverterExtensions {


    /// <summary>Converts an opened PDF into a PowerPoint presentation with conversion diagnostics.</summary>
    internal static PdfPowerPointConversionResult ConvertToPowerPointWithEvidence(
        this PdfCore.PdfDocument document,
        PdfPowerPointExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
        ConvertOpenedPdf(document, options, cancellationToken);

    private static PdfPowerPointConversionResult ConvertOpenedPdf(
        PdfCore.PdfDocument document,
        PdfPowerPointExportOptions? options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        PdfPowerPointExportOptions operation = PdfPowerPointExportOptions.CreateEffective(options);
        operation.CancellationToken = cancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        PowerPointPdfImportMode mode = operation.Mode == PowerPointPdfImportMode.Auto
            ? PowerPointPdfImportMode.EditableContent
            : operation.Mode;
        if (mode == PowerPointPdfImportMode.EditableTables) {
            PdfCore.PdfDocumentReadResult logical = ReadBoundedLogicalDocument(document, operation, cancellationToken);
            return ConvertLogicalResult(logical, operation, applyPageSelection: false, cancellationToken);
        }

        if (mode == PowerPointPdfImportMode.HybridVisualAndEditableTables) {
            return ImportHybridPages(document, operation, cancellationToken);
        }

        if (mode == PowerPointPdfImportMode.EditableContent) {
            return ImportEditableContent(document, operation, cancellationToken);
        }

        return ImportVisualPages(document, operation, cancellationToken);
    }

    private static PdfCore.PdfDocumentReadResult ReadBoundedLogicalDocument(
        PdfCore.PdfDocument document,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int pageCount = document.Inspect(cancellationToken).PageCount;
        int selectedPageCount = options.ReadOptions.PageSelector?.Resolve(pageCount).Count ?? pageCount;
        cancellationToken.ThrowIfCancellationRequested();
        if (selectedPageCount > options.MaxPages) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxPages", options.MaxPages, message: $"PDF import page count {selectedPageCount} exceeded the configured limit of {options.MaxPages}.");
        }

        PdfCore.PdfDocumentReadResult logical = document.Read(options.ReadOptions, cancellationToken);
        ValidateLogicalPageCount(logical, options);
        PdfCore.PdfLogicalContentProjection.RequireComplete(logical, cancellationToken);
        return logical;
    }

    private static void ValidateLogicalPageCount(
        PdfCore.PdfDocumentReadResult logical,
        PdfPowerPointExportOptions options) {
        if (logical.Pages.Count > options.MaxPages) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxPages", options.MaxPages, message: $"PDF import page count {logical.Pages.Count} exceeded the configured limit of {options.MaxPages}.");
        }
    }















    /// <summary>Imports logical PDF tables into an editable PowerPoint presentation plus an explicit table-scope report.</summary>
    internal static PdfPowerPointConversionResult ConvertToPowerPointWithEvidence(
        this PdfCore.PdfDocumentReadResult document,
        PdfPowerPointExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfPowerPointExportOptions operation = PdfPowerPointExportOptions.CreateEffective(options);
        operation.CancellationToken = cancellationToken;
        return ConvertLogicalResult(
            document,
            operation,
            applyPageSelection: true,
            cancellationToken);
    }

    private static PdfPowerPointConversionResult ConvertLogicalResult(
        PdfCore.PdfDocumentReadResult document,
        PdfPowerPointExportOptions operation,
        bool applyPageSelection,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        PdfCore.PdfDocumentReadResult selected = applyPageSelection
            ? document.ProjectPages(
                operation.ReadOptions.PageSelector,
                nameof(PdfPowerPointExportOptions.ReadOptions),
                cancellationToken)
            : document;
        PdfCore.PdfLogicalContentProjection.RequireComplete(selected, cancellationToken);
        if (operation.Mode == PowerPointPdfImportMode.EditableContent) {
            ValidateLogicalPageCount(selected, operation);
            return ImportEditableContent(selected, operation, cancellationToken);
        }
        if (operation.Mode != PowerPointPdfImportMode.EditableTables && operation.Mode != PowerPointPdfImportMode.Auto) {
            throw new InvalidOperationException(
                "The logical PDF model supports Auto (resolved to editable tables), EditableTables, or EditableContent. " +
                "Visual and hybrid projections require the opened PdfDocument and its original rendered page content.");
        }
        ValidateLogicalPageCount(selected, operation);
        using var presentationOwner = new PresentationConstructionScope();
        PptCore.PowerPointDocument presentation = presentationOwner.Value;
        IReadOnlyList<PdfPowerPointTableImportEntry> entries = ImportTables(selected, presentation, operation, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfCore.PdfTableExtractionScopeReport sourceScope = PdfCore.PdfLogicalTableAnalysis.AnalyzeExtractionScope(selected);
        return presentationOwner.Release(
            new PdfPowerPointConversionResult(presentation, new PdfPowerPointConversionReport(entries, sourceScope, selected.Pages)));
    }







    private static IReadOnlyList<PdfPowerPointTableImportEntry> ImportTables(
        PdfCore.PdfDocumentReadResult document,
        PptCore.PowerPointDocument presentation,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<PdfCore.PdfLogicalTableContinuationGroup> tables = PdfCore.PdfLogicalTableContinuations.Group(
            document,
            options.CreateTableContinuation(),
            cancellationToken);
        if (tables.Count == 0) {
            AddEmptyPresentationSlide(presentation, options);
            return Array.Empty<PdfPowerPointTableImportEntry>();
        }

        var results = new List<PdfPowerPointTableImportEntry>(tables.Count);
        for (int i = 0; i < tables.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfLogicalTableContinuationGroup continuation = tables[i];
            PdfCore.PdfLogicalTableExtraction extraction = continuation.Primary;
            PdfCore.PdfLogicalTableData data = continuation.Data;
            bool headerRowIncluded = options.IncludeColumnHeaderRows && HasHeaderRow(data);
            List<TableSegment> segments = BuildTableSegments(data, options, cancellationToken);
            for (int segmentIndex = 0; segmentIndex < segments.Count; segmentIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                TableSegment segment = segments[segmentIndex];
                int tableRowCount = segment.RowCount + (headerRowIncluded ? 1 : 0);
                if (tableRowCount <= 0) {
                    continue;
                }

                int slideIndex = presentation.Slides.Count == 1 && results.Count == 0 ? 0 : presentation.Slides.Count;
                PptCore.PowerPointSlide slide = presentation.AddSlide();

                if (options.IncludeSourceTitles) {
                    slide.AddTitle(BuildTitle(extraction, segmentIndex, segments.Count));
                }

                PptCore.PowerPointTable table = slide.AddTableAt(tableRowCount, segment.ColumnCount, options.TableLeft, options.TableTop, options.TableWidth, options.TableHeight);
                table.ApplyStyle(ResolveReconstructedTableStyle(options.TableStyle));
                PopulateTable(table, extraction.Table, data, segment, headerRowIncluded, options, cancellationToken);

                results.Add(new PdfPowerPointTableImportEntry(
                    extraction.PageIndex,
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
                    headerRowIncluded,
                    continuation.Segments.Select(static segment => segment.PageNumber).ToArray(),
                    continuation.Segments.Count,
                    continuation.SuppressedRepeatedHeaderRows,
                    continuation.AdditionalHeaderRowCount));
            }
        }

        if (results.Count == 0) {
            AddEmptyPresentationSlide(presentation, options);
        }

        return results.AsReadOnly();
    }

    private static PdfPowerPointConversionResult ImportVisualPages(
        PdfCore.PdfDocument document,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        IReadOnlyList<PdfCore.PdfPageRenderResult> rendered = RenderPages(document, options, cancellationToken);
        using var presentationOwner = new PresentationConstructionScope();
        PptCore.PowerPointDocument presentation = presentationOwner.Value;
        ConfigureSlideSize(presentation, rendered);

        var entries = new List<PdfPowerPointVisualPageEntry>(rendered.Count);
        for (int i = 0; i < rendered.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointSlide slide = presentation.AddSlide();
            AddVisualPage(presentation, slide, rendered[i]);
            entries.Add(new PdfPowerPointVisualPageEntry(rendered[i], i));
        }

        if (rendered.Count == 0) {
            PptCore.PowerPointSlide slide = presentation.AddSlide();
            slide.AddTitle("PDF");
            slide.AddTextBox("No PDF pages were selected.");
        }

        PdfCore.PdfDocumentInfo sourceInfo = document.InspectSelectedPages(
            entries.Select(static page => page.PageNumber).ToArray(), cancellationToken);
        PdfCore.PdfOptionalContentUsageSummary optionalContentUsage = document.InspectPagesForOptionalContentUsage(
            entries.Select(static page => page.PageNumber).ToArray(), cancellationToken);
        return presentationOwner.Release(
            new PdfPowerPointConversionResult(presentation, new PdfPowerPointConversionReport(entries, sourceInfo, optionalContentUsage)));
    }

    private static PdfPowerPointConversionResult ImportHybridPages(
        PdfCore.PdfDocument document,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        PdfCore.PdfDocumentReadResult logical = ReadBoundedLogicalDocument(document, options, cancellationToken);
        IReadOnlyList<PdfCore.PdfPageRenderResult> rendered = RenderPages(document, options, cancellationToken);
        using var presentationOwner = new PresentationConstructionScope();
        PptCore.PowerPointDocument presentation = presentationOwner.Value;
        ConfigureSlideSize(presentation, rendered);
        var visualEntries = new List<PdfPowerPointVisualPageEntry>(rendered.Count);
        var tableEntries = new List<PdfPowerPointTableImportEntry>();
        long embeddedVisualBytes = 0;
        Dictionary<int, IReadOnlyList<PdfCore.PdfLogicalTableExtraction>> tablesByPage =
            PdfCore.PdfLogicalTableAnalysis.ExtractTables(logical, options.MaxRows ?? 0, cancellationToken)
                .GroupBy(static extraction => extraction.PageIndex)
                .ToDictionary(
                    static group => group.Key,
                    static group => (IReadOnlyList<PdfCore.PdfLogicalTableExtraction>)group.ToArray());

        for (int pageIndex = 0; pageIndex < rendered.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfPageRenderResult render = rendered[pageIndex];
            PdfCore.PdfLogicalPage? page = pageIndex < logical.Pages.Count ? logical.Pages[pageIndex] : null;
            IReadOnlyList<PdfCore.PdfLogicalTableExtraction> tables =
                tablesByPage.TryGetValue(pageIndex, out IReadOnlyList<PdfCore.PdfLogicalTableExtraction>? pageTables)
                    ? pageTables
                    : Array.Empty<PdfCore.PdfLogicalTableExtraction>();
            bool addedTableSlide = false;
            for (int tableIndex = 0; tableIndex < tables.Count; tableIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfLogicalTableExtraction extraction = tables[tableIndex];
                PdfCore.PdfLogicalTableData data = extraction.Data;
                if (data.Columns.Count <= 0) continue;
                List<TableSegment> segments = BuildTableSegments(data, options, cancellationToken);
                for (int segmentIndex = 0; segmentIndex < segments.Count; segmentIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    TableSegment segment = segments[segmentIndex];
                    bool headerRowIncluded = options.IncludeColumnHeaderRows
                        && HasSourceHeaderRow(data);
                    int rowCount = segment.RowCount + (headerRowIncluded ? 1 : 0);
                    if (rowCount <= 0 || segment.ColumnCount <= 0) continue;

                    int slideIndex = presentation.Slides.Count;
                    PptCore.PowerPointSlide slide = presentation.AddSlide();
                    AddHybridVisualPage(presentation, slide, render, options.MaxOutputBytes, ref embeddedVisualBytes);
                    visualEntries.Add(new PdfPowerPointVisualPageEntry(render, slideIndex));
                    bool separateRepeatedHeader = headerRowIncluded && segment.RowStartIndex > 0;
                    if (separateRepeatedHeader) {
                        AddHybridTableOverlay(
                            presentation,
                            slide,
                            render,
                            page!,
                            extraction.Table,
                            data,
                            new TableSegment(0, 0, segment.ColumnStartIndex, segment.ColumnCount),
                            headerRowIncluded: true,
                            options,
                            cancellationToken);
                    }
                    AddHybridTableOverlay(
                        presentation,
                        slide,
                        render,
                        page!,
                        extraction.Table,
                        data,
                        segment,
                        headerRowIncluded && !separateRepeatedHeader,
                        options,
                        cancellationToken);
                    tableEntries.Add(new PdfPowerPointTableImportEntry(
                        extraction.PageIndex,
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
                    addedTableSlide = true;
                }
            }

            if (!addedTableSlide) {
                int slideIndex = presentation.Slides.Count;
                PptCore.PowerPointSlide slide = presentation.AddSlide();
                AddHybridVisualPage(presentation, slide, render, options.MaxOutputBytes, ref embeddedVisualBytes);
                visualEntries.Add(new PdfPowerPointVisualPageEntry(render, slideIndex));
            }
        }

        if (rendered.Count == 0) {
            PptCore.PowerPointSlide slide = presentation.AddSlide();
            slide.AddTitle("PDF");
            slide.AddTextBox("No PDF pages were selected.");
        }

        PdfCore.PdfTableExtractionScopeReport scope = PdfCore.PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);
        var failedPageNumbers = new HashSet<int>(
            visualEntries
                .Where(static entry => !entry.Succeeded)
                .Select(static entry => entry.PageNumber));
        PdfCore.PdfLogicalPage[] failedPages = logical.Pages
            .Where(page => failedPageNumbers.Contains(page.PageNumber))
            .ToArray();
        PdfCore.PdfTableExtractionScopeReport failedVisualScope =
            PdfCore.PdfLogicalTableAnalysis.AnalyzeExtractionScope(failedPages);
        return presentationOwner.Release(new PdfPowerPointConversionResult(
            presentation,
            new PdfPowerPointConversionReport(tableEntries, visualEntries, scope, failedVisualScope, logical.Pages)));
    }

    private static void AddHybridTableOverlay(
        PptCore.PowerPointDocument presentation,
        PptCore.PowerPointSlide slide,
        PdfCore.PdfPageRenderResult render,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable sourceTable,
        PdfCore.PdfLogicalTableData data,
        TableSegment segment,
        bool headerRowIncluded,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int rowCount = segment.RowCount + (headerRowIncluded ? 1 : 0);
        if (rowCount <= 0 || segment.ColumnCount <= 0) return;
        (long left, long top, long width, long height) = GetHybridTableBounds(
            render,
            page,
            sourceTable,
            data,
            segment,
            headerRowIncluded,
            presentation.SlideSize.Width.ToPoints(),
            presentation.SlideSize.Height.ToPoints());
        PptCore.PowerPointTable table = slide.AddTableAt(rowCount, segment.ColumnCount, global::OfficeIMO.OfficeLength.Emus(left), global::OfficeIMO.OfficeLength.Emus(top), global::OfficeIMO.OfficeLength.Emus(width), global::OfficeIMO.OfficeLength.Emus(height));
        table.ApplyStyle(ResolveReconstructedTableStyle(options.TableStyle));
        PopulateTable(table, sourceTable, data, segment, headerRowIncluded, options, cancellationToken);
        // The overlay sits on the rendered page: size its text like the source and paint unfilled cells white so
        // the editable text replaces, rather than doubles, the rendered table.
        (double pageWidth, double pageHeight) = page.GetVisualPageSize();
        double scale = Math.Min(
            presentation.SlideSize.Width.ToPoints() / Math.Max(1D, pageWidth),
            presentation.SlideSize.Height.ToPoints() / Math.Max(1D, pageHeight));
        ApplyEditableTableTypography(table, page, sourceTable, scale, isContinuation: false, cancellationToken);
        for (int rowIndex = 0; rowIndex < table.RowCount; rowIndex++) {
            for (int columnIndex = 0; columnIndex < table.ColumnCount; columnIndex++) {
                PptCore.PowerPointTableCell cell = table.GetCell(rowIndex, columnIndex);
                if (!cell.FillColor.HasValue) cell.FillColor = OfficeColor.White;
            }
        }
    }

    private static IReadOnlyList<PdfCore.PdfPageRenderResult> RenderPages(
        PdfCore.PdfDocument document,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        PdfCore.PdfImageExportOptions renderOptions = options.PageImages.Clone();
        renderOptions.PageSelector = options.ReadOptions.PageSelector;
        renderOptions.MaxOutputs = options.MaxPages;
        return document.Render.Pages(renderOptions, cancellationToken);
    }

    private static void ConfigureSlideSize(
        PptCore.PowerPointDocument presentation,
        IReadOnlyList<PdfCore.PdfPageRenderResult> rendered) {
        PdfCore.PdfPageRenderResult? reference = rendered.FirstOrDefault(static page => page.Succeeded);
        if (reference != null) {
            const double maximumSlideDimensionPoints = 720D;
            double width = reference.Width >= reference.Height
                ? maximumSlideDimensionPoints
                : maximumSlideDimensionPoints * reference.Width / Math.Max(1D, reference.Height);
            double height = reference.Height >= reference.Width
                ? maximumSlideDimensionPoints
                : maximumSlideDimensionPoints * reference.Height / Math.Max(1D, reference.Width);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(width),OfficeIMO.OfficeLength.Points(height));
        }
    }

    private static void AddVisualPage(
        PptCore.PowerPointDocument presentation,
        PptCore.PowerPointSlide slide,
        PdfCore.PdfPageRenderResult page) {
        byte[]? bytes = page.Bytes;
        if (bytes != null && page.Width > 0 && page.Height > 0) {
            VisualPagePlacement placement = GetVisualPagePlacement(
                page,
                presentation.SlideSize.Width.ToPoints(),
                presentation.SlideSize.Height.ToPoints());
            using var image = new MemoryStream(bytes, writable: false);
            PptCore.PowerPointImage picture = slide.AddImage(image,
                OfficeLength.Points(placement.Left), OfficeLength.Points(placement.Top),
                OfficeLength.Points(placement.Width), OfficeLength.Points(placement.Height));
            picture.Bounds = new OfficeIMO.OfficeRect(OfficeLength.Points(placement.Left),
                OfficeLength.Points(placement.Top), OfficeLength.Points(placement.Width), OfficeLength.Points(placement.Height));
        } else {
            slide.AddTitle("PDF page " + page.PageNumber.ToString(CultureInfo.InvariantCulture));
            slide.AddTextBox("This page could not be rendered by the managed PDF renderer.");
        }
    }

    private static void AddHybridVisualPage(
        PptCore.PowerPointDocument presentation,
        PptCore.PowerPointSlide slide,
        PdfCore.PdfPageRenderResult page,
        long maximumBytes,
        ref long embeddedBytes) {
        byte[]? bytes = page.Bytes;
        if (bytes != null) {
            long next = embeddedBytes > maximumBytes - bytes.LongLength
                ? long.MaxValue
                : embeddedBytes + bytes.LongLength;
            if (next > maximumBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", maximumBytes, message: "Hybrid PDF visual backgrounds exceed the configured aggregate output byte limit of " +
                    maximumBytes.ToString(CultureInfo.InvariantCulture) + ".");
            }
            embeddedBytes = next;
        }
        AddVisualPage(presentation, slide, page);
    }

    private static (long Left, long Top, long Width, long Height) GetHybridTableBounds(
        PdfCore.PdfPageRenderResult render,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable table,
        PdfCore.PdfLogicalTableData data,
        TableSegment segment,
        bool headerRowIncluded,
        double slideWidthPoints,
        double slideHeightPoints) {
        const double emusPerPoint = 12700D;
        (double Width, double Height) visualPageSize = page.GetVisualPageSize();
        VisualPagePlacement placement = render.Width > 0 && render.Height > 0
            ? GetVisualPagePlacement(render.Width, render.Height, slideWidthPoints, slideHeightPoints)
            : GetVisualPagePlacement(visualPageSize.Width, visualPageSize.Height, slideWidthPoints, slideHeightPoints);
        int firstColumn = Math.Min(segment.ColumnStartIndex, Math.Max(0, table.Columns.Count - 1));
        int lastColumn = Math.Min(table.Columns.Count, segment.ColumnStartIndex + segment.ColumnCount) - 1;
        int sourceRowCount = Math.Max(1, table.Rows.Count);
        bool sourceHeaderIncluded = headerRowIncluded && data.Structure.HasHeaderRow;
        int bodySourceRowStart = Math.Min(
            sourceRowCount - 1,
            data.Structure.BodyStartRowIndex + segment.RowStartIndex);
        int sourceRowStart = sourceHeaderIncluded ? 0 : bodySourceRowStart;
        int sourceRows = sourceHeaderIncluded
            ? Math.Max(1, Math.Min(sourceRowCount, bodySourceRowStart + segment.RowCount))
            : Math.Max(1, segment.RowCount);
        PdfCore.PdfVisualBounds visualBounds;
        if (table.CoordinateSpace == PdfCore.PdfTableCoordinateSpace.VisualTopLeft && lastColumn >= firstColumn) {
            visualBounds = GetVisualSegmentBounds(page, table, firstColumn, lastColumn, (double)sourceRowStart / sourceRowCount,
                Math.Min(1D, (double)(sourceRowStart + sourceRows) / sourceRowCount));
        } else {
            double leftPoints = table.Columns.Count == 0 ? 0D : table.Columns[firstColumn].From;
            double rightPoints = lastColumn < firstColumn ? page.Width : table.Columns[lastColumn].To;
            double sourceRowHeight = Math.Max(0D, table.YTop - table.YBottom) / sourceRowCount;
            double sourceTop = table.YTop - sourceRowStart * sourceRowHeight;
            double sourceBottom = Math.Max(table.YBottom, sourceTop - sourceRows * sourceRowHeight);
            visualBounds = page.TransformBoundsToVisual(leftPoints, sourceBottom, rightPoints, sourceTop);
        }
        double widthPoints = Math.Max(1D, visualBounds.Width);
        double heightPoints = Math.Max(1D, visualBounds.Height);
        double xScale = placement.Width / Math.Max(1D, visualPageSize.Width);
        double yScale = placement.Height / Math.Max(1D, visualPageSize.Height);
        return (
            (long)Math.Round((placement.Left + visualBounds.Left * xScale) * emusPerPoint),
            (long)Math.Round((placement.Top + visualBounds.Top * yScale) * emusPerPoint),
            (long)Math.Round(Math.Min(placement.Width, widthPoints * xScale) * emusPerPoint),
            (long)Math.Round(Math.Min(placement.Height, heightPoints * yScale) * emusPerPoint));
    }

    /// <summary>
    /// The part of a table with visual bounds that holds the given columns and share of its rows. The rows follow each
    /// other a quarter turn clockwise from the direction of the text. The columns do not tell that direction: those of
    /// a right-to-left table are in reverse order.
    /// </summary>
    private static PdfCore.PdfVisualBounds GetVisualSegmentBounds(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable table,
        int firstColumn, int lastColumn, double rowsFrom, double rowsTo) {
        PdfCore.PdfVisualBounds first = GetColumnBounds(firstColumn), last = GetColumnBounds(lastColumn);
        double left = Math.Min(first.Left, last.Left), right = Math.Max(first.Right, last.Right);
        double top = Math.Min(first.Top, last.Top), bottom = Math.Max(first.Bottom, last.Bottom);
        double width = right - left, height = bottom - top;
        // Recognized tables are found in rows from top to bottom. Other lines keep their turn from before the page is turned.
        double turn = table.SourceKind == PdfCore.PdfLogicalContentSourceKind.Ocr || table.SourceLines.Count == 0
            ? 0D
            : (table.SourceLines[0].RotationDegrees - page.RotationDegrees) / 90D;
        return (((int)Math.Round(turn) % 4 + 4) % 4) switch {
            1 => new PdfCore.PdfVisualBounds(left + rowsFrom * width, top, left + rowsTo * width, bottom),
            2 => new PdfCore.PdfVisualBounds(left, bottom - rowsTo * height, right, bottom - rowsFrom * height),
            3 => new PdfCore.PdfVisualBounds(right - rowsTo * width, top, right - rowsFrom * width, bottom),
            _ => new PdfCore.PdfVisualBounds(left, top + rowsFrom * height, right, top + rowsTo * height)
        };

        PdfCore.PdfVisualBounds GetColumnBounds(int index) {
            PdfCore.PdfLogicalTableColumn column = table.Columns[index];
            return column.VisualBounds is PdfCore.PdfLogicalVisualBounds bounds
                ? new PdfCore.PdfVisualBounds(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom)
                : new PdfCore.PdfVisualBounds(column.From, Math.Min(table.YTop, table.YBottom), column.To, Math.Max(table.YTop, table.YBottom));
        }
    }

    private static VisualPagePlacement GetVisualPagePlacement(
        PdfCore.PdfPageRenderResult page,
        double slideWidthPoints,
        double slideHeightPoints) =>
        GetVisualPagePlacement(page.Width, page.Height, slideWidthPoints, slideHeightPoints);

    private static VisualPagePlacement GetVisualPagePlacement(
        double pageWidth,
        double pageHeight,
        double slideWidthPoints,
        double slideHeightPoints) {
        double safePageWidth = Math.Max(1D, pageWidth);
        double safePageHeight = Math.Max(1D, pageHeight);
        double scale = Math.Min(slideWidthPoints / safePageWidth, slideHeightPoints / safePageHeight);
        double width = safePageWidth * scale;
        double height = safePageHeight * scale;
        return new VisualPagePlacement(
            (slideWidthPoints - width) / 2D,
            (slideHeightPoints - height) / 2D,
            width,
            height);
    }

    private static void AddEmptyPresentationSlide(PptCore.PowerPointDocument presentation, PdfPowerPointExportOptions options) {
        PptCore.PowerPointSlide slide = presentation.AddSlide();
        string title = string.IsNullOrWhiteSpace(options.EmptyPresentationTitle)
            ? "PDF Tables"
            : options.EmptyPresentationTitle;
        string message = string.IsNullOrWhiteSpace(options.EmptyPresentationMessage)
            ? "No PDF tables detected."
            : options.EmptyPresentationMessage;

        slide.AddTitle(title);
        slide.AddTextBox(message);
    }

    private static bool HasHeaderRow(PdfCore.PdfLogicalTableData data) {
        return data.Columns.Count > 0
            && data.Structure.HasHeaderRow
            && data.Columns.Any(column => !string.IsNullOrWhiteSpace(column));
    }

    private static bool HasSourceHeaderRow(PdfCore.PdfLogicalTableData data) =>
        data.Structure.HasHeaderRow && HasHeaderRow(data);

    private static string BuildTitle(PdfCore.PdfLogicalTableExtraction extraction, int segmentIndex, int segmentCount) {
        string title = "PDF page "
            + extraction.PageNumber.ToString(CultureInfo.InvariantCulture)
            + ", table "
            + (extraction.TableIndex + 1).ToString(CultureInfo.InvariantCulture);
        return segmentCount > 1
            ? title + " (part " + (segmentIndex + 1).ToString(CultureInfo.InvariantCulture) + " of " + segmentCount.ToString(CultureInfo.InvariantCulture) + ")"
            : title;
    }

    private static List<TableSegment> BuildTableSegments(
        PdfCore.PdfLogicalTableData data,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        int sourceColumnCount = Math.Max(data.Columns.Count, 1);
        int columnLimit = options.MaxColumnsPerSlide is int maxColumns
            ? Math.Min(maxColumns, sourceColumnCount)
            : sourceColumnCount;
        int rowLimit = options.MaxRowsPerSlide is int maxRowsPerSlide
            ? Math.Min(maxRowsPerSlide, Math.Max(data.Rows.Count, 1))
            : Math.Max(data.Rows.Count, 1);

        var columnSegments = new List<TableRange>();
        for (int columnStart = 0; columnStart < sourceColumnCount; columnStart += columnLimit) {
            cancellationToken.ThrowIfCancellationRequested();
            columnSegments.Add(new TableRange(columnStart, Math.Min(columnLimit, sourceColumnCount - columnStart)));
        }

        var rowSegments = new List<TableRange>();
        if (data.Rows.Count == 0) {
            rowSegments.Add(new TableRange(0, 0));
        } else {
            for (int rowStart = 0; rowStart < data.Rows.Count; rowStart += rowLimit) {
                cancellationToken.ThrowIfCancellationRequested();
                rowSegments.Add(new TableRange(rowStart, Math.Min(rowLimit, data.Rows.Count - rowStart)));
            }
        }

        var segments = new List<TableSegment>(columnSegments.Count * rowSegments.Count);
        for (int rowIndex = 0; rowIndex < rowSegments.Count; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            TableRange row = rowSegments[rowIndex];
            for (int columnIndex = 0; columnIndex < columnSegments.Count; columnIndex++) {
                TableRange column = columnSegments[columnIndex];
                segments.Add(new TableSegment(row.StartIndex, row.Count, column.StartIndex, column.Count));
            }
        }

        return segments;
    }

    private static void PopulateTable(
        PptCore.PowerPointTable table,
        PdfCore.PdfLogicalTable sourceTable,
        PdfCore.PdfLogicalTableData data,
        TableSegment segment,
        bool headerRowIncluded,
        PdfPowerPointExportOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        table.FirstRow = headerRowIncluded;
        table.BandedRows = options.BandedRows;

        int rowOffset = headerRowIncluded ? 1 : 0;
        if (headerRowIncluded) {
            // A header sits over its figures, so it follows the column's numeric alignment.
            WriteRow(table, 0, data.Columns, segment.ColumnStartIndex, data, options.AlignNumericColumns, cancellationToken);
        }

        for (int rowIndex = 0; rowIndex < segment.RowCount; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            WriteRow(
                table,
                rowIndex + rowOffset,
                data.Rows[segment.RowStartIndex + rowIndex],
                segment.ColumnStartIndex,
                data,
                options.AlignNumericColumns,
                cancellationToken);
        }

        ApplySourceCellStyles(table, sourceTable, segment, headerRowIncluded, cancellationToken);
        ApplyTableSizing(table, sourceTable, segment, data);
        if (UsesNeutralGrid(options.TableStyle)) ApplyLightRules(table, cancellationToken);
    }

    // Light grey hairlines: the source rules are rarely black, and a black grid dominates the reconstructed slide.
    private static readonly OfficeColor LightRuleColor = OfficeColor.Parse("C9CED6");
    private const double LightRuleWidthPoints = 0.5D;

    private static bool UsesNeutralGrid(PptCore.PowerPointTableStylePreset requested) =>
        string.Equals(ResolveReconstructedTableStyle(requested).StyleId, NeutralGridTableStyleId, StringComparison.OrdinalIgnoreCase);

    private static void ApplyLightRules(PptCore.PowerPointTable table, CancellationToken cancellationToken) {
        for (int rowIndex = 0; rowIndex < table.RowCount; rowIndex++) {
            for (int columnIndex = 0; columnIndex < table.ColumnCount; columnIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                table.GetCell(rowIndex, columnIndex).Borders(PptCore.PowerPointTableCellBorders.All, LightRuleColor, OfficeLength.Points(LightRuleWidthPoints));
            }
        }
    }

    // "No Style, Table Grid": thin rules and no theme fills, so reconstructed tables carry only the source styling.
    private const string NeutralGridTableStyleId = "{5940675A-B579-460E-94D1-54222C63F5DA}";

    /// <summary>
    /// The library default preset applies the theme's Medium Style 2, which recolours every reconstructed table.
    /// When the caller keeps that default, use a neutral grid and let the source cell styling show.
    /// </summary>
    internal static PptCore.PowerPointTableStylePreset ResolveReconstructedTableStyle(PptCore.PowerPointTableStylePreset requested) {
        PptCore.PowerPointTableStylePreset library = PptCore.PowerPointTableStylePreset.Default;
        bool isLibraryDefault = requested.StyleId == null &&
            requested.FirstRow == library.FirstRow && requested.LastRow == library.LastRow &&
            requested.FirstColumn == library.FirstColumn && requested.LastColumn == library.LastColumn &&
            requested.BandedRows == library.BandedRows && requested.BandedColumns == library.BandedColumns;
        return isLibraryDefault
            ? new PptCore.PowerPointTableStylePreset(NeutralGridTableStyleId, firstRow: true, bandedRows: false)
            : requested;
    }

    private static void ApplySourceCellStyles(
        PptCore.PowerPointTable table,
        PdfCore.PdfLogicalTable sourceTable,
        TableSegment segment,
        bool headerRowIncluded,
        CancellationToken cancellationToken) {
        IReadOnlyList<IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?>>? styles = sourceTable.CellStyles;
        if (styles == null) return;
        int bodySourceOffset = headerRowIncluded ? 1 : 0;
        for (int rowIndex = 0; rowIndex < table.RowCount; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            int sourceRow = headerRowIncluded && rowIndex == 0
                ? 0
                : bodySourceOffset + segment.RowStartIndex + rowIndex - (headerRowIncluded ? 1 : 0);
            if (sourceRow < 0 || sourceRow >= styles.Count) continue;
            IReadOnlyList<PdfCore.PdfLogicalTableCellStyle?> rowStyles = styles[sourceRow];
            for (int columnIndex = 0; columnIndex < table.ColumnCount; columnIndex++) {
                int sourceColumn = segment.ColumnStartIndex + columnIndex;
                PdfCore.PdfLogicalTableCellStyle? style = sourceColumn < rowStyles.Count ? rowStyles[sourceColumn] : null;
                if (style == null) continue;
                PptCore.PowerPointTableCell cell = table.GetCell(rowIndex, columnIndex);
                if (style.FillColor.HasValue) cell.FillColor = style.FillColor.Value;
                if (style.IsBold) cell.Bold = true;
                if (style.IsItalic) cell.Italic = true;
                if (style.TextColor.HasValue && style.TextColor.Value.A > 0) cell.Color = style.TextColor.Value;
                string? family = PdfCore.PdfFontFamilyNames.ToFamilyName(style.FontName);
                if (!string.IsNullOrWhiteSpace(family)) {
                    cell.FontFamily = family!.StartsWith("Helvetica", StringComparison.OrdinalIgnoreCase) ? "Arial" : family;
                }
            }
        }
    }

    private static void ApplyTableSizing(
        PptCore.PowerPointTable table,
        PdfCore.PdfLogicalTable sourceTable,
        TableSegment segment,
        PdfCore.PdfLogicalTableData? data = null) {
        if (TryGetColumnWidthRatios(sourceTable, segment, out double[] ratios)) {
            if (data != null) ratios = ApplyMinimumColumnWidths(table, ratios, data, segment);
            table.ColumnWidthsByRatio(ratios);
        } else {
            table.ColumnWidthsEvenly();
        }

        table.RowHeightsEvenly();
    }

    /// <summary>
    /// A source column sized to its glyphs ("#" holding "10") is too narrow once the cell has padding, and its
    /// figures wrap a digit per line. Each column keeps room for its longest word within the table frame.
    /// </summary>
    private static double[] ApplyMinimumColumnWidths(
        PptCore.PowerPointTable table,
        double[] ratios,
        PdfCore.PdfLogicalTableData data,
        TableSegment segment) {
        const double CharacterWidthPoints = 5.5D;
        const double PaddingPoints = 2D * EditableCellHorizontalPaddingPoints + 3D;
        double frameWidth = 0D;
        for (int columnIndex = 0; columnIndex < table.ColumnCount; columnIndex++) frameWidth += table.GetColumnWidth(columnIndex).ToPoints();
        double ratioTotal = ratios.Sum();
        if (frameWidth <= 0D || ratioTotal <= 0D || ratios.Length != table.ColumnCount) return ratios;
        var widths = new double[ratios.Length];
        for (int columnIndex = 0; columnIndex < ratios.Length; columnIndex++) {
            int sourceColumn = segment.ColumnStartIndex + columnIndex;
            int longest = sourceColumn < data.Columns.Count ? LongestWord(data.Columns[sourceColumn]) : 0;
            for (int rowIndex = 0; rowIndex < data.Rows.Count; rowIndex++) {
                IReadOnlyList<string> row = data.Rows[rowIndex];
                if (sourceColumn < row.Count) longest = Math.Max(longest, LongestWord(row[sourceColumn]));
            }
            double minimum = Math.Min(frameWidth * 0.3D, Math.Min(longest, 24) * CharacterWidthPoints + PaddingPoints);
            widths[columnIndex] = Math.Max(ratios[columnIndex] / ratioTotal * frameWidth, minimum);
        }
        return widths;
    }

    private static int LongestWord(string? text) {
        if (string.IsNullOrEmpty(text)) return 0;
        int longest = 0, current = 0;
        foreach (char value in text!) {
            if (char.IsWhiteSpace(value)) { current = 0; continue; }
            current++;
            if (current > longest) longest = current;
        }
        return longest;
    }

    private static bool TryGetColumnWidthRatios(
        PdfCore.PdfLogicalTable sourceTable,
        TableSegment segment,
        out double[] ratios) {
        ratios = Array.Empty<double>();
        if (segment.ColumnCount <= 0 ||
            sourceTable.Columns.Count < segment.ColumnStartIndex + segment.ColumnCount) {
            return false;
        }

        bool horizontalProgression = PdfCore.PdfTableColumnGeometry.HasHorizontalProgression(
            sourceTable.Columns,
            static column => column.VisualBounds,
            fallback: true);
        var values = new double[segment.ColumnCount];
        for (int columnIndex = 0; columnIndex < segment.ColumnCount; columnIndex++) {
            PdfCore.PdfLogicalTableColumn sourceColumn = sourceTable.Columns[segment.ColumnStartIndex + columnIndex];
            double width = PdfCore.PdfTableColumnGeometry.GetProgressionLength(sourceColumn, horizontalProgression);
            if (double.IsNaN(width) || double.IsInfinity(width) || width <= 0) {
                return false;
            }

            values[columnIndex] = width;
        }

        ratios = values;
        return true;
    }

    private static void WriteRow(
        PptCore.PowerPointTable table,
        int rowIndex,
        IReadOnlyList<string> values,
        int sourceColumnStartIndex,
        PdfCore.PdfLogicalTableData data,
        bool alignNumericColumns,
        CancellationToken cancellationToken) {
        for (int columnIndex = 0; columnIndex < table.ColumnCount; columnIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            int sourceColumnIndex = sourceColumnStartIndex + columnIndex;
            string value = sourceColumnIndex < values.Count ? values[sourceColumnIndex] : string.Empty;
            PptCore.PowerPointTableCell cell = table.GetCell(rowIndex, columnIndex);
            cell.Text = value ?? string.Empty;
            if (alignNumericColumns && data.IsNumericColumn(sourceColumnIndex)) {
                cell.HorizontalAlignment = OfficeIMO.OfficeAlignment.Right;
            }
        }
    }

    private readonly struct TableRange {
        public TableRange(int startIndex, int count) {
            StartIndex = startIndex;
            Count = count;
        }

        public int StartIndex { get; }

        public int Count { get; }
    }

    private readonly struct VisualPagePlacement {
        internal VisualPagePlacement(double left, double top, double width, double height) {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        internal double Left { get; }
        internal double Top { get; }
        internal double Width { get; }
        internal double Height { get; }
    }

    private sealed class PresentationConstructionScope : IDisposable {
        private bool _ownsPresentation = true;

        internal PptCore.PowerPointDocument Value { get; } = PptCore.PowerPointDocument.CreateForImport();

        internal PdfPowerPointConversionResult Release(PdfPowerPointConversionResult result) {
            _ownsPresentation = false;
            return result;
        }

        public void Dispose() {
            if (_ownsPresentation) Value.Dispose();
        }
    }

    private readonly struct TableSegment {
        public TableSegment(int rowStartIndex, int rowCount, int columnStartIndex, int columnCount) {
            RowStartIndex = rowStartIndex;
            RowCount = rowCount;
            ColumnStartIndex = columnStartIndex;
            ColumnCount = columnCount;
        }

        public int RowStartIndex { get; }

        public int RowCount { get; }

        public int ColumnStartIndex { get; }

        public int ColumnCount { get; }
    }
}
