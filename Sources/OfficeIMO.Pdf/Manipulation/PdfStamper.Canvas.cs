namespace OfficeIMO.Pdf;

internal static partial class PdfStamper {
    internal static byte[] StampCanvas(
        byte[] pdf,
        Action<PdfPageCanvas, PdfStampPageContext> build,
        PdfCanvasStampOptions? options = null,
        PdfLoadOptions? readOptions = null) {
        return StampCanvas(pdf, build, out _, options, readOptions);
    }

    internal static byte[] StampCanvas(
        byte[] pdf,
        Action<PdfPageCanvas, PdfStampPageContext> build,
        out PdfGeneratedOutputGrowth generatedGrowth,
        PdfCanvasStampOptions? options = null,
        PdfLoadOptions? readOptions = null,
        Action<PdfFileVersion>? captureFileVersion = null) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(build, nameof(build));
        PdfCanvasStampOptions effective = options ?? new PdfCanvasStampOptions();
        var cancellationToken = effective.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        PdfCreateOptions? renderingOptions = effective.RenderingOptionsSnapshot;
        if (renderingOptions is not null && renderingOptions.TaggedStructureMode != PdfTaggedStructureMode.None) {
            throw new NotSupportedException("Existing-page canvas stamping is visual-only and cannot preserve a generated tagged structure tree. Use untagged rendering options or a document authoring path that owns the target structure tree.");
        }
        PdfCreateOptions? canvasRenderingOptions = renderingOptions?.CloneForCanvasStampRendering();
        _ = PdfMutationPlanner.RequireFullRewrite(pdf, PdfMutationOperation.ModifyPageContent, readOptions, cancellationToken: cancellationToken);

        PdfReadDocument target = PdfReadDocument.Open(pdf, readOptions, cancellationToken);
        if (target.Pages.Count == 0) {
            throw new ArgumentException("PDF does not contain any pages.", nameof(pdf));
        }

        IReadOnlyList<int> selectedPages = effective.TargetPages?.Resolve(target.Pages.Count) ??
            Enumerable.Range(1, target.Pages.Count).ToArray();
        var requests = new List<PageStampRequest>(selectedPages.Count);
        int maximumGeneratedPageBytes = 0;
        long totalGeneratedBytes = 0L;
        for (int selectedIndex = 0; selectedIndex < selectedPages.Count; selectedIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            int pageNumber = selectedPages[selectedIndex];
            PdfReadPage page = target.Pages[pageNumber - 1];
            (double width, double height, _) = page.GetImportGeometry();
            var context = new PdfStampPageContext(pageNumber, target.Pages.Count, width, height, page.RotationDegrees);
            var canvas = new PdfPageCanvas();
            build(canvas, context);
            cancellationToken.ThrowIfCancellationRequested();
            // A callback can leave a page as it is, such as a cover without a page number.
            if (canvas.Items.Count == 0) continue;
            RejectNonVisualCanvasItems(canvas.Items);

            PdfCreateOptions overlayOptions = canvasRenderingOptions?.Clone() ?? new PdfCreateOptions();
            overlayOptions.PageWidth = global::OfficeIMO.OfficeLength.Points(width);
            overlayOptions.PageHeight = global::OfficeIMO.OfficeLength.Points(height);
            overlayOptions.MarginLeft = global::OfficeIMO.OfficeLength.Points(0D);
            overlayOptions.MarginTop = global::OfficeIMO.OfficeLength.Points(0D);
            overlayOptions.MarginRight = global::OfficeIMO.OfficeLength.Points(0D);
            overlayOptions.MarginBottom = global::OfficeIMO.OfficeLength.Points(0D);
            overlayOptions.Encryption = null;
            byte[] overlay = PdfDocument.CreateForImportedLayout(overlayOptions)
                .Canvas(generatedCanvas => CopyCanvasItems(canvas, generatedCanvas))
                .SerializeBytes(cancellationToken);
            int generatedPageBytes = overlay.Length > int.MaxValue - 1024 ? int.MaxValue : overlay.Length + 1024;
            maximumGeneratedPageBytes = Math.Max(maximumGeneratedPageBytes, generatedPageBytes);
            totalGeneratedBytes = totalGeneratedBytes > long.MaxValue - generatedPageBytes
                ? long.MaxValue
                : totalGeneratedBytes + generatedPageBytes;
            var pageOptions = new PdfPageOverlayOptions {
                CancellationToken = cancellationToken,
                ContentIdentifier = effective.ContentIdentifier,
                WatermarkSettings = effective.WatermarkSettings,
                TargetPages = OfficePageSelector.Parse(pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                Fit = PdfPageOverlayFit.Stretch,
                X = 0D,
                Y = 0D,
                Width = width,
                Height = height,
                Opacity = effective.Opacity,
                BehindContent = effective.BehindContent
            };
            requests.Add(new PageStampRequest(overlay, pageOptions));
        }

        generatedGrowth = new PdfGeneratedOutputGrowth(
            minimumRawStreamBytes: maximumGeneratedPageBytes,
            minimumDecodedStreamBytes: maximumGeneratedPageBytes,
            additionalTotalDecodedStreamBytes: totalGeneratedBytes,
            additionalPageContentBytes: maximumGeneratedPageBytes,
            additionalRetainedContentBytes: totalGeneratedBytes,
            additionalDecodedTextCharacters: maximumGeneratedPageBytes,
            minimumObjectCharacters: maximumGeneratedPageBytes,
            minimumTokensPerObject: maximumGeneratedPageBytes,
            minimumObjectNestingDepth: 16,
            additionalContentOperations: maximumGeneratedPageBytes,
            additionalContentOperands: maximumGeneratedPageBytes,
            additionalContentNestingDepth: maximumGeneratedPageBytes == 0 ? 0 : 1,
            additionalPrintProductionContexts: selectedPages.Count,
            additionalPrintProductionOperations: totalGeneratedBytes >= int.MaxValue / 2L
                ? int.MaxValue : (int)(totalGeneratedBytes * 2L));
        return requests.Count == 0 ? pdf : StampPageSetCore(pdf, requests, readOptions, captureFileVersion: captureFileVersion, cancellationToken: cancellationToken);
    }

    private static void CopyCanvasItems(PdfPageCanvas source, PdfPageCanvas target) {
        target.AddItems(source.Items);
    }

    private static void RejectNonVisualCanvasItems(IReadOnlyList<PdfCanvasItem> items) {
        for (int i = 0; i < items.Count; i++) {
            PdfCanvasItem item = items[i];
            if (item is PdfCanvasTextAnnotationItem || item is PdfCanvasFreeTextAnnotationItem || item is PdfCanvasHighlightAnnotationItem || item is PdfCanvasFormFieldItem) {
                throw new NotSupportedException("Existing-page canvas stamping accepts visual content only. Use the annotation editor for interactive annotations.");
            }

            if (item is PdfCanvasOutlineItem) {
                throw new NotSupportedException("Existing-page canvas stamping accepts visual content only. Use the bookmark editor for document outlines.");
            }

            if (HasInteractiveMetadata(item)) {
                throw new NotSupportedException("Existing-page canvas stamping accepts visual content only. Links, named destinations, and form controls require their dedicated document editors.");
            }

            if (item is PdfCanvasFigureItem || item is PdfCanvasStructureItem) {
                throw new NotSupportedException("Existing-page canvas stamping is visual-only and cannot preserve canvas figure or structure-tree semantics. Use ordinary visual canvas items or a document authoring path that owns the target structure tree.");
            }

            if (item is PdfCanvasClipItem clip) {
                RejectNonVisualCanvasItems(clip.Items);
            } else if (item is PdfCanvasEffectItem effect) {
                RejectNonVisualCanvasItems(effect.Items);
            } else if (item is PdfCanvasActualTextItem actualText) {
                RejectNonVisualCanvasItems(actualText.Items);
            }
        }
    }

    private static bool HasInteractiveMetadata(PdfCanvasItem item) {
        if (item is PdfCanvasTextItem text) return HasInteractiveTextRuns(text.Runs);
        if (item is PdfCanvasTextBoxItem textBox) return HasInteractiveTextRuns(textBox.Runs);
        if (item is PdfCanvasShapeItem shape) return shape.Block.LinkUri != null;
        if (item is PdfCanvasDrawingItem drawing) return drawing.Block.LinkUri != null;
        if (item is PdfCanvasImageItem image) return image.Block.LinkUri != null;
        if (item is not PdfCanvasTableItem table) return false;

        for (int rowIndex = 0; rowIndex < table.Block.Cells.Count; rowIndex++) {
            IReadOnlyList<PdfTableCell> row = table.Block.Cells[rowIndex];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                PdfTableCell cell = row[cellIndex];
                if (cell.LinkUri != null || cell.LinkDestinationName != null || cell.NamedDestinationName != null ||
                    cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0 ||
                    HasInteractiveTextRuns(cell.Runs) ||
                    cell.Images.Any(static cellImage => cellImage.LinkUri != null) ||
                    cell.Paragraphs.Any(static paragraph => HasInteractiveTextRuns(paragraph.Runs))) {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool HasInteractiveTextRuns(IReadOnlyList<PdfTextRun> runs) {
        for (int i = 0; i < runs.Count; i++) {
            if (runs[i].LinkUri != null || runs[i].LinkDestinationName != null) return true;
        }

        return false;
    }
}
