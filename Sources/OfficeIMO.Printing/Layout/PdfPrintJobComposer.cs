using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>Builds the single PDF that preview and every transport share.</summary>
internal static class PdfPrintJobComposer {
    internal static PrintJob Compose(PdfDocument document, PrintLayoutOptions layout, PrintJobOptions options, string? sourcePath, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(layout);
        ArgumentNullException.ThrowIfNull(options);
        int maximumSheets = options.MaxSheets;
        long maximumBytes = options.MaxContentBytes, maximumPixels = options.MaxPixelsPerImage;
        double rasterDpi = options.RasterContentDpi;
        if (maximumSheets <= 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxSheets must be positive.");
        if (maximumBytes <= 0 || maximumBytes > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(options), "MaxContentBytes must be positive and below 2 GiB.");
        if (!OfficeRuntimeCompatibility.IsFinite(rasterDpi) || rasterDpi < 72 || rasterDpi > 600) throw new ArgumentOutOfRangeException(nameof(options), "RasterContentDpi must be between 72 and 600.");
        // The shared decoder bounds every raster that preview or delivery decodes.
        _ = new OfficeRasterDecodeOptions { MaxDecodedPixels = maximumPixels };
        PrintPlan plan = PrintPlan.Create(document, layout, token);
        if (plan.Sheets.Count > maximumSheets) throw new OfficeLimitExceededException("printing", "MaxSheets", maximumSheets, message: $"Print jobs are limited to {maximumSheets} sheets.");
        token.ThrowIfCancellationRequested();

        var diagnostics = new List<string>();
        byte[] source = document.GetBytesForOperation(token);
        PdfLoadOptions readOptions = document.ReadOptions;
        string? blocker = FindVectorBlocker(ref source, ref readOptions, document, plan, token);
        if (blocker is null) {
            try {
                byte[] vector = ComposeVector(source, readOptions, plan, maximumBytes, token);
                return new PrintJob(sourcePath, plan, vector, PrintContentKind.Vector, diagnostics, maximumPixels, maximumBytes);
            } catch (Exception error) when (error is NotSupportedException or PdfPermissionDeniedException) {
                blocker = error.Message;
            }
        }
        diagnostics.Add("print.raster-content: " + blocker + " Sheets are printed as raster images.");
        byte[] raster = ComposeRaster(document, plan, rasterDpi, maximumPixels, maximumBytes, diagnostics, token);
        return new PrintJob(sourcePath, plan, raster, PrintContentKind.Raster, diagnostics, maximumPixels, maximumBytes);
    }

    private static string? FindVectorBlocker(ref byte[] source, ref PdfLoadOptions readOptions, PdfDocument document, PrintPlan plan, CancellationToken token) {
        PdfDocumentPreflight preflight = PdfInspector.Preflight(source, readOptions, token);
        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        if (!PdfPermissionAuthorization.CanMutate(security, preflight.PermissionPolicy, PdfMutationOperation.ExtractPages))
            return "The source does not permit page import.";
        if (security.HasEncryption && !security.HasOwnerAuthorization && preflight.PermissionPolicy != PdfPermissionPolicy.IgnoreRestrictions &&
            security.AllowsHighQualityPrinting != true)
            return "The source permits only low-quality printing.";
        token.ThrowIfCancellationRequested();
        PdfDocumentInfo info = PdfInspector.Inspect(source, readOptions);
        if (info.HasOptionalContent) return "Vector sheets cannot preserve the source's optional-content visibility.";
        if (!HasPrintedAnnotations(info, plan.SelectedPages)) return null;
        // Imported pages carry content streams only, so printed annotation and form appearances are flattened first. Flattening paints
        // every visible annotation, so pages that also carry annotations marked not to print are rendered for printing instead.
        if (ScreenOnlyAnnotations(info, plan.SelectedPages).Any())
            return "Annotations marked not to print cannot be separated from printed annotations in vector content.";
        PdfDocument flattened;
        try {
            // Flatten a copy so the caller's document keeps its annotations and form fields.
            flattened = PdfDocument.LoadSnapshot(source, readOptions);
            flattened.FlattenInteractiveContent();
        } catch (Exception error) when (error is NotSupportedException or InvalidOperationException or PdfPermissionDeniedException) {
            return "Printed annotations could not be flattened: " + error.Message;
        }
        token.ThrowIfCancellationRequested();
        byte[] flattenedBytes = flattened.GetBytesForOperation(token);
        PdfLoadOptions flattenedOptions = flattened.ReadOptions;
        if (HasPrintedAnnotations(PdfInspector.Inspect(flattenedBytes, flattenedOptions), plan.SelectedPages))
            return "Some printed annotations have no flattenable appearance.";
        source = flattenedBytes;
        readOptions = flattenedOptions;
        return null;
    }

    internal static bool HasPrintedAnnotations(PdfDocumentInfo info, IReadOnlyList<int> pages) {
        foreach (int page in pages.Distinct()) {
            foreach (PdfAnnotation annotation in info.Pages[page - 1].Annotations) {
                if (annotation.Subtype is "Link" or "Popup" || !annotation.HasNormalAppearance) continue;
                int flags = annotation.Flags ?? 0;
                if ((flags & 4) != 0 && (flags & 2) == 0) return true; // Print set, Hidden clear.
            }
        }
        return false;
    }

    private const int InvisibleFlag = 1, HiddenFlag = 2, PrintFlag = 4, NoViewFlag = 32;

    /// <summary>Visible annotations without the Print flag that flattening would paint on the selected pages.</summary>
    private static IEnumerable<PdfAnnotation> ScreenOnlyAnnotations(PdfDocumentInfo info, IReadOnlyList<int> pages) {
        foreach (int page in pages.Distinct()) {
            foreach (PdfAnnotation annotation in info.Pages[page - 1].Annotations) {
                int flags = annotation.Flags ?? 0;
                if ((flags & PrintFlag) != 0 || (flags & (InvisibleFlag | HiddenFlag | NoViewFlag)) != 0) continue;
                // Links and popups without an appearance never paint.
                if (annotation.Subtype is "Link" or "Popup" && !annotation.HasNormalAppearance) continue;
                yield return annotation;
            }
        }
    }

    private static byte[] ComposeVector(byte[] source, PdfLoadOptions readOptions, PrintPlan plan, long maximumBytes, CancellationToken token) {
        PdfDocument blank = PdfDocument.Create(builder => {
            foreach (PrintSheet sheet in plan.Sheets)
                builder.Page(page => page.Size(sheet.PaperSize.Width, sheet.PaperSize.Height).Margin(OfficeLength.Zero));
        });
        byte[] sheets = blank.ToBytes();
        token.ThrowIfCancellationRequested();
        var overlays = new List<PdfPageOverlayOptions>();
        foreach (PrintSheet sheet in plan.Sheets) {
            double paperHeight = sheet.PaperSize.Height.ToPoints();
            OfficePageSelector target = OfficePageSelector.Parse(sheet.SheetNumber.ToString(CultureInfo.InvariantCulture));
            foreach (PrintPlacement placement in sheet.Placements) {
                // Plan coordinates have a top-left origin; overlays use the PDF bottom-left frame.
                double slotBottom = paperHeight - placement.SlotY - placement.SlotHeight;
                overlays.Add(new PdfPageOverlayOptions {
                    SourcePageNumber = placement.PageNumber,
                    SourceReadOptions = readOptions,
                    TargetPages = target,
                    X = placement.X,
                    Y = paperHeight - placement.Y - placement.Height,
                    Width = placement.Width,
                    Height = placement.Height,
                    Fit = PdfPageOverlayFit.Stretch,
                    ClipRectangle = new PdfPageRectangle(placement.SlotX, slotBottom, placement.SlotX + placement.SlotWidth, slotBottom + placement.SlotHeight),
                    CancellationToken = token
                });
            }
        }
        byte[] output;
        try {
            output = PdfStamper.StampPages(sheets, source, overlays, maximumBytes, token);
        } catch (OfficeLimitExceededException exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
            throw new OfficeLimitExceededException("printing", "MaxContentBytes", maximumBytes, exception.Actual, "The print job exceeds its content byte limit.", exception);
        }
        if (output.LongLength > maximumBytes) throw new OfficeLimitExceededException("printing", "MaxContentBytes", maximumBytes, message: "The print job exceeds its content byte limit.");
        return output;
    }

    private static byte[] ComposeRaster(PdfDocument document, PrintPlan plan, double dpi, long maximumPixels, long maximumBytes,
        List<string> diagnostics, CancellationToken token) =>
        WrapRasterSheets(plan.Sheets, sheet => {
            var drawing = new OfficeDrawing(sheet.PaperSize.Width.ToPoints(), sheet.PaperSize.Height.ToPoints());
            foreach (PrintPlacement placement in sheet.Placements) {
                PdfImageExportOptions print = PdfImageExportOptions.ForPrint();
                print.Scale = dpi / 96D * placement.Scale;
                print.MaxRasterPixels = maximumPixels;
                print.RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw;
                print.MaxOutputBytes = maximumBytes;
                print.PageSelector = OfficePageSelector.Parse(placement.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture));
                PdfPageRenderResult page = document.Render.Pages(print, token)[0];
                byte[] png = page.Bytes ?? throw new InvalidOperationException("The source page did not produce printable pixels.");
                diagnostics.AddRange(page.Diagnostics);
                drawing.AddImage(png, "image/png",
                    new OfficeImageProjection(new OfficeImagePlacement(placement.X, placement.Y, placement.Width, placement.Height)), new OfficeDrawingImageOptions { ClipX = placement.SlotX, ClipY = placement.SlotY, ClipPath = OfficeClipPath.Rectangle(placement.SlotWidth, placement.SlotHeight) });
            }
            OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                Scale = dpi / 72, Background = OfficeColor.White, MaxRasterPixels = maximumPixels,
                ThrowOnImageDecodeFailure = true, CancellationToken = token
            });
            return OfficePngWriter.Encode(raster, cancellationToken: token);
        }, maximumBytes, token);

    /// <summary>
    /// Wraps one PNG per sheet into a PDF page at that sheet's paper size, rendering one sheet at a time. Each page is serialized as
    /// soon as it is wrapped, so the working set is the encoded pages, which the byte limit bounds, rather than a document per sheet.
    /// </summary>
    internal static byte[] WrapRasterSheets(IReadOnlyList<PrintSheet> sheets, Func<PrintSheet, byte[]> renderPng, long maximumBytes, CancellationToken token) {
        var save = new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        var pages = new List<byte[]>(sheets.Count);
        long retained = 0;
        foreach (PrintSheet sheet in sheets) {
            token.ThrowIfCancellationRequested();
            byte[] encoded = renderPng(sheet);
            if (retained + encoded.LongLength > maximumBytes) throw new OfficeLimitExceededException("printing", "MaxContentBytes", maximumBytes, message: "The print job exceeds its content byte limit.");
            byte[] page = PdfDocument.CreateFromImages([new PdfImageDocumentSource(encoded)],
                new ImagePdfExportOptions { FixedPageSize = sheet.PaperSize, Margin = OfficeLength.Zero, Fit = OfficeImageFit.Stretch }, token).ToBytes(save, token);
            retained = checked(retained + page.LongLength);
            if (retained > maximumBytes) throw new OfficeLimitExceededException("printing", "MaxContentBytes", maximumBytes, message: "The print job exceeds its content byte limit.");
            pages.Add(page);
        }
        byte[] bytes = pages.Count == 1 ? pages[0] : PdfDocument.MergeBytes(new PdfMergeOptions(), pages, token).ToBytes(save, token);
        if (bytes.LongLength > maximumBytes) throw new OfficeLimitExceededException("printing", "MaxContentBytes", maximumBytes, message: "The print job exceeds its content byte limit.");
        return bytes;
    }
}
