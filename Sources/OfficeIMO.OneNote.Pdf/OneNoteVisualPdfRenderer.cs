using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Pdf;

internal static class OneNoteVisualPdfRenderer {
    internal const string ImageRasterizedCode = "ONENOTE_PDF_IMAGE_RASTERIZED";

    internal static PdfCore.PdfDocumentConversionResult Render(
        string sourceName,
        IReadOnlyList<OneNotePageReference> pages,
        OneNotePdfExportOptions options,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        // The renderer adds fonts and a rendering profile to the PDF options, so it works on its own copy.
        OneNotePdfExportOptions effective = options.Clone();
        PdfCore.PdfCreateOptions pdfOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(effective.MarkdownOptions.PdfOptions);
        // The semantic document shows page numbers by default; a drawn OneNote page has no room reserved for them.
        pdfOptions.PageSetup.Header.Show = false;
        pdfOptions.PageSetup.Footer.Show = false;
        pdfOptions.MaxGeneratedOutputBytes = effective.MaxOutputBytes;
        pdfOptions.UseContentStreamCompressionByDefault();
        var report = new PdfCore.PdfConversionReport();
        List<PageSnapshot> snapshots = CreateSnapshots(pages, effective, cancellationToken);
        var fonts = new OfficeFontFaceCollection();
        foreach (PageSnapshot snapshot in snapshots) fonts.AddRange(snapshot.Drawing.Fonts);

        cancellationToken.ThrowIfCancellationRequested();
        pdfOptions.RenderingProfile(new OfficeRenderingProfile(
            "onenote-visual-pages",
            fonts: fonts,
            textShapingProvider: effective.PageRendering.TextShapingProvider,
            textShapingLanguage: effective.PageRendering.TextShapingLanguage), OfficeRenderingProfileApplyMode.Overlay);
        pdfOptions.UseDrawingTextFonts(snapshots.Select(snapshot => snapshot.Drawing), cancellationToken);

        foreach (PageSnapshot snapshot in snapshots) AddDiagnostics(snapshot.Reference, snapshot.Diagnostics, report);
        List<OfficeDrawing> drawings = snapshots.Select(snapshot => snapshot.Drawing).ToList();
        pdfOptions.ReportDiagnosticsTo(report, "OfficeIMO.OneNote.Pdf");
        // A theme on the PDF options is opt-in; without one the pages stay neutral.
        PdfCore.PdfDocument document = pdfOptions.Theme != null
            ? PdfCore.PdfDocument.Create(pdfOptions)
            : PdfCore.PdfDocument.CreateForImportedLayout(pdfOptions);
        // Metadata values on the PDF options are already set; the notebook or section name is the title fallback.
        if (string.IsNullOrWhiteSpace(pdfOptions.Metadata.Title)) document.Meta(sourceName, null, null, null);
        var origin = global::OfficeIMO.OfficeLength.Points(0D);
        foreach (OfficeDrawing drawing in drawings) {
            cancellationToken.ThrowIfCancellationRequested();
            var width = global::OfficeIMO.OfficeLength.Points(drawing.Width);
            var height = global::OfficeIMO.OfficeLength.Points(drawing.Height);
            document.Compose(pdf => pdf.Page(page => page
                .Size(width, height)
                .Margin(origin)
                .Canvas(canvas => canvas.Drawing(drawing, origin, origin, width, height))));
        }

        cancellationToken.ThrowIfCancellationRequested();
        return new PdfCore.PdfDocumentConversionResult(document, report);
    }

    private sealed class PageSnapshot {
        internal PageSnapshot(OneNotePageReference reference, OfficeDrawing drawing, IReadOnlyList<OfficeImageExportDiagnostic> diagnostics) {
            Reference = reference;
            Drawing = drawing;
            Diagnostics = diagnostics;
        }

        internal OneNotePageReference Reference { get; }
        internal OfficeDrawing Drawing { get; }
        internal IReadOnlyList<OfficeImageExportDiagnostic> Diagnostics { get; }
    }

    private static List<PageSnapshot> CreateSnapshots(
        IReadOnlyList<OneNotePageReference> pages,
        OneNotePdfExportOptions effective,
        CancellationToken cancellationToken) {
        var snapshots = new List<PageSnapshot>(pages.Count);
        foreach (OneNotePageReference reference in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            string source = PageSource(reference);
            var diagnostics = new List<OfficeImageExportDiagnostic>();
            OneNotePageRenderingOptions pageRendering = effective.PageRendering.Clone();
            pageRendering.ImageSubstitution = (byte[] bytes, string? contentType, out byte[] substitute, out string substituteContentType) =>
                TryEmbedUnsupportedImageAsPng(bytes, contentType, pageRendering, diagnostics, source, cancellationToken, out substitute, out substituteContentType);
            OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(reference.Page, pageRendering);
            diagnostics.InsertRange(0, snapshot.Diagnostics);
            snapshots.Add(new PageSnapshot(reference, snapshot.Drawing, diagnostics));
        }
        return snapshots;
    }

    // The PDF writer embeds JPEG and PNG directly and normalizes formats its own decoder reads.
    // Anything else is decoded through the caller's codec (or replaced by the shared visible
    // placeholder) and embedded as PNG for this picture only; the rest of the page stays vector.
    private static bool TryEmbedUnsupportedImageAsPng(
        byte[] bytes,
        string? contentType,
        OneNotePageRenderingOptions rendering,
        ICollection<OfficeImageExportDiagnostic> diagnostics,
        string source,
        CancellationToken cancellationToken,
        out byte[] substitute,
        out string substituteContentType) {
        cancellationToken.ThrowIfCancellationRequested();
        substitute = bytes;
        substituteContentType = contentType ?? string.Empty;
        if (PdfCore.PdfDocument.TryPrepareImageBytes(bytes, out _, out _, out _, out string? unsupportedReason)) return false;

        var codec = new OfficeRasterImageFallbackCodec(rendering.ImageCodec, diagnostics, source);
        codec.TryDecode(bytes, contentType, out OfficeRasterImage? raster);
        substitute = OfficeRasterImageEncoder.Encode(raster!, OfficeImageExportFormat.Png, rendering.RasterEncoding);
        substituteContentType = "image/png";
        string format = string.IsNullOrWhiteSpace(contentType) ? "An embedded picture" : "An embedded " + contentType + " picture";
        diagnostics.Add(new OfficeImageExportDiagnostic(
            OfficeImageExportDiagnosticSeverity.Info,
            ImageRasterizedCode,
            format + " has no native PDF image form and was embedded as PNG." +
            (string.IsNullOrWhiteSpace(unsupportedReason) ? string.Empty : " " + unsupportedReason),
            source));
        return true;
    }

    private static void AddDiagnostics(
        OneNotePageReference reference,
        IReadOnlyList<OfficeImageExportDiagnostic> diagnostics,
        PdfCore.PdfConversionReport report) {
        foreach (OfficeImageExportDiagnostic diagnostic in diagnostics) {
            report.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.OneNote.Pdf",
                diagnostic.Code,
                diagnostic.Source ?? PageSource(reference),
                diagnostic.Message,
                diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Error
                    ? PdfCore.PdfConversionWarningSeverity.Error
                    : diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Warning
                        ? PdfCore.PdfConversionWarningSeverity.Warning
                        : PdfCore.PdfConversionWarningSeverity.Information));
        }
    }

    private static string PageSource(OneNotePageReference reference) =>
        reference.SectionPath + "/page[" + reference.Index.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";
}
