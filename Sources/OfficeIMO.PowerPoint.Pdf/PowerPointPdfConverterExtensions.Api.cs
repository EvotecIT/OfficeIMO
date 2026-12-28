using OfficeIMO.Core.Internal;
using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

/// <summary>
/// First-party PowerPoint presentation to PDF conversion helpers.
/// </summary>
public static partial class PowerPointPdfConverterExtensions {


    private static PdfCore.PdfDocument ConvertToPdfDocument(PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions options) {
        ArgumentNullException.ThrowIfNull(presentation);

        CancellationToken cancellationToken = options.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        PdfCore.PdfCreateOptions pdfOptions = CreatePdfOptions(presentation, options);
        options.NativeTextMeasure = PdfCore.PdfWriter.CreateDrawingTextMeasure(pdfOptions);
        options.NativeTextEffectFonts = new PdfCore.PdfWriter.DrawingEffectFonts(pdfOptions);
        options.NativeTextDefaultFontFamily = ResolveNativeTextDefaultFontFamily(options, pdfOptions);
        PdfCore.PdfDocument pdf = PdfCore.PdfDocument.CreateForImportedLayout(pdfOptions);
        ReportOmittedSpeakerNotes(presentation, options);
        ReportOmittedSlideContent(presentation, options);

        IReadOnlyList<PptCore.PowerPointSlide> slides = presentation.Slides;
        for (int slideIndex = 0; slideIndex < slides.Count; slideIndex++) {
            if (options.IncludesSlide(slides[slideIndex]))
                options.SlideLinkDestinations.Add(PptCore.PowerPointHyperlinkResolver.GetSlideDestinationName(slideIndex + 1));
        }

        if (options.PageLayout == PowerPointPdfPageLayout.NotesPages) {
            RenderNotesPages(pdf, presentation, pdfOptions.PageSetup.Size.Width.ToPoints(), pdfOptions.PageSetup.Size.Height.ToPoints(), options);
            return pdf;
        }
        if (options.PageLayout == PowerPointPdfPageLayout.Handouts) {
            RenderHandoutPages(pdf, presentation, pdfOptions.PageSetup.Size.Width.ToPoints(), pdfOptions.PageSetup.Size.Height.ToPoints(), options);
            return pdf;
        }

        int renderedSlides = 0;
        for (int slideIndex = 0; slideIndex < slides.Count; slideIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointSlide slide = slides[slideIndex];
            if (!options.IncludesSlide(slide)) {
                continue;
            }

            if (renderedSlides > 0) {
                pdf.PageBreak();
            }

            RenderSlide(pdf, slide, slideIndex + 1, presentation.SlideSize.Width.ToPoints(), presentation.SlideSize.Height.ToPoints(), options);
            renderedSlides++;
        }

        if (renderedSlides == 0) {
            RenderEmptySlide(pdf, presentation.SlideSize.Width.ToPoints(), presentation.SlideSize.Height.ToPoints());
        }

        cancellationToken.ThrowIfCancellationRequested();
        return pdf;
    }

    private static string? ResolveNativeTextDefaultFontFamily(PowerPointPdfExportOptions options, PdfCore.PdfCreateOptions pdfOptions) {
        bool hasExplicitDefaultFont = options.HasExplicitPdfFontConfiguration && options.PdfOptions.HasExplicitDefaultFont;
        return string.IsNullOrWhiteSpace(options.PdfOptions.FontFamily) && !hasExplicitDefaultFont ? null
            : PdfCore.PdfFontNames.ToBaseFontName(PdfCore.PdfStandardFontMapper.GetStyledFont(pdfOptions.DefaultFont, false, false));
    }

    /// <summary>
    /// Converts a PowerPoint presentation to a PDF document and returns conversion diagnostics with it.
    /// </summary>
    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(presentation);

        return ConvertEffective(presentation, PowerPointPdfExportOptions.CreateEffective(options), cancellationToken);
    }

    /// <summary>Converts with options already copied and validated by <see cref="PowerPointPdfExportOptions.CreateEffective"/>.</summary>
    private static PdfCore.PdfDocumentConversionResult ConvertEffective(PptCore.PowerPointDocument presentation,
        PowerPointPdfExportOptions operation, CancellationToken cancellationToken) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.PowerPoint, () => ConvertEffectiveCore(presentation, operation, cancellationToken));

    private static PdfCore.PdfDocumentConversionResult ConvertEffectiveCore(PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions operation, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(presentation);
        operation.CancellationToken = cancellationToken;
        PdfCore.PdfDocument pdf = ConvertToPdfDocument(presentation, operation);
        return new PdfCore.PdfDocumentConversionResult(pdf, operation.Report);
    }


















}
