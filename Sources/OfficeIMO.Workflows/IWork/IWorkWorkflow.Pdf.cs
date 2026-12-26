using System.Globalization;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.IWork;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.IWork;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.IWork;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.Workflows.IWork;

public static partial class IWorkWorkflow {
    private static void AddPdfRegistrations(List<OfficeWorkflowConversionRegistration> registrations,
        IWorkLoadOptions reading, IWorkConversionOptions conversion) {
        Add("pages-pdf", (input, output, limits, settings, token) => {
            using IWorkDocument source = IWorkDocument.Load(input, IWorkDocumentKind.Pages, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token);
            using WordDocument editable = Convert(CompleteEditableOptions(settings?.ConversionOptions ?? conversion), options => source.ToWord(options, token), out IWorkConversionReport report);
            report.RequireCompleteEditableReconstruction();
            return SavePdf(() => editable.ConvertToPdfWithEvidence(settings?.PagesPdfOptions, token), report, source, output, token);
        });
        Add("numbers-pdf", (input, output, limits, settings, token) => {
            ExcelPdfExportOptions options = settings?.NumbersPdfOptions ?? new IWorkWorkflowOptions().NumbersPdfOptions;
            if (options.Sheets != null || options.MaxRowsPerSheet.HasValue
                || (options.WorksheetFeatures & (ExcelPdfWorksheetFeatures.PrintAreas | ExcelPdfWorksheetFeatures.SheetVisibility | ExcelPdfWorksheetFeatures.HiddenRowsAndColumns)) != ExcelPdfWorksheetFeatures.None)
                throw new NotSupportedException("Complete Numbers PDF conversion requires every sheet, row, and column without print-area clipping.");
            const ExcelPdfWorksheetFeatures requiredContent = ExcelPdfWorksheetFeatures.Images | ExcelPdfWorksheetFeatures.Charts | ExcelPdfWorksheetFeatures.HeaderFooterImages | ExcelPdfWorksheetFeatures.HeadersAndFooters
                | ExcelPdfWorksheetFeatures.Hyperlinks | ExcelPdfWorksheetFeatures.CellStyles | ExcelPdfWorksheetFeatures.MergedCells;
            if ((options.WorksheetFeatures & requiredContent) != requiredContent)
                throw new NotSupportedException("Complete Numbers PDF conversion requires worksheet content, styles, hyperlinks, images, charts, headers and footers to remain enabled.");
            using IWorkDocument source = IWorkDocument.Load(input, IWorkDocumentKind.Numbers,
                Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token);
            return SaveNumbersPdf(source, CompleteEditableOptions(settings?.ConversionOptions ?? conversion), options, output, token);
        });
        Add("keynote-pdf", (input, output, limits, settings, token) => {
            PowerPointPdfExportOptions options = settings?.KeynotePdfOptions ?? new IWorkWorkflowOptions().KeynotePdfOptions;
            bool slidesOnly = options.PageLayout == PowerPointPdfPageLayout.Slides;
            bool notesPages = options.PageLayout == PowerPointPdfPageLayout.NotesPages && options.Content.HasFlag(PowerPointPdfContent.SpeakerNotes);
            if (!options.Content.HasFlag(PowerPointPdfContent.HiddenSlides) || !(slidesOnly || notesPages))
                throw new NotSupportedException("Keynote PDF requires every slide in the slides layout or the notes-page layout with speaker notes enabled.");
            const PowerPointPdfContent requiredSlideContent = PowerPointPdfContent.TextBoxes | PowerPointPdfContent.Pictures | PowerPointPdfContent.AutoShapes | PowerPointPdfContent.Tables | PowerPointPdfContent.Charts
                | PowerPointPdfContent.SmartArt | PowerPointPdfContent.SlideBackgrounds;
            if ((options.Content & requiredSlideContent) != requiredSlideContent)
                throw new NotSupportedException("Complete Keynote PDF conversion requires every supported slide content type and background to remain enabled.");
            using IWorkDocument source = IWorkDocument.Load(input, IWorkDocumentKind.Keynote, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token);
            IWorkConversionOptions editing = CompleteEditableOptions(settings?.ConversionOptions ?? conversion);
            using PowerPointDocument editable = Convert(editing, options => source.ToPowerPoint(options, token), out IWorkConversionReport report);
            report.RequireCompleteEditableReconstruction();
            // The table text already has the culture of the conversion; native charts take it here unless the PDF has its own.
            if (editing.Culture is { } culture && options.Culture == null) (options = options.Clone()).Culture = culture;
            return SavePdf(() => editable.ConvertToPdfWithEvidence(options, token), report, source, output, token,
                allowSpeakerNotesOmission: slidesOnly && !options.Content.HasFlag(PowerPointPdfContent.SpeakerNotes));
        });

        void Add(string route, OfficeWorkflowConfiguredConverter<IWorkWorkflowOptions> converter) => registrations.Add(
            OfficeWorkflowConversionRegistration.Create(route, converter,
                (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits)));
    }

    private static IWorkConversionOptions CompleteEditableOptions(IWorkConversionOptions options) {
        if (options.Mode == IWorkConversionMode.VisualOnly || options.KeepPartialEditableContent)
            throw new NotSupportedException("iWork PDF conversion requires complete editable reconstruction; partial output and embedded previews are not PDF sources.");
        IWorkConversionOptions copy = IWorkConversionOptions.CreateEffective(options);
        copy.Mode = IWorkConversionMode.EditableOnly;
        return copy;
    }

    private static OfficeWorkflowConversionEvidence SavePdf(Func<PdfDocumentConversionResult> createPdf,
        IWorkConversionReport source, IWorkDocument captured, Stream output, CancellationToken token,
        bool allowSpeakerNotesOmission = false) {
        var facts = Evidence(source, captured).Facts.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
        facts["conversionStages"] = "iwork-editable,pdf";
        IReadOnlyList<OfficeConversionReport> reports = new OfficeConversionReport[] { source };
        try {
            PdfDocumentConversionResult pdf = createPdf().WithSourceConversionReport(source);
            reports = pdf.ConversionReports;
            RequireCompletePdfContent(pdf.Report, allowSpeakerNotesOmission);
            PdfSaveResult saved = pdf.TrySaveWithEvidenceAsync(output, token).GetAwaiter().GetResult();
            reports = saved.ConversionReports;
            token.ThrowIfCancellationRequested();
            saved.RequireSuccess();
            facts["pdfOutputBytes"] = saved.BytesWritten.ToString(CultureInfo.InvariantCulture);
            token.ThrowIfCancellationRequested();
            // Saving can add font/encoding/layout evidence. Copy it after serialization.
            RequireCompletePdfContent(saved.Report, allowSpeakerNotesOmission);
            return new OfficeWorkflowConversionEvidence(reports, facts);
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            facts["conversionFailureStage"] = "pdf";
            facts["pdfReportAvailable"] = (reports.Count > 1).ToString();
            throw new OfficeConversionException(exception.Message, new OfficeWorkflowConversionEvidence(reports, facts), exception);
        }
    }

    private static void RequireCompletePdfContent(PdfConversionReport report, bool allowSpeakerNotesOmission) {
        if (report.Warnings.Any(warning => warning.LossKind == OfficeConversionLossKind.Failure
            || warning.LayoutDiagnostic?.Kind is PdfLayoutDiagnosticKind.ClippedContent or PdfLayoutDiagnosticKind.SkippedContent
            || warning.LossKind == OfficeConversionLossKind.Omission
                && !(allowSpeakerNotesOmission && warning.Code == "speaker-notes-omitted")))
            throw new IncompletePdfContentException();
    }

    private sealed class IncompletePdfContentException()
        : InvalidOperationException("The PDF stage reported omitted, clipped or failed content; complete-document publication was rejected.");
}
