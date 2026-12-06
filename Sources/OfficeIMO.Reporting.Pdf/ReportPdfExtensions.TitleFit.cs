using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

public static partial class ReportPdfExtensions {
    private static void FitFixedTitle(PlacedReportText title, PdfCanvasTextBoxStyle style, PdfTextRun run,
        PdfCreateOptions options, List<OfficeDiagnostic>? diagnostics, ref long remainingWork, CancellationToken token) {
        double width = title.Rectangle.Width;
        string location = FormattableString.Invariant($"Title at ({title.Rectangle.Left}, {title.Rectangle.Top})");
        var line = style.MeasureLine(run, options, measurePaint: true, token);
        if (line is { CanEncode: false }) {
            throw new ReportException("REPORT_PDF_FIXED_TITLE_ENCODING", location, "The selected PDF font cannot encode the complete title.");
        }
        if (line?.PaintWidth is not double measured) {
            throw new ReportException("REPORT_PDF_FIXED_TITLE_METRICS", location, "The PDF compositor cannot measure the complete title's painted width.");
        }
        if (measured <= width) return;

        const string code = "REPORT_PDF_FIXED_TITLE_WIDTH";
        if (diagnostics is null) {
            throw new ReportException(code, location, "The complete title exceeds the fixed right-aligned textbox width.");
        }

        // Use the compositor after every change. It can place separators differently from the scaled glyphs.
        const double clearance = .05D;
        double lower = 0D, upper = 100D;
        for (int attempt = 0; attempt < 16; attempt++) {
            token.ThrowIfCancellationRequested();
            remainingWork -= run.Text.Length;
            if (remainingWork < 0) {
                throw new ReportException("REPORT_WORK_LIMIT", location, "The report exceeds the PDF title fitting work limit.");
            }
            double candidate = (lower + upper) / 2D;
            PdfTextRunFluent.HorizontalTextScaling(run, candidate);
            if (style.MeasureLine(run, options, measurePaint: true, token)?.PaintWidth is double required
                && required <= width - clearance) {
                lower = candidate;
            } else {
                upper = candidate;
            }
        }
        if (lower <= 0D) {
            throw new ReportException(code, location, "The PDF compositor cannot fit the complete title at its authored position.");
        }
        PdfTextRunFluent.HorizontalTextScaling(run, lower);
        diagnostics.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning,
            "PDF compresses the title horizontally to keep its complete text inside the fixed right-aligned box.",
            location, lossKind: OfficeConversionLossKind.Approximation));
    }
}
