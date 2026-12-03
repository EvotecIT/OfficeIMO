using OfficeIMO.Pdf;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Pdf;

/// <summary>Writes prepared report pages through the OfficeIMO PDF engine.</summary>
public static class ReportPdfExtensions {
    /// <summary>Writes prepared pages to a caller-owned stream, leaving it open.</summary>
    public static void SaveAsPdf(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.Pdf);
        cancellationToken.ThrowIfCancellationRequested();

        using var pdf = PdfDocument.Create(document => {
            foreach (var page in report.Pages) {
                cancellationToken.ThrowIfCancellationRequested();
                document.Page(builder => builder
                    .Size(OfficeLength.Points(page.Width), OfficeLength.Points(page.Height))
                    .Margin(OfficeLength.Points(0))
                    .Canvas(canvas => {
                        foreach (var item in page.Text) {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (item.Value.Length == 0) {
                                continue;
                            }

                            var bounds = item.Rectangle;
                            var style = new PdfCanvasTextBoxStyle {
                                Background = null,
                                BorderColor = null,
                                PaddingX = OfficeLength.Points(0),
                                PaddingY = OfficeLength.Points(0),
                                Align = item.AlignRight ? OfficeAlignment.Right : OfficeAlignment.Left,
                                Font = PdfStandardFont.Helvetica,
                                FontSize = OfficeLength.Points(item.FontSize),
                            };
                            canvas.TextBox(item.Value,
                                OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top),
                                OfficeLength.Points(bounds.Width), OfficeLength.Points(bounds.Height),
                                style, diagnosticHandler: diagnostic => throw new ReportException(
                                    "REPORT_PDF_LAYOUT", "Textbox", diagnostic.Message));
                        }
                    }));
            }
        });
        pdf.Save(destination, cancellationToken: cancellationToken);
    }
}
