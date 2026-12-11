using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows;

/// <summary>Optional report adapters that compose Project snapshots with the existing document and rendering owners.</summary>
public static partial class ProjectReportWorkflow {
    // Inline SVG pages for the HTML report; each page prefixes its resource IDs so several pages can share one document.
    private static IReadOnlyList<string> RenderInlineSvgPages(ProjectView view, OfficeRenderingProfile? typography, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(view);
        return RenderPages(view, typography, cancellationToken).Select((page, index) => {
            cancellationToken.ThrowIfCancellationRequested();
            return OfficeDrawingSvgExporter.ToSvg(page.Drawing, 1, OfficeSvgSizeUnit.Pixel, typography?.ImageCodec, "project-page-" + index + "-", cancellationToken);
        }).ToArray();
    }

    /// <summary>Creates a paginated vector PDF through OfficeIMO.Pdf. Typography and compliance follow the supplied PDF options.</summary>
    public static byte[] ToPdf(ProjectView view, PdfCreateOptions? options = null, OfficeRenderingProfile? typography = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(view);
        var pages = RenderPages(view, typography, cancellationToken);
        var document = PdfDocument.Create(options);
        document.Compose(builder => {
            if (typography != null) builder.Typography(typography);
            foreach (var page in pages) {
                cancellationToken.ThrowIfCancellationRequested();
                var drawing = page.Drawing;
                builder.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(drawing.Width), global::OfficeIMO.OfficeLength.Points(drawing.Height)).Margin(global::OfficeIMO.OfficeLength.Points(0))
                    .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(drawing.Width), global::OfficeIMO.OfficeLength.Points(drawing.Height))));
            }
        });
        return document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }, cancellationToken);
    }

    private static IReadOnlyList<ProjectViewPage> RenderPages(ProjectView view, OfficeRenderingProfile? typography, CancellationToken token) {
        return view.Render(typography ?? OfficeRenderingProfile.Managed, token);
    }
}
