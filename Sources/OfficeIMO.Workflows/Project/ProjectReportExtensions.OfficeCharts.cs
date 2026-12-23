using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows;

public static partial class ProjectReportExtensions {
    private static ProjectImageExportOptions ChartImageOptions(IProjectOfficeReportOptions options) {
        ProjectImageExportOptions images = options.Images.Clone();
        images.Format = OfficeImageExportFormat.Png;
        if (options.Culture != null) images.Culture = options.Culture;
        return images;
    }

    // An image lists the view's own findings first. The export already has those, so only the rendering findings are added.
    private static void AddRenderingFindings(OfficeImageExportResult image, ProjectView view, ICollection<OfficeDiagnostic> findings) {
        foreach (var finding in image.Diagnostics.Skip(view.Report.Diagnostics.Count))
            findings.Add(OfficeImageExportEvidence.ProjectDiagnostic(image.Name ?? "Project", finding));
    }

    private static void AddWordCharts(WordDocument document, ProjectView view, ProjectWordExportOptions options, ICollection<OfficeDiagnostic> findings, CancellationToken token) {
        int index = 0;
        CreateProjectViewImageBatchOperation(view, ChartImageOptions(options)).ExportEach(image => {
            token.ThrowIfCancellationRequested();
            AddRenderingFindings(image, view, findings);
            var paragraph = document.AddParagraph();
            paragraph.PageBreakBefore = index++ > 0;
            paragraph.SpacingBefore = paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            double scale = Math.Min((view.PageWidth.ToPoints() - 2 * view.PageMargin.ToPoints()) / image.Width,
                (view.PageHeight.ToPoints() - 2 * view.PageMargin.ToPoints() - 20) / image.Height);
            using var stream = new MemoryStream(image.Bytes);
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(image.Width * scale * 96 / 72), OfficeIMO.OfficeLength.Pixels(image.Height * scale * 96 / 72), new OfficeIMO.Word.WordImageOptions { FileName = "project-chart-" + index + ".png", AltText = view.Title + " · " + ProjectView.KindTitle(view.Kind) + " · page " + index });
        }, token);
        if (options.IncludeDataTables) document.AddPageBreak();
    }

    private static void AddPowerPointCharts(PowerPointDocument presentation, ProjectView view, ProjectPowerPointExportOptions options, ICollection<OfficeDiagnostic> findings, CancellationToken token) {
        CreateProjectViewImageBatchOperation(view, ChartImageOptions(options)).ExportEach(image => {
            token.ThrowIfCancellationRequested();
            AddRenderingFindings(image, view, findings);
            if (presentation.Slides.Count >= view.MaxPages) throw new OfficeLimitExceededException(OfficeLimitOwners.Project, "MaxPages", view.MaxPages, message: "Report exceeds MaxPages.");
            var slide = presentation.AddSlide();
            double scale = Math.Min(view.PageWidth.ToPoints() / image.Width, view.PageHeight.ToPoints() / image.Height);
            double width = image.Width * scale, height = image.Height * scale;
            using var stream = new MemoryStream(image.Bytes);
            slide.AddImage(stream, OfficeIMO.OfficeLength.Points((view.PageWidth.ToPoints() - width) / 2), OfficeIMO.OfficeLength.Points((view.PageHeight.ToPoints() - height) / 2), OfficeIMO.OfficeLength.Points(width), OfficeIMO.OfficeLength.Points(height));
        }, token);
    }
}
