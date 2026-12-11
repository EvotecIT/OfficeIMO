using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows;

public static partial class ProjectReportWorkflow {
    private static void ValidateOfficeOptions(ProjectOfficeReportOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        if (!options.IncludeCharts && !options.IncludeDataTables) throw new ArgumentException("Select charts, data tables, or both.", nameof(options));
    }

    private static ProjectImageExportOptions ChartImageOptions(ProjectOfficeReportOptions options) {
        ProjectImageExportOptions images = options.Images.Clone();
        images.Format = OfficeImageExportFormat.Png;
        return images;
    }

    private static void AddWordCharts(WordDocument document, ProjectView view, ProjectOfficeReportOptions options, CancellationToken token) {
        int index = 0;
        ToImages(view, image => {
            token.ThrowIfCancellationRequested();
            var paragraph = document.AddParagraph();
            paragraph.PageBreakBefore = index++ > 0;
            paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            double scale = Math.Min((view.PageWidth - 2 * view.PageMargin) / image.Width,
                (view.PageHeight - 2 * view.PageMargin - 20) / image.Height);
            using var stream = new MemoryStream(image.Bytes);
            paragraph.AddImage(stream, "project-chart-" + index + ".png", OfficeIMO.OfficeLength.Pixels(image.Width * scale * 96 / 72), OfficeIMO.OfficeLength.Pixels(image.Height * scale * 96 / 72), options: new OfficeIMO.Word.WordImageOptions { AltText = view.Title + " · " + ProjectView.KindTitle(view.Kind) + " · page " + index });
        }, ChartImageOptions(options), token);
        if (options.IncludeDataTables) document.AddPageBreak();
    }

    private static void AddPowerPointCharts(PowerPointDocument presentation, ProjectView view, ProjectOfficeReportOptions options, CancellationToken token) {
        ToImages(view, image => {
            token.ThrowIfCancellationRequested();
            if (presentation.Slides.Count >= view.MaxPages) throw new InvalidOperationException("Report exceeds MaxPages.");
            var slide = presentation.AddSlide();
            double scale = Math.Min(view.PageWidth / image.Width, view.PageHeight / image.Height);
            double width = image.Width * scale, height = image.Height * scale;
            using var stream = new MemoryStream(image.Bytes);
            slide.AddImage(stream, OfficeImageFormat.Png, OfficeIMO.OfficeLength.Points((view.PageWidth - width) / 2), OfficeIMO.OfficeLength.Points((view.PageHeight - height) / 2), OfficeIMO.OfficeLength.Points(width), OfficeIMO.OfficeLength.Points(height));
        }, ChartImageOptions(options), token);
    }
}
