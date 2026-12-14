using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static async Task<OfficeConversionReport> ConvertPowerPointHtmlAsync(PowerPointDocument document,
        Stream output, OfficeConversionOptions options, CancellationToken token) {
        long slides = options.PowerPointHtml?.IncludeHiddenSlides == true ? document.Slides.Count : document.Slides.Count(slide => !slide.Hidden);
        if (options.TargetPath is { } destination) {
            PowerPointHtmlExportOptions bound = WithTargetConflict(options.PowerPointHtml ?? new(), options);
            if (options.LossPolicy == OfficeLossPolicy.Fail) bound.LossPolicy = OfficeLossPolicy.Fail;
            OfficeConversionReport saved = await PowerPointHtmlConverterExtensions.SaveAsHtmlForDestinationAsync(document, output, destination, bound, token).ConfigureAwait(false);
            return new OfficeConversionReport(options.SourceName!, "Html", itemsWritten: slides, diagnostics: saved.Diagnostics);
        }
        string html = document.ToHtml(options.PowerPointHtml, out OfficeConversionReport stage, token);
        var report = new OfficeConversionReport(options.SourceName!, "Html", itemsWritten: slides, diagnostics: stage.Diagnostics);
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        await OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(report,
            () => WriteTextAsync(output, html, token)).ConfigureAwait(false);
        return report;
    }
}
