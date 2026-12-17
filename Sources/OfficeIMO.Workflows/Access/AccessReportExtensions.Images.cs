using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Access;
using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

public static partial class AccessReportExtensions {
    /// <summary>Renders selected report pages to images in selector order. Positions in the supplied list start at one.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this IEnumerable<AccessReportPage> pages,
        AccessImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Access", () => Images(pages, options, cancellationToken).Export(cancellationToken));

    /// <summary>Renders selected pages asynchronously in selector order.</summary>
    public static Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this IEnumerable<AccessReportPage> pages,
        AccessImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Access", () => Images(pages, options, cancellationToken).ExportAsync(cancellationToken));

    /// <summary>Saves selected pages to individual files and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this IEnumerable<AccessReportPage> pages, string folderPath,
        AccessImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        var operation = Images(pages, options, cancellationToken);
        var saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Access", options?.Format ?? OfficeImageExportFormat.Png, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves images in order without retaining earlier payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this IEnumerable<AccessReportPage> pages, string folderPath,
        AccessImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        var operation = Images(pages, options, cancellationToken);
        var saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Access", options?.Format ?? OfficeImageExportFormat.Png, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<AccessImageExportOptions> Images(IEnumerable<AccessReportPage> pages,
        AccessImageExportOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(pages);
        var settings = options?.Clone() ?? new AccessImageExportOptions();
        settings.Validate();
        if (settings.FontFamily == null || !settings.Fonts.Faces.Any(face => face.Style == OfficeFontStyle.Regular &&
            face.FamilyName.Equals(settings.FontFamily, StringComparison.OrdinalIgnoreCase))) {
            var font = InstalledFont(settings.FontFamily);
            settings.FontFamily = font.FamilyName;
            settings.Fonts.Add(font.FamilyName, font.Regular);
        }
        cancellationToken.ThrowIfCancellationRequested();
        var list = new List<AccessReportPage>();
        var content = new ContentLimit();
        foreach (var page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            if (page == null) throw new ArgumentException("Supply non-null report pages.", nameof(pages));
            content.Add(page, cancellationToken);
            list.Add(page);
        }
        if (list.Count == 0) throw new ArgumentException("Supply at least one report page.", nameof(pages));
        return OfficeImageExportAdapter.CreateOperation(list, settings, (page, number, effective, token) =>
            page.CreateDrawing(page.DefaultFont.WithFamilyName(effective.FontFamily!), token).ToImage(effective, token)
                .WithIdentity("Page " + number.ToString(CultureInfo.InvariantCulture), "Access"));
    }
}
