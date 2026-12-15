using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>
/// OneNote page rendering and image-export entry points. The output format comes from
/// <see cref="OfficeImageExportOptions.Format"/>.
/// </summary>
public static partial class OneNoteImageExportExtensions {
    /// <summary>Creates the reusable Drawing scene for a page.</summary>
    public static OfficeDrawing ToDrawing(this OneNotePage page, OneNotePageRenderingOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            cancellationToken.ThrowIfCancellationRequested();
            OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(page, options);
            cancellationToken.ThrowIfCancellationRequested();
            report = OfficeImageExportEvidence.CreateReport("OneNote", (options ?? new OneNotePageRenderingOptions()).Format, snapshot.Diagnostics, 1);
            return snapshot.Drawing;
        });
}
