using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

internal static class PdfRenderTestOptions {
    /// <summary>Returns a copy of the options that renders only the given pages.</summary>
    internal static PdfImageExportOptions ForPages(this PdfImageExportOptions options, string pages) {
        PdfImageExportOptions copy = options.Clone();
        copy.PageSelector = OfficePageSelector.Parse(pages);
        return copy;
    }

    /// <summary>Renders one page through <see cref="PdfDocumentRenderer.Pages"/>, using the display preset when no options are given.</summary>
    internal static PdfPageRenderResult Page(this PdfDocumentRenderer renderer, int pageNumber,
        PdfImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        Assert.Single(renderer.Pages((options ?? PdfImageExportOptions.ForDisplay())
            .ForPages(pageNumber.ToString(CultureInfo.InvariantCulture)), cancellationToken));
}
