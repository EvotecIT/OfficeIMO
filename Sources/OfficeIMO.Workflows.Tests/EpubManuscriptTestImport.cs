using OfficeIMO.Epub;
using OfficeIMO.Html;

namespace OfficeIMO.Workflows.Tests;

internal static class EpubManuscriptTestImport {
    /// <summary>Runs the asynchronous manuscript import to completion for tests that inspect the report.</summary>
    internal static OfficeConversionResult<EpubPublication, EpubManuscriptReport> ToEpubResult(this HtmlConversionDocument manuscript,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) => manuscript.ToEpubAsync(options, cancellationToken).GetAwaiter().GetResult();
}
