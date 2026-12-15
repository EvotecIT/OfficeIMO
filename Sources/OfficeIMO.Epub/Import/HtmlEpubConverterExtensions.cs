using OfficeIMO.Html;

namespace OfficeIMO.Epub;

/// <summary>Converts prepared HTML manuscripts into reflowable EPUB publications.</summary>
public static class HtmlEpubConverterExtensions {
    /// <summary>
    /// Converts a prepared HTML manuscript with embedded resources into a writable EPUB publication.
    /// <see cref="OfficeOutputOptions.OnReport"/> receives the import report. Use <see cref="ToEpubAsync"/> with an application resource resolver.
    /// </summary>
    /// <exception cref="OfficeConversionException">The import failed; the exception carries the report.</exception>
    public static EpubPublication ToEpub(this HtmlConversionDocument manuscript, EpubManuscriptOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(manuscript);
        options ??= new EpubManuscriptOptions();
        if (options.ResourceResolver != null) throw new ArgumentException("Use ToEpubAsync when supplying a resource resolver.", nameof(options));
        EpubManuscriptResult result = EpubManuscript.ImportHtmlAsync(manuscript, options, cancellationToken).GetAwaiter().GetResult();
        options.OnReport?.Invoke(result.Report);
        if (!result.Succeeded) {
            throw new OfficeConversionException("The manuscript import failed. Inspect the report for the failing content.", result.Report);
        }
        if (options.LossPolicy == OfficeLossPolicy.Fail) result.Report.ThrowIfLoss();
        return result.Publication;
    }

    /// <summary>
    /// Converts a prepared HTML manuscript into a writable EPUB publication, resolving external resources through
    /// <see cref="EpubManuscriptOptions.ResourceResolver"/>. The result carries the publication and the import report;
    /// check <see cref="EpubManuscriptReport.Succeeded"/> before publishing. With <see cref="OfficeLossPolicy.Fail"/> it throws
    /// <see cref="OfficeConversionException"/> when the report lists lost content.
    /// </summary>
    public static async Task<OfficeConversionResult<EpubPublication, EpubManuscriptReport>> ToEpubAsync(this HtmlConversionDocument manuscript,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(manuscript);
        EpubManuscriptResult result = await EpubManuscript.ImportHtmlAsync(manuscript, options, cancellationToken).ConfigureAwait(false);
        if (options?.LossPolicy == OfficeLossPolicy.Fail) result.Report.ThrowIfLoss();
        return result.ToConversionResult();
    }
}
