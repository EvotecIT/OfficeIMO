using OfficeIMO.Core.Internal;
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

    /// <summary>Writes the manuscript to an EPUB path and returns import and packaging findings.</summary>
    public static OfficeConversionReport SaveAsEpub(this HtmlConversionDocument manuscript, string path,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeDestinationFormat.RequireFormat(path, "EPUB");
        if (options?.ResourceResolver != null) throw new ArgumentException("Use SaveAsEpubAsync with a resource resolver.", nameof(options));
        EpubManuscriptOptions effective = options?.Clone() ?? new EpubManuscriptOptions();
        var (bytes, report) = EncodeEpubAsync(manuscript, effective, cancellationToken).GetAwaiter().GetResult();
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the manuscript to an EPUB stream and returns import and packaging findings.</summary>
    public static OfficeConversionReport SaveAsEpub(this HtmlConversionDocument manuscript, Stream stream,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (options?.ResourceResolver != null) throw new ArgumentException("Use SaveAsEpubAsync with a resource resolver.", nameof(options));
        EpubManuscriptOptions effective = options?.Clone() ?? new EpubManuscriptOptions();
        var (bytes, report) = EncodeEpubAsync(manuscript, effective, cancellationToken).GetAwaiter().GetResult();
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the manuscript to an EPUB path and returns import and packaging findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsEpubAsync(this HtmlConversionDocument manuscript, string path,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeDestinationFormat.RequireFormat(path, "EPUB");
        EpubManuscriptOptions effective = options?.Clone() ?? new EpubManuscriptOptions();
        var (bytes, report) = await EncodeEpubAsync(manuscript, effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes the manuscript to an EPUB stream and returns import and packaging findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsEpubAsync(this HtmlConversionDocument manuscript, Stream stream,
        EpubManuscriptOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EpubManuscriptOptions effective = options?.Clone() ?? new EpubManuscriptOptions();
        var (bytes, report) = await EncodeEpubAsync(manuscript, effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    private static async Task<(byte[] Bytes, OfficeConversionReport Report)> EncodeEpubAsync(
        HtmlConversionDocument manuscript, EpubManuscriptOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(manuscript);
        EpubManuscriptResult imported = await EpubManuscript.ImportHtmlForWriteAsync(manuscript, options, cancellationToken).ConfigureAwait(false);
        using EpubPublication publication = imported.Publication;
        OfficeConversionReport report = new OfficeConversionReport("HTML", "EPUB", diagnostics: imported.Report.Diagnostics);
        if (!imported.Succeeded)
            throw new OfficeConversionException("The manuscript import failed. Inspect the report for the failing content.", report);
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        byte[] bytes = OfficeConversionOutput.Encode<EpubSaveOptions>(ref report, options,
            save => publication.ToBytes(save, cancellationToken));
        return (bytes, report);
    }
}
