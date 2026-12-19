using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Serialization;

namespace OfficeIMO.Reporting.Rdl;

/// <summary>Loads RDL and RDLC reports, and saves reports as RDL. Nothing here connects to a data source.</summary>
public static partial class RdlReport {
    internal const int MaxXmlCharacters = 4_000_000;

    internal static string WriteExchange(ReportDocument definition) {
        ArgumentNullException.ThrowIfNull(definition);
        if (!SupportsExchangeProfile(definition.Profile)) {
            throw ReportSerializationJson.Invalid(definition.Profile, "The producer profile is outside the RDL exchange profile.");
        }
        return ReportDefinitionSerializer.Write(definition, RdlReader.ExpressionLanguage);
    }

    internal static ReportDocument ReadExchange(string document) =>
        ReportDefinitionSerializer.Read(document, SupportsExchangeProfile, RdlReader.ReadExchangeExpression, useRdlTextMetrics: true);

    private static bool SupportsExchangeProfile(string profile) => profile is "RDL-2008" or "RDL-2010" or "RDL-2016";

    /// <summary>Loads an RDL or RDLC file.</summary>
    /// <param name="path">The .rdl or .rdlc file.</param>
    /// <param name="options">Load settings. Null uses the defaults.</param>
    /// <param name="cancellationToken">Cancels loading.</param>
    /// <remarks>No query runs and no data connection is opened. Attach the rows with <see cref="ReportDocument.WithData"/>.</remarks>
    /// <exception cref="OfficeInvalidFileException">The file is not well-formed XML, or it is XML of another format.</exception>
    /// <exception cref="OfficeLimitExceededException">The file exceeds a limit in <paramref name="options"/>.</exception>
    /// <exception cref="NotSupportedException">The file uses an RDL version or a report feature the engine does not support.</exception>
    /// <exception cref="ReportException">The report definition contradicts itself, for example with two datasets of one name.</exception>
    public static ReportDocument Load(string path, RdlReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return Load(source, options, cancellationToken);
    }

    /// <summary>Loads an RDL or RDLC report from the current stream position and leaves the stream open.</summary>
    /// <inheritdoc cref="Load(string, RdlReportLoadOptions, CancellationToken)" path="/exception"/>
    public static ReportDocument Load(Stream stream, RdlReportLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Rdl", options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(stream);
        options ??= new RdlReportLoadOptions();
        options.Validate();
        byte[] bytes = options.ReadBytes(stream, cancellationToken);
        using var buffer = new MemoryStream(bytes, writable: false);
        try {
            XDocument document = ReadDocument(buffer, cancellationToken, options.MaxXmlCharacters);
            cancellationToken.ThrowIfCancellationRequested();
            return new RdlReader(document, cancellationToken).Read();
        } catch (ReportException error) when (error.Code == "RDL_UNSUPPORTED" || error.InnerException is NotSupportedException) {
            throw new NotSupportedException(error.Message, error);
        } catch (ReportException error) when (error.Code is "RDL_INVALID_XML" or "RDL_PROFILE") {
            throw new OfficeInvalidFileException(RdlReportLoadOptions.Owner, error.Message, error, error.Code, item: error.Location);
        }
    });

    /// <summary>Asynchronously reads and loads an RDL or RDLC file.</summary>
    /// <inheritdoc cref="Load(string, RdlReportLoadOptions, CancellationToken)" path="/exception"/>
    public static async Task<ReportDocument> LoadAsync(string path, RdlReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await LoadAsync(source, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads and loads an RDL or RDLC report from the current stream position. Leaves the stream open.</summary>
    /// <inheritdoc cref="Load(string, RdlReportLoadOptions, CancellationToken)" path="/exception"/>
    public static async Task<ReportDocument> LoadAsync(Stream stream, RdlReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        options ??= new RdlReportLoadOptions();
        options.Validate();
        byte[] bytes = await options.ReadBytesAsync(stream, cancellationToken).ConfigureAwait(false);
        using var buffer = new MemoryStream(bytes, writable: false);
        return Load(buffer, options, cancellationToken);
    }

    private static XDocument ReadDocument(Stream source, CancellationToken token = default, long maxCharacters = MaxXmlCharacters) {
        ArgumentNullException.ThrowIfNull(source);
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = maxCharacters,
            CloseInput = false,
        };

        try {
            using var reader = XmlReader.Create(source, settings);
            using var bounded = new RdlXmlDepthReader(reader, token);
            return XDocument.Load(bounded, LoadOptions.SetLineInfo | LoadOptions.PreserveWhitespace);
        } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
            throw RdlReportLoadOptions.CharacterLimit(maxCharacters, exception);
        } catch (XmlException exception) {
            throw new ReportException("RDL_INVALID_XML", $"line {exception.LineNumber}, column {exception.LinePosition}",
                "The report is not valid bounded XML.", exception);
        }
    }
}
