using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Reporting.Serialization;

namespace OfficeIMO.Reporting.Rdl;

/// <summary>Reads and writes report definitions with explicit application dataset binding.</summary>
public static partial class RdlReport {
    internal const int MaxXmlCharacters = 4_000_000;

    internal static string WriteExchange(ReportDefinition definition) {
        ArgumentNullException.ThrowIfNull(definition);
        if (!SupportsExchangeProfile(definition.Profile)) {
            throw ReportSerializationJson.Invalid(definition.Profile, "The producer profile is outside the RDL exchange profile.");
        }
        return ReportDefinitionSerializer.Write(definition, RdlReader.ExpressionLanguage);
    }

    internal static ReportDefinition ReadExchange(string document) =>
        ReportDefinitionSerializer.Read(document, SupportsExchangeProfile, RdlReader.ReadExchangeExpression, useRdlTextMetrics: true);

    private static bool SupportsExchangeProfile(string profile) => profile is "RDL-2008" or "RDL-2010" or "RDL-2016";

    /// <summary>Loads an RDL or RDLC definition from a file without executing queries or expressions.</summary>
    /// <exception cref="ReportException">The file is not a supported, well-formed RDL or RDLC definition.</exception>
    public static ReportDefinition Load(string path, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var source = File.OpenRead(path);
        return Load(source, cancellationToken);
    }

    /// <summary>Loads a definition from the current stream position and leaves the caller's stream open.</summary>
    /// <exception cref="ReportException">The stream is not a supported, well-formed RDL or RDLC definition.</exception>
    public static ReportDefinition Load(Stream source, CancellationToken cancellationToken = default) {
        XDocument document = ReadDocument(source, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return new RdlReader(document).Read();
    }

    private static XDocument ReadDocument(Stream source, CancellationToken token = default) {
        ArgumentNullException.ThrowIfNull(source);
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxXmlCharacters,
            CloseInput = false,
        };

        try {
            using var reader = XmlReader.Create(source, settings);
            using var bounded = new RdlXmlDepthReader(reader, token);
            return XDocument.Load(bounded, LoadOptions.SetLineInfo | LoadOptions.PreserveWhitespace);
        } catch (XmlException exception) {
            throw new ReportException("RDL_INVALID_XML", $"line {exception.LineNumber}, column {exception.LinePosition}",
                "The report is not valid bounded XML.", exception);
        }
    }
}
