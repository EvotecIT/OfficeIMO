using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Reporting.Rdl;

/// <summary>Reads report definitions with explicit in-memory dataset binding.</summary>
public static class RdlReport {
    private const int MaxXmlCharacters = 4_000_000;

    /// <summary>Loads an RDL or RDLC definition from a file without executing queries or expressions.</summary>
    public static ReportDefinition Load(string path) {
        using var source = File.OpenRead(path);
        return Load(source);
    }

    /// <summary>Loads a definition from the current stream position and leaves the caller's stream open.</summary>
    public static ReportDefinition Load(Stream source) {
        ArgumentNullException.ThrowIfNull(source);
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxXmlCharacters,
            CloseInput = false,
        };

        try {
            using var reader = XmlReader.Create(source, settings);
            using var bounded = new RdlXmlDepthReader(reader);
            return new RdlReader(XDocument.Load(bounded, LoadOptions.SetLineInfo)).Read();
        } catch (XmlException exception) {
            throw new ReportException("RDL_INVALID_XML", $"line {exception.LineNumber}, column {exception.LinePosition}",
                "The report is not valid bounded XML.", exception);
        }
    }
}
