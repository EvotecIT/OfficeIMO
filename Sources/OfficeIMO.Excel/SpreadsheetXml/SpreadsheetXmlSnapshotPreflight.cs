using System.IO.Compression;
using System.Xml;

namespace OfficeIMO.Excel.SpreadsheetXml;

/// <summary>Checks expanded package XML before the exporter materializes the workbook.</summary>
internal sealed class SpreadsheetXmlSnapshotPreflight {
    private readonly ExcelSpreadsheetXmlOptions _options;
    private readonly long _maximumPartCharacters;
    private long _expandedBytes;
    private long _elements;

    private SpreadsheetXmlSnapshotPreflight(ExcelSpreadsheetXmlOptions options, long sourceMaxCharactersInPart) {
        _options = options;
        _maximumPartCharacters = sourceMaxCharactersInPart > 0
            ? Math.Min(sourceMaxCharactersInPart, options.MaxOutputBytes)
            : options.MaxOutputBytes;
    }

    internal static bool IsXmlMember(string name) =>
        name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);

    internal static SpreadsheetXmlSnapshotPreflight Validate(byte[] snapshot, ExcelSpreadsheetXmlOptions options, long sourceMaxCharactersInPart) {
        var validation = new SpreadsheetXmlSnapshotPreflight(options, sourceMaxCharactersInPart);
        using var source = new MemoryStream(snapshot, writable: false);
        using var archive = new ZipArchive(source, ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in archive.Entries) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (!IsXmlMember(entry.FullName)) continue;
            validation.Reserve(entry.Length);
            using Stream part = entry.Open();
            validation.ValidateXml(part);
        }
        return validation;
    }

    internal void Reserve(long length) {
        _options.CancellationToken.ThrowIfCancellationRequested();
        if (length > _options.MaxOutputBytes - _expandedBytes)
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("Workbook expanded XML exceeds MaxOutputBytes.", _options.MaxOutputBytes);
        _expandedBytes += length;
    }

    internal void ValidateXml(Stream part) {
        using XmlReader reader = XmlReader.Create(part, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = _maximumPartCharacters
        });
        try {
            while (reader.Read()) {
                _options.CancellationToken.ThrowIfCancellationRequested();
                if (reader.NodeType != XmlNodeType.Element) continue;
                if (++_elements > _options.MaxXmlElements)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxXmlElements", _options.MaxXmlElements, message: "Workbook expanded XML exceeds MaxXmlElements.");
                if (reader.Depth + 1 > _options.MaxXmlDepth)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxXmlDepth", _options.MaxXmlDepth, message: "Workbook expanded XML exceeds MaxXmlDepth.");
            }
        } catch (XmlException exception) {
            throw new InvalidDataException("Workbook expanded XML failed admission limits or XML parsing.", exception);
        }
    }
}
