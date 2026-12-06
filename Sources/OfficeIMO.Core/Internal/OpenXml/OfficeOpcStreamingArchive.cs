using System.IO.Compression;
using System.Text;
using System.Xml;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Writes one OPC ZIP entry at a time without retaining its payload.</summary>
internal sealed class OfficeOpcStreamingArchive : IDisposable {
    private const string Types = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private readonly ZipArchive _archive;
    private readonly DateTimeOffset? _modified;

    internal OfficeOpcStreamingArchive(Stream destination, DateTime? modified = null) {
        Stream output = destination.CanSeek || destination is OfficePositionReportingWriteStream
            ? destination : new OfficePositionReportingWriteStream(destination);
        _archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
        _modified = modified.HasValue
            ? new DateTimeOffset(DateTime.SpecifyKind(modified.Value, DateTimeKind.Unspecified), TimeSpan.Zero) : null;
    }

    internal Stream OpenEntry(string name, CompressionLevel level) {
        ZipArchiveEntry entry = _archive.CreateEntry(name, level);
        if (_modified.HasValue) entry.LastWriteTime = _modified.Value;
        return entry.Open();
    }

    internal XmlWriter OpenXml(string name, CompressionLevel level) {
        Stream entry = OpenEntry(name, level);
        try {
            return XmlWriter.Create(entry, new XmlWriterSettings {
                Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
                CloseOutput = true
            });
        } catch {
            entry.Dispose();
            throw;
        }
    }

    internal void WriteRelationships(string name, IEnumerable<OfficeOpcRelationship> relationships, CompressionLevel level) {
        using XmlWriter xml = OpenXml(name, level);
        xml.WriteStartElement("Relationships", Relationships);
        foreach (OfficeOpcRelationship relationship in relationships) {
            xml.WriteStartElement("Relationship", Relationships);
            xml.WriteAttributeString("Id", relationship.Id);
            xml.WriteAttributeString("Type", relationship.Type);
            xml.WriteAttributeString("Target", relationship.Target);
            if (relationship.IsExternal) xml.WriteAttributeString("TargetMode", "External");
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    internal void WriteContentTypes(IEnumerable<(string PartName, string ContentType)> parts, CompressionLevel level) {
        using XmlWriter xml = OpenXml("[Content_Types].xml", level);
        xml.WriteStartElement("Types", Types);
        xml.WriteStartElement("Default", Types);
        xml.WriteAttributeString("Extension", "rels");
        xml.WriteAttributeString("ContentType", OfficeOpcContentTypes.Relationships);
        xml.WriteEndElement();
        foreach (var (name, type) in parts) {
            xml.WriteStartElement("Override", Types);
            xml.WriteAttributeString("PartName", "/" + name);
            xml.WriteAttributeString("ContentType", type);
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    public void Dispose() => _archive.Dispose();
}
