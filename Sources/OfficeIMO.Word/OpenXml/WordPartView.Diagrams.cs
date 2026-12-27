using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

internal enum WordDiagramPartKind {
    Layout,
    Colors,
    Style,
    Data,
    PersistLayout
}

internal sealed partial class WordPartView {
    private const string DrawingContentTypePrefix = "application/vnd.openxmlformats-officedocument.drawingml.";

    internal static string DiagramRelationship(WordDiagramPartKind kind) => kind switch {
        WordDiagramPartKind.Layout => OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramLayout",
        WordDiagramPartKind.Colors => OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramColors",
        WordDiagramPartKind.Style => OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramQuickStyle",
        WordDiagramPartKind.Data => OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramData",
        _ => "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"
    };

    internal WordPartView? GetDiagramPart(string id, WordDiagramPartKind kind) =>
        PartRelationshipType(id) == DiagramRelationship(kind) ? GetPartById(id) : null;

    internal string AddDiagramPart(WordDiagramPartKind kind, byte[] content) {

        (string file, string contentType) = kind switch {
            WordDiagramPartKind.Layout => ("layout", DrawingContentTypePrefix + "diagramLayout+xml"),
            WordDiagramPartKind.Colors => ("colors", DrawingContentTypePrefix + "diagramColors+xml"),
            WordDiagramPartKind.Style => ("quickStyle", DrawingContentTypePrefix + "diagramStyle+xml"),
            WordDiagramPartKind.Data => ("data", DrawingContentTypePrefix + "diagramData+xml"),
            _ => ("drawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml")
        };
        OfficeOpcEditablePackage package = Package.OwnedPackage;
        bool persisted = kind == WordDiagramPartKind.PersistLayout;
        string prefix = (persisted ? "/diagrams/" : "/graphics/") + file;
        string target = persisted ? package.FreePartName(prefix, ".xml") : package.NumberedPartName(prefix, ".xml");
        package.CreateBinaryPart(target, contentType, content);
        string id = package.AddRelationship(PartName, DiagramRelationship(kind), target,
            id: OfficeOpcEditablePackage.RandomRelationshipId());
        return Added(id);
    }

    internal XDocument ReadDiagramData() {
        using Stream stream = Package.OwnedPackage.OpenXmlPartRead(PartName);
        // A run can hold nothing but the space between two others.
        if (stream.Length > 0 && Package.Document is { IsDisposed: true } document && document.DisposedPartCharacterLimit > 0) {
            using var reader = System.Xml.XmlReader.Create(stream, new System.Xml.XmlReaderSettings {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = document.DisposedPartCharacterLimit
            });
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }
        if (stream.Length > 0) return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        throw new InvalidOperationException("SmartArt data part is empty.");
    }
}
