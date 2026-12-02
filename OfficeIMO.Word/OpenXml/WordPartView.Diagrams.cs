using System.Globalization;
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
        if (SdkPart != null) return Added(WordPackageView.SdkAddDiagramPart(SdkPart, kind, content));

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
        int index = 1;
        string target;
        do {
            string suffix = persisted && index == 1 ? string.Empty : index.ToString(CultureInfo.InvariantCulture);
            target = prefix + suffix + ".xml";
            index++;
        } while (package.PartExists(target));
        package.CreateBinaryPart(target, contentType, content);
        string id = package.AddRelationship(PartName, DiagramRelationship(kind), target,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        return Added(id);
    }

    internal XDocument ReadDiagramData() {
        using Stream stream = OpenRead();
        if (stream.Length > 0) return XDocument.Load(stream);
        if (SdkPart != null) return WordPackageView.SdkReadEmptyDiagramData(SdkPart);
        throw new InvalidOperationException("SmartArt data part is empty.");
    }
}
