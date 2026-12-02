using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal ExcelPartRef GetOrCreateCellMetadataPart() =>
            GetOrCreateWorkbookMarkupPart(ExcelPartKind.CellMetadata,
                OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.SpreadsheetML)!, "metadata", "x");

        internal ExcelPartRef GetOrCreateRichValuePart() =>
            GetOrCreateWorkbookMarkupPart(ExcelPartKind.RichValues, RichValueErrorLookup.RichData, "rvData", "xlrd");

        internal ExcelPartRef GetOrCreateRichValueStructurePart() =>
            GetOrCreateWorkbookMarkupPart(ExcelPartKind.RichValueStructures, RichValueErrorLookup.RichData, "rvStructures", "xlrd");

        private ExcelPartRef GetOrCreateWorkbookMarkupPart(ExcelPartKind kind, string namespaceUri, string localName, string prefix) =>
            GetOrCreateMarkupPart(ExcelPartRef.Workbook(this), kind, namespaceUri, localName, prefix);

        internal static ExcelPartRef GetOrCreateMarkupPart(ExcelPartRef owner, ExcelPartKind kind, string namespaceUri, string localName, string prefix) {
            ExcelPartRef part = owner.FirstPartOfKind(kind);
            if (part.IsNone) part = owner.AddNewPart(kind);
            if (part.Root.IsNone) CreateWorksheetPartRoot(part, namespaceUri, localName, prefix);
            return part;
        }

        internal static OfficeXmlNode CreateWorksheetPartRoot(ExcelPartRef part, string namespaceUri, string localName, string prefix) {
            var namespaces = new OfficeXmlNamespaces.Table();
            int namespaceId = namespaces.GetId(namespaceUri);
            OfficeXmlTree tree = OfficeXmlTree.Create(namespaces, namespaceId, localName, 8);
            var root = new OfficeXmlNode(tree, tree.Root);
            root.DeclareNamespace(prefix, namespaceUri);
            return part.SetRootMarkup(root.OuterXml());
        }
    }
}
