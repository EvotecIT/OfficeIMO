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

        /// <summary>Adds the errors of an imported workbook that cells name by their one-based position in the list.</summary>
        internal void AddImportedErrors(IReadOnlyList<RichValueError> errors) {
            if (errors.Count == 0) return;
            ExcelPartRef[] parts = { GetOrCreateCellMetadataPart(), GetOrCreateRichValuePart(), GetOrCreateRichValueStructurePart() };
            ExcelSheet.AddImportedErrors(parts[0].Root, parts[1].Root, parts[2].Root, errors);
            foreach (ExcelPartRef part in parts) part.SaveRoot();
        }

        private RichValueErrorIndex? _richValueErrors;

        /// <summary>The errors such as #SPILL! that cells name by value metadata. They are read again after another change to their parts.</summary>
        internal RichValueErrorLookup GetRichValueErrors() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef metadataPart = workbook.FindWorkbookPart(ExcelReadWorkbookParts.Metadata);
            ExcelPartRef valuePart = workbook.FindWorkbookPart(ExcelReadWorkbookParts.RichValues);
            ExcelPartRef structurePart = workbook.FindWorkbookPart(ExcelReadWorkbookParts.RichStructures);
            if (metadataPart.IsNone || valuePart.IsNone || structurePart.IsNone) return RichValueErrorLookup.Empty;

            RichValueErrorIndex? index = _richValueErrors;
            // New or replaced parts have their size checked before their content is loaded.
            RichValueErrorLookup? lookup = index == null || !metadataPart.IsRootLoaded || !valuePart.IsRootLoaded || !structurePart.IsRootLoaded
                ? RichValueErrorLookup.FromWorkbook(workbook) : null;
            OfficeXmlNode metadata = metadataPart.Root, values = valuePart.Root, structures = structurePart.Root;
            if (index?.IsCurrent(metadata, values, structures) != true) {
                _richValueErrors = index = new RichValueErrorIndex(metadata, values, structures, lookup ?? RichValueErrorLookup.FromWorkbook(workbook));
            }
            return index.GetLookup(workbook);
        }

        /// <summary>The value-metadata index that shows an error in a cell. The workbook gets the error when it doesn't have it.</summary>
        internal uint GetOrAddRichValueError(RichValueError error) {
            OfficeXmlNode metadata = GetOrCreateCellMetadataPart().Root;
            OfficeXmlNode values = GetOrCreateRichValuePart().Root;
            OfficeXmlNode structures = GetOrCreateRichValueStructurePart().Root;
            if (_richValueErrors?.IsCurrent(metadata, values, structures) != true) _richValueErrors = new RichValueErrorIndex(metadata, values, structures);
            return _richValueErrors!.GetOrAdd(error);
        }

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
