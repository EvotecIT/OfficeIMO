using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Workbook parts that are the same in both formats: the VBA project, the custom XML data store and the people behind threaded comments.</summary>
    internal static class XlsbWorkbookRelatedPartWriter {
        internal const string CustomXmlRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml";
        internal const string VbaProjectRelationshipType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

        private static readonly HashSet<string> ChildTypes = new HashSet<string>(StringComparer.Ordinal) {
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXmlProps",
            "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
            "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile",
            "http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3",
        };

        /// <summary>Whether <see cref="Append"/> writes this workbook part, or a generated part takes its place.</summary>
        internal static bool Carries(ExcelPartRef part) =>
            IsCopied(part) || part.Kind is ExcelPartKind.ExternalWorkbook or ExcelPartKind.PivotCacheDefinition || part.Kind == ExcelPartKind.CellMetadata && HasOnlyDynamicArrays(part.Root);

        private static bool HasOnlyDynamicArrays(OfficeXmlNode metadata) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode type in metadata.Child(spreadsheet, "metadataTypes").Children(spreadsheet, "metadataType")) {
                if (!string.Equals(type.Attribute("name"), ExcelCellMetadataIndex.DynamicArrayType, StringComparison.OrdinalIgnoreCase)) return false;
            }
            return true;
        }

        private static bool IsCopied(ExcelPartRef part) => part.NormalizedRelationshipType is VbaProjectRelationshipType or CustomXmlRelationshipType
            or XlsbThreadedCommentParts.PersonRelationshipType;

        internal static void Append(ExcelPartRef workbook, XlsbWorksheetPackageParts parts) {
            foreach (var (id, part) in workbook.Parts) {
                if (!IsCopied(part)) continue;
                XlsbWorksheetPackageParts.Snapshot before = parts.Mark();
                string type = part.NormalizedRelationshipType!;
                bool people = type == XlsbThreadedCommentParts.PersonRelationshipType;
                bool written = XlsbWriteLoss.TryWrite(people ? XlsbWriteLoss.Codes.ThreadedComment : XlsbWriteLoss.Codes.PackagePart, null, () => {
                    if (people) {
                        XlsbThreadedCommentParts.AppendPeople(parts, part, id);
                        return;
                    }
                    string name = new XlsbPartGraphCopier(parts, ChildTypes, new HashSet<string>(),
                        type == VbaProjectRelationshipType ? "VBA project" : "custom XML", string.Empty, asStored: true).Copy(part);
                    parts.AddRelationship(type, name, id);
                });
                if (!written) parts.Restore(before);
            }
        }

        /// <summary>Adds the Metadata part that BrtCellMeta records of dynamic arrays refer to.</summary>
        internal static void AppendDynamicArrayMetadata(XlsbWorksheetPackageParts parts) {
            string name = parts.Names.TryReserve(XlsbDynamicArrayMetadata.PartName) ? XlsbDynamicArrayMetadata.PartName : parts.Names.Next("xl/metadata", ".bin");
            parts.AddPart(new XlsbGeneratedPart(name, XlsbDynamicArrayMetadata.ContentType, XlsbDynamicArrayMetadata.Create()));
            parts.AddRelationship(XlsbDynamicArrayMetadata.RelationshipType, name);
        }
    }
}
