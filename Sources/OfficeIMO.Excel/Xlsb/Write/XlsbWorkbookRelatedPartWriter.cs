using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Workbook parts that are the same in both formats: the VBA project, the custom XML data store and the people behind threaded comments.</summary>
    internal static class XlsbWorkbookRelatedPartWriter {
        internal const string CustomXmlRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml";
        internal const string VbaProjectRelationshipType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

        internal static readonly HashSet<string> ChildTypes = new HashSet<string>(StringComparer.Ordinal) {
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXmlProps",
            "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
            "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile",
            "http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3",
        };

        /// <summary>Whether <see cref="Append"/> writes this workbook part, or a generated part takes its place.</summary>
        internal static bool Carries(RichValueParts richValues, ExcelPartRef part) =>
            IsCopied(part) || part.Kind is ExcelPartKind.ExternalWorkbook or ExcelPartKind.PivotCacheDefinition or ExcelPartKind.SlicerCache or ExcelPartKind.TimelineCache
            || richValues.Written.Contains(part);

        private static bool IsCopied(ExcelPartRef part) => part.NormalizedRelationshipType is VbaProjectRelationshipType or CustomXmlRelationshipType
            or XlsbThreadedCommentParts.PersonRelationshipType;

        /// <summary>
        /// The VBA project with a document module for each sheet that has none yet, or null when it stays as it is. Changing a
        /// signed project would break its signature, so such a project stays, and so does one that can't be edited.
        /// </summary>
        /// <param name="document">The workbook being written.</param>
        /// <param name="codeNames">Receives the code names of the new modules by sheet name.</param>
        internal static byte[]? AddDocumentModules(ExcelDocument document, IDictionary<string, string> codeNames) {
            ExcelPartRef macros = ExcelPartRef.Workbook(document).FirstPartOfKind(ExcelPartKind.VbaProject);
            if (macros.IsNone || macros.Parts.Any(static pair => pair.Part.RelationshipType?.IndexOf("vbaProjectSignature", StringComparison.OrdinalIgnoreCase) >= 0)) return null;
            var sheets = XlsbTabOrder.Read(document).Where(static tab => tab.Part.Kind is ExcelPartKind.Worksheet or ExcelPartKind.Chartsheet)
                .Select(static (tab, index) => new ExcelLegacySheetBindings.Binding(tab.Name, tab.Part, tab.State, index, null)).ToArray();
            try {
                return ExcelLegacyVbaHostEditor.AddMissing(macros.ReadAllBytes(), sheets, codeNames);
            } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or InvalidOperationException) {
                codeNames.Clear();
                return null;
            }
        }

        internal static void Append(ExcelPartRef workbook, XlsbWorksheetPackageParts parts, byte[]? vbaProject = null) {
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
                        type == VbaProjectRelationshipType ? "VBA project" : "custom XML", string.Empty, asStored: true) { RootContent = type == VbaProjectRelationshipType ? vbaProject : null }.Copy(part);
                    parts.AddRelationship(type, name, id);
                });
                if (!written) parts.Restore(before);
            }
        }
    }
}
