using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Carries threaded comments and the people who wrote them. Both formats store them as the same XML parts, related from
    /// the worksheet and the workbook without a record; the note Excel keeps behind each thread is an ordinary comment.
    /// </summary>
    internal static class XlsbThreadedCommentParts {
        internal const string CommentRelationshipType = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
        internal const string PersonRelationshipType = "http://schemas.microsoft.com/office/2017/10/relationships/person";
        internal const string CommentContentType = "application/vnd.ms-excel.threadedcomments+xml";
        internal const string PersonContentType = "application/vnd.ms-excel.person+xml";

        private const string RevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private static readonly HashSet<string> NoRelationships = new HashSet<string>(StringComparer.Ordinal);

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(context.Sheet);
            foreach (var (id, part) in worksheet.Parts) {
                if (part.Kind != ExcelPartKind.ThreadedComments) continue;
                XlsbWorksheetPackageParts parts = context.Parts
                    ?? throw new NotSupportedException($"Native XLSB generation cannot add the threaded comments of worksheet '{context.Sheet.Name}'.");
                string name = new XlsbPartGraphCopier(parts, NoRelationships, NoRelationships, "threaded comment", $" on worksheet '{context.Sheet.Name}'").Copy(part);
                parts.AddRelationship(CommentRelationshipType, name, id);
            }
        }

        internal static void AppendPeople(XlsbWorksheetPackageParts parts, ExcelPartRef part, string? relationshipId) {
            string name = new XlsbPartGraphCopier(parts, NoRelationships, NoRelationships, "threaded comment author", string.Empty).Copy(part);
            parts.AddRelationship(PersonRelationshipType, name, relationshipId);
        }

        /// <summary>The revision id that ties a note to its thread, or null when the note has none.</summary>
        internal static Guid? FindRevisionId(OfficeXmlNode comment) {
            foreach (OfficeXmlAttribute attribute in comment.Attributes()) {
                if (attribute.LocalName == "uid" && attribute.NamespaceUri == RevisionNamespace && Guid.TryParse(attribute.Value, out Guid id)) return id;
            }
            return null;
        }
    }
}
