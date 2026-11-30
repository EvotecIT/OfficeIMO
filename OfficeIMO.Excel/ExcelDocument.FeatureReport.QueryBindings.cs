using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private HashSet<Uri> GetManagedQueryPartUris(IReadOnlyList<ExcelQueryBackedTableInfo> bindings) {
            var result = new HashSet<Uri>();
            foreach (ExcelQueryBackedTableInfo binding in bindings) {
                ExcelSheet? sheet = Sheets.FirstOrDefault(candidate =>
                    string.Equals(candidate.Name, binding.WorksheetName, StringComparison.OrdinalIgnoreCase));
                if (sheet == null) continue;

                foreach (ExcelPartRef part in ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = part.Root;
                    if (!string.Equals(table.Attribute("name") ?? table.Attribute("displayName"), binding.TableName,
                        StringComparison.OrdinalIgnoreCase)) continue;
                    foreach ((_, ExcelPartRef query) in part.Parts) {
                        if (query.RelationshipType is string type
                            && OfficeXmlNamespaces.NormalizeRelationshipType(type) == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "queryTable"
                            && query.Root.Attribute("connectionId") is string id && XmlConvert.ToUInt32(id) == binding.ConnectionId) {
                            if (query.Uri is { } uri) result.Add(uri);
                            break;
                        }
                    }
                    break;
                }
            }
            return result;
        }
    }
}
