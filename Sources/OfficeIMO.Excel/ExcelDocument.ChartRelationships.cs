using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Counts distinct classic chart parts referenced by worksheet drawing frames.</summary>
        internal int CountReferencedClassicChartParts() {
            var referenced = new HashSet<Uri>();
            foreach (ExcelPartRef worksheet in ExcelPartRef.WorksheetParts(this)) {
                ExcelPartRef drawing = worksheet.Drawings;
                OfficeXmlNode root = drawing.Root;
                foreach (OfficeXmlNode frame in root.Descendants(OfficeXmlNamespaces.SpreadsheetDrawing, "graphicFrame")) {
                    string? relationshipId = frame.Child(OfficeXmlNamespaces.DrawingML, "graphic")
                        .Child(OfficeXmlNamespaces.DrawingML, "graphicData").Child(OfficeXmlNamespaces.Chart, "chart")
                        .Attribute(OfficeXmlNamespaces.Relationships, "id");
                    ExcelPartRef chart = drawing.GetPartById(relationshipId);
                    if (chart.Kind == ExcelPartKind.Chart && chart.Uri is { } uri) referenced.Add(uri);
                }
            }
            return referenced.Count;
        }
    }
}
