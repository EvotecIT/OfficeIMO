using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    internal void AddPivotInteractionDrawing(string name, int row, int column, OfficeLength width, OfficeLength height, bool timeline) {
        ExcelPartRef part = GetOrCreateDrawingsPart();
        string uri = timeline ? ExcelDocument.TimelineGraphicDataUri : ExcelDocument.SlicerGraphicDataUri;
        string localName = timeline ? "timeslicer" : "slicer";
        string prefix = timeline ? "tsle" : "sle";
        AppendGraphicFrameAnchor(part.Root, row, column, width.ToEmus(), height.ToEmus(), NextDrawingId(part), name, uri,
            graphicData => graphicData.CreateElement(uri, localName, prefix).Attr("name", name));
        part.SaveRoot();
    }

    internal void RemovePivotInteractionDrawing(string name, bool timeline) {
        OfficeXmlNode drawing = ExcelPartRef.WorksheetDrawingElement(this);
        if (drawing.IsNone) return;
        ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
        ExcelPartRef part = worksheet.GetPartById(drawing.RelationshipAttribute("id"));
        OfficeXmlNode root = part.Root;
        if (root.IsNone) return;
        string uri = timeline ? ExcelDocument.TimelineGraphicDataUri : ExcelDocument.SlicerGraphicDataUri;
        string localName = timeline ? "timeslicer" : "slicer";
        foreach (OfficeXmlNode frame in root.Descendants(Xdr, "graphicFrame")) {
            OfficeXmlNode reference = frame.Child(A, "graphic").Child(A, "graphicData").Child(uri, localName);
            if (!string.Equals(reference.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) continue;
            frame.Parent.Remove();
            break;
        }
        if (root.FirstChild.Exists) {
            part.SaveRoot();
        } else {
            drawing.Remove();
            worksheet.DeletePart(part);
            ExcelPartRef.SaveWorksheetElement(this);
        }
    }
}
