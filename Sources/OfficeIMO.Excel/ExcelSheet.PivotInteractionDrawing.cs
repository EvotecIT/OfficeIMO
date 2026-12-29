using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    internal void AddPivotInteractionDrawing(string name, int row, int column, OfficeLength width, OfficeLength height, bool timeline, bool tableSlicer = false) {
        ExcelPartRef part = GetOrCreateDrawingsPart();
        string uri = timeline ? ExcelDocument.TimelineGraphicDataUri : ExcelDocument.SlicerGraphicDataUri;
        string localName = timeline ? "timeslicer" : "slicer";
        string prefix = timeline ? "tsle" : "sle";
        OfficeXmlNode frame = AppendGraphicFrameAnchor(part.Root, row, column, width.ToEmus(), height.ToEmus(), NextDrawingId(part), name, uri,
            graphicData => graphicData.CreateElement(uri, localName, prefix).Attr("name", name));
        if (!tableSlicer) WrapPivotInteractionFrame(frame, width.ToEmus(), height.ToEmus(), name, timeline);
        part.SaveRoot();
    }

    // Excel writes a pivot slicer or timeline as the choice for versions that know it, with a plain shape for the others.
    private static void WrapPivotInteractionFrame(OfficeXmlNode frame, long cx, long cy, string name, bool timeline) {
        const string compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const string drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
        OfficeXmlNode anchor = frame.Parent;
        OfficeXmlNode properties = frame.Child(Xdr, "nvGraphicFramePr").Child(Xdr, "cNvPr");
        OfficeXmlNode alternate = anchor.InsertBefore(anchor.CreateElement(compatibility, "AlternateContent", "mc"), frame);
        OfficeXmlNode choice = alternate.Append(alternate.CreateElement(compatibility, "Choice", "mc"));
        choice.DeclareNamespace(timeline ? "tsle" : "a14", timeline ? ExcelDocument.TimelineGraphicDataUri : drawing2010);
        choice.SetAttribute("Requires", timeline ? "tsle" : "a14");
        OfficeXmlNode fallback = alternate.Append(alternate.CreateElement(compatibility, "Fallback", "mc"));

        OfficeXmlNode shape = fallback.New(Xdr, "sp").Attr("macro", string.Empty).Attr("textlink", string.Empty);
        OfficeXmlNode nonVisual = shape.New(Xdr, "nvSpPr");
        OfficeXmlNode shapeProperties = shape.New(Xdr, "spPr");
        OfficeXmlNode transform = shapeProperties.New(A, "xfrm");
        OfficeXmlNode geometry = shapeProperties.New(A, "prstGeom").Attr("prst", "rect");
        fallback.Append(shape.With(
            nonVisual.With(
                nonVisual.New(Xdr, "cNvPr").Attr("id", properties.UInt32Attribute("id") ?? 0U).Attr("name", name),
                nonVisual.New(Xdr, "cNvSpPr")),
            shapeProperties.With(
                transform.With(
                    transform.New(A, "off").Attr("x", 0L).Attr("y", 0L),
                    transform.New(A, "ext").Attr("cx", cx).Attr("cy", cy)),
                geometry.With(geometry.New(A, "avLst")))));
        frame.Remove();
        choice.Append(frame);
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
            OfficeXmlNode anchor = frame.Parent;
            while (anchor.Parent != root) anchor = anchor.Parent;
            anchor.Remove();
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
