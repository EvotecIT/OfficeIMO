using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>The names of the SmartArt diagrams that an export leaves out.</summary>
    /// <param name="drawsSmartArt">Whether the export draws the diagrams that have a current stored drawing.</param>
    internal IReadOnlyList<string?> GetUndrawnSmartArtNames(bool drawsSmartArt) {
        List<OfficeXmlNode> frames = ExcelDrawingMarkup.Descendants(ExcelPartRef.Worksheet(this).Drawings.Root)
            .Where(static node => node.Is(OfficeXmlNamespaces.Diagram, "relIds"))
            .Select(static node => node.AncestorOrSelf(Xdr, "graphicFrame")).ToList();
        if (drawsSmartArt && frames.Count > 0) {
            foreach (ExcelWorksheetDrawingObjectInfo drawing in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(this, drawsSmartArt: true)) {
                if (drawing.SmartArt != null) frames.RemoveAll(frame => frame == drawing.Source);
            }
        }
        return frames.Select(static frame => ExcelDrawingMarkup.Child(ExcelDrawingMarkup.Child(frame, Xdr, "nvGraphicFramePr"), Xdr, "cNvPr")
            .Attribute("name")).ToList();
    }
}
