using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    internal IEnumerable<string?> GetSmartArtNames() {
        OfficeXmlNode drawing = ExcelPartRef.Worksheet(this).Drawings.Root;
        foreach (OfficeXmlNode node in ExcelDrawingMarkup.Descendants(drawing)) {
            if (!node.Is(OfficeXmlNamespaces.Diagram, "relIds")) continue;
            OfficeXmlNode frame = node.AncestorOrSelf(Xdr, "graphicFrame");
            OfficeXmlNode properties = ExcelDrawingMarkup.Child(ExcelDrawingMarkup.Child(frame, Xdr, "nvGraphicFramePr"), Xdr, "cNvPr");
            yield return properties.Attribute("name");
        }
    }
}
