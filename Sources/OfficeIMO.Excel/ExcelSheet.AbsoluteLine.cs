using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    internal void AddAbsoluteLine(OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height, OfficeLength stroke,
        OfficeColor strokeColor, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        const long maximumDrawingLineWidth = 20116800;
        long startX = x.ToEmus();
        long startY = y.ToEmus();
        long widthEmu = width.ToEmus();
        long heightEmu = height.ToEmus();
        long strokeEmu = stroke.ToEmus();
        if (startX < 0 || startY < 0 || widthEmu < 0 || heightEmu < 0 || (widthEmu == 0 && heightEmu == 0)
            || strokeEmu <= 0 || strokeEmu > maximumDrawingLineWidth) {
            throw new ArgumentOutOfRangeException(nameof(stroke), "The coordinates or stroke fall outside the worksheet line range.");
        }

        WriteLock(() => {
            ExcelPartRef part = GetOrCreateDrawingsPart();
            uint id = NextDrawingId(part);
            OfficeXmlNode drawing = part.Root;
            OfficeXmlNode anchor = drawing.New(Xdr, "absoluteAnchor");
            OfficeXmlNode shape = anchor.New(Xdr, "sp");
            OfficeXmlNode nonVisual = shape.New(Xdr, "nvSpPr");
            OfficeXmlNode properties = shape.New(Xdr, "spPr");
            OfficeXmlNode transform = properties.New(A, "xfrm");
            OfficeXmlNode geometry = properties.New(A, "prstGeom").Attr("prst", "line");
            OfficeXmlNode line = properties.New(A, "ln").Attr("w", strokeEmu).Attr("cap", "flat");
            OfficeXmlNode fill = line.New(A, "solidFill");
            line.Append(fill.With(fill.New(A, "srgbClr").Attr("val", strokeColor.ToRgbHex())));
            if (dashStyle != OfficeStrokeDashStyle.Solid) {
                line.Append(line.NewVal(A, "prstDash", MapDashStyle(dashStyle)));
            }
            drawing.Append(anchor.With(
                anchor.New(Xdr, "pos").Attr("x", startX).Attr("y", startY),
                anchor.New(Xdr, "ext").Attr("cx", widthEmu).Attr("cy", heightEmu),
                shape.With(
                    nonVisual.With(
                        nonVisual.New(Xdr, "cNvPr").Attr("id", id).Attr("name", "Line " + id.ToString(CultureInfo.InvariantCulture)),
                        nonVisual.New(Xdr, "cNvSpPr")),
                    properties.With(
                        transform.With(transform.New(A, "off").Attr("x", startX).Attr("y", startY),
                            transform.New(A, "ext").Attr("cx", widthEmu).Attr("cy", heightEmu)),
                        geometry.With(geometry.New(A, "avLst")),
                        line)),
                anchor.New(Xdr, "clientData")));
            part.SaveRoot();
            ExcelPartRef.SaveWorksheetElement(this);
            _excelDocument.MarkPackageDirty();
        });
    }
}
