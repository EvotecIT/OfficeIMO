using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>
    /// Draws a straight line at an absolute position on the worksheet drawing layer, independent of cell sizes.
    /// The line runs from (<paramref name="x"/>, <paramref name="y"/>) to
    /// (<paramref name="x"/> + <paramref name="width"/>, <paramref name="y"/> + <paramref name="height"/>).
    /// </summary>
    /// <param name="x">Distance of the start point from the worksheet's left edge.</param>
    /// <param name="y">Distance of the start point from the worksheet's top edge.</param>
    /// <param name="width">Horizontal extent; zero for a vertical line.</param>
    /// <param name="height">Vertical extent; zero for a horizontal line.</param>
    /// <param name="stroke">Line thickness, greater than zero and at most 1584 points.</param>
    /// <param name="strokeColor">Line color.</param>
    /// <param name="dashStyle">Dash pattern of the line.</param>
    /// <exception cref="ArgumentOutOfRangeException">A coordinate or extent is negative, both extents are zero,
    /// or the stroke is outside the supported range.</exception>
    public void AddLine(OfficeLength x, OfficeLength y, OfficeLength width, OfficeLength height, OfficeLength stroke,
        OfficeColor strokeColor, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        const long maximumDrawingLineWidth = 20116800;
        long startX = x.ToEmus();
        long startY = y.ToEmus();
        long widthEmu = width.ToEmus();
        long heightEmu = height.ToEmus();
        long strokeEmu = stroke.ToEmus();
        if (startX < 0 || startY < 0) {
            throw new ArgumentOutOfRangeException(startX < 0 ? nameof(x) : nameof(y), "The line must start inside the worksheet.");
        }
        if (widthEmu < 0 || heightEmu < 0 || (widthEmu == 0 && heightEmu == 0)) {
            throw new ArgumentOutOfRangeException(widthEmu < 0 ? nameof(width) : nameof(height),
                "The line extents must be non-negative and not both zero.");
        }
        if (strokeEmu <= 0 || strokeEmu > maximumDrawingLineWidth) {
            throw new ArgumentOutOfRangeException(nameof(stroke), "The stroke falls outside the worksheet line range.");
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
