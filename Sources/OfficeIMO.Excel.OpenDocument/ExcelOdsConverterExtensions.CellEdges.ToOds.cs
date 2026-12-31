using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private static readonly XName OdsCellProperties = OdfNamespaces.Style + "table-cell-properties";

    /// <summary>Gives an ODS cell style the outline of an Excel cell.</summary>
    private static void ApplyExcelBorder(OdfStyle target, ExcelCellBorderInfo? border) {
        if (border == null) return;
        SetSide("left", border.Left);
        SetSide("right", border.Right);
        SetSide("top", border.Top);
        SetSide("bottom", border.Bottom);

        void SetSide(string side, ExcelBorderSideInfo? line) {
            if (ToOdsBorder(line) is { } value) target.SetProperty(OdsCellProperties, OdfNamespaces.Fo + "border-" + side, value);
        }
    }

    /// <summary>
    /// Completes the outline of a merged area. Excel keeps its right and bottom lines on the last cells, ODS all of them on the first one.
    /// </summary>
    private static void ApplyMergedOutline(OdsCell first, OdsCell? lastInRow, OdsCell? lastInColumn) {
        Copy(lastInRow, "right");
        Copy(lastInColumn, "bottom");

        void Copy(OdsCell? source, string side) {
            XName name = OdfNamespaces.Fo + "border-" + side;
            if ((string?)source?.EnsureStyle().Element.Element(OdsCellProperties)?.Attribute(name) is { } value) {
                first.EnsureStyle().SetProperty(OdsCellProperties, name, value);
            }
        }
    }

    private static string? ToOdsBorder(ExcelBorderSideInfo? side) {
        // Names of border styles are read in lower case.
        string? style = side?.Style?.ToLowerInvariant();
        if (style is null or "" or "none") return null;
        double points = style switch {
            "hair" => 0.25D,
            "medium" or "mediumdashed" or "mediumdashdot" or "mediumdashdotdot" or "slantdashdot" => 1.5D,
            "thick" => 2.5D,
            _ => 0.75D
        };
        OfficeStrokeDashStyle dash = style switch {
            "dotted" => OfficeStrokeDashStyle.Dot,
            "hair" or "thin" or "medium" or "thick" or "double" => OfficeStrokeDashStyle.Solid,
            _ => OfficeStrokeDashStyle.Dash
        };
        OfficeColor color = side!.Color ?? OfficeColor.Black;
        return OdfBorder.Format(style == "double"
            ? new OfficeBorderSide(color, OfficeLength.Points(points), dash, OfficeBorderLineKind.Double, OfficeLength.Points(points * 2D))
            : new OfficeBorderSide(color, OfficeLength.Points(points), dash));
    }
}
