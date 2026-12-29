using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointTableCell {
    private static readonly string[] LineFills = { "noFill", "solidFill", "gradFill", "pattFill" };

    internal static void ValidateBorderStyle(PowerPointTableCellBorders borders, OfficeColor color, OfficeLength? width) {
        if ((borders & ~(PowerPointTableCellBorders.All | PowerPointTableCellBorders.Diagonals)) != 0)
            throw new ArgumentOutOfRangeException(nameof(borders));
        if (width.HasValue) PowerPointShape.ToDrawingLineWidth(width.Value, nameof(width));
    }

    /// <summary>Explicitly hides the selected borders, overriding inherited table styling.
    /// <see cref="ClearBorders"/> removes the local declarations and allows style inheritance instead.</summary>
    public void HideBorders(PowerPointTableCellBorders borders) {
        if ((borders & ~(PowerPointTableCellBorders.All | PowerPointTableCellBorders.Diagonals)) != 0)
            throw new ArgumentOutOfRangeException(nameof(borders));
        if (borders == PowerPointTableCellBorders.None) return;
        foreach ((OfficeXmlNode cell, string name) in EdgesOf(borders)) {
            OfficeXmlNode line = cell.GetOrAddChild(D, "tcPr", ATableCellView.Order).GetOrAddChild(D, name, ATableCellPropertiesView.Order);
            SetBorderLineFill(line, line.CreateElement(D, "noFill"));
        }
        MarkEdited();
    }

    // The border lines on the given sides, each with the cell that declares it. Two cells share an edge and PowerPoint may
    // draw the line of either, so the line of the cell on the other side comes too.
    private List<(OfficeXmlNode Cell, string Line)> EdgesOf(PowerPointTableCellBorders borders) {
        OfficeXmlNode cell = Element, row = cell.Parent;
        var edges = new List<(OfficeXmlNode, string)>();
        foreach ((PowerPointTableCellBorders side, string name) in BorderElements) if (borders.HasFlag(side)) edges.Add((cell, name));

        int column = 0, columns = Math.Max(1, cell.Int32Attribute("gridSpan") ?? 1), rows = Math.Max(1, cell.Int32Attribute("rowSpan") ?? 1);
        for (OfficeXmlNode before = cell.PreviousSibling; before.Exists; before = before.PreviousSibling) if (before.Is(D, "tc")) column++;
        OfficeXmlNode current = row;
        for (int index = 0; index < rows && current.Exists; index++, current = current.NextSiblingNamed(D, "tr")) {
            if (borders.HasFlag(PowerPointTableCellBorders.Left)) Add(current, column - 1, "lnR");
            if (borders.HasFlag(PowerPointTableCellBorders.Right)) Add(current, column + columns, "lnL");
        }
        OfficeXmlNode above = row.PreviousSibling;
        for (int index = column; index < column + columns; index++) {
            if (borders.HasFlag(PowerPointTableCellBorders.Top) && above.Is(D, "tr")) Add(above, index, "lnB");
            if (borders.HasFlag(PowerPointTableCellBorders.Bottom)) Add(current, index, "lnT");
        }
        return edges;

        void Add(OfficeXmlNode owner, int index, string line) {
            OfficeXmlNode neighbour = PowerPointTable.NthChild(owner, "tc", index);
            if (neighbour.Exists) edges.Add((neighbour, line));
        }
    }

    // Replaces the line's fill with another, first in the line as the schema places it.
    private static void SetBorderLineFill(OfficeXmlNode line, OfficeXmlNode fill) {
        foreach (string name in LineFills) line.RemoveChildren(D, name);
        line.InsertBefore(fill, line.FirstChild);
    }
}
