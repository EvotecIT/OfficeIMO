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
    public void HideBorders(PowerPointTableCellBorders borders) => HideBorders(borders, shared: true);

    internal void HideBorders(PowerPointTableCellBorders borders, bool shared) {
        if ((borders & ~(PowerPointTableCellBorders.All | PowerPointTableCellBorders.Diagonals)) != 0)
            throw new ArgumentOutOfRangeException(nameof(borders));
        if (borders == PowerPointTableCellBorders.None) return;
        foreach ((OfficeXmlNode cell, string name) in EdgesOf(borders, shared)) {
            OfficeXmlNode line = cell.GetOrAddChild(D, "tcPr", ATableCellView.Order).GetOrAddChild(D, name, ATableCellPropertiesView.Order);
            SetBorderLineFill(line, line.CreateElement(D, "noFill"));
        }
        MarkEdited();
    }

    // The border lines on the given sides, each with the cell that declares it. Two cells share an edge and PowerPoint may
    // draw the line of either, so the line of the cell on the other side comes too. The outline of a merged cell runs along
    // the cells it covers as well. A converter that states the lines of every cell leaves the neighbours out.
    private List<(OfficeXmlNode Cell, string Line)> EdgesOf(PowerPointTableCellBorders borders, bool shared = true) {
        OfficeXmlNode cell = Element, row = cell.Parent;
        var edges = new List<(OfficeXmlNode, string)>();
        foreach ((PowerPointTableCellBorders side, string name) in BorderElements) if (borders.HasFlag(side)) edges.Add((cell, name));
        if (!shared) return edges;

        bool left = borders.HasFlag(PowerPointTableCellBorders.Left), right = borders.HasFlag(PowerPointTableCellBorders.Right);
        bool top = borders.HasFlag(PowerPointTableCellBorders.Top), bottom = borders.HasFlag(PowerPointTableCellBorders.Bottom);
        int column = 0, columns = 1, span = cell.Int32Attribute("gridSpan") ?? 1, rows = Math.Max(1, cell.Int32Attribute("rowSpan") ?? 1);
        for (OfficeXmlNode before = cell.PreviousSibling; before.Exists; before = before.PreviousSibling) if (before.Is(D, "tc")) column++;
        // A damaged file can state more columns than the row has.
        for (OfficeXmlNode next = cell.NextSiblingNamed(D, "tc"); columns < span && next.Exists; next = next.NextSiblingNamed(D, "tc")) columns++;
        // A cell that continues to the left or upwards has no line there, only the inside of its merged cell.
        if (cell.BooleanAttribute("hMerge") == true) left = false;
        if (cell.BooleanAttribute("vMerge") == true) top = false;

        OfficeXmlNode above = row.PreviousSibling, current = row, last = row;
        for (int index = 0; index < rows && current.Exists; index++, current = current.NextSiblingNamed(D, "tr")) {
            last = current;
            if (left) {
                Add(current, column - 1, "lnR");
                Add(current, column, "lnL");
            }
            if (right) {
                Add(current, column + columns - 1, "lnR");
                Add(current, column + columns, "lnL", "hMerge");
            }
        }
        for (int index = column; index < column + columns; index++) {
            if (top) {
                if (above.Is(D, "tr")) Add(above, index, "lnB");
                Add(row, index, "lnT");
            }
            if (bottom) {
                Add(last, index, "lnB");
                Add(current, index, "lnT", "vMerge");
            }
        }
        return edges;

        void Add(OfficeXmlNode owner, int index, string line, string? inside = null) {
            OfficeXmlNode other = owner.Exists ? PowerPointTable.NthChild(owner, "tc", index) : default;
            if (other.Exists && other != cell && (inside == null || other.BooleanAttribute(inside) != true)) edges.Add((other, line));
        }
    }

    // Replaces the line's fill with another, first in the line as the schema places it.
    private static void SetBorderLineFill(OfficeXmlNode line, OfficeXmlNode fill) {
        foreach (string name in LineFills) line.RemoveChildren(D, name);
        line.InsertBefore(fill, line.FirstChild);
    }
}
