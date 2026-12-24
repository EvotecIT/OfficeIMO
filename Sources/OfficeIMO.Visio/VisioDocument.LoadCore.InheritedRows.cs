using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    /// <summary>
    /// Gives the shape's rows the cells they leave to the same row of the master, as Visio shows them. Each row
    /// remembers those cells, so saving leaves them to the master too.
    /// </summary>
    private static void InheritRowCells(VisioShape shape, VisioShape source) {
        foreach (VisioConnectionPoint point in shape.ConnectionPointList) {
            VisioConnectionPoint? inherited = source.ConnectionPointList.FirstOrDefault(candidate => candidate.SectionIndex == point.SectionIndex);
            if (point.SourceRow == null || point.SectionIndex == null || inherited?.SourceRow == null) continue;
            HashSet<string> local = CellNames(point.SourceRow);
            if (!local.Contains("X")) point.InheritX(Coordinate(inherited, "X", inherited.XInches, out bool followsSize), followsSize);
            if (!local.Contains("Y")) point.InheritY(Coordinate(inherited, "Y", inherited.YInches, out bool followsSize), followsSize);
            point.InheritDirection(local.Contains("DirX") ? null : inherited.DirX, local.Contains("DirY") ? null : inherited.DirY);
        }

        foreach (VisioShapeDataRow row in shape.ShapeDataList) {
            if (source.ShapeDataList.FirstOrDefault(candidate => candidate.Name == row.Name) is { } inherited) InheritCells(row, inherited, shape.Data);
        }

        foreach (VisioUserCell cell in shape.UserCellList) {
            if (source.UserCellList.FirstOrDefault(candidate => candidate.Name == cell.Name) is { } inherited) cell.InheritFrom(inherited);
        }

        foreach (VisioHyperlink link in shape.HyperlinkList) {
            VisioHyperlink? inherited = source.HyperlinkList.FirstOrDefault(candidate =>
                link.RowName != null ? candidate.RowName == link.RowName : link.RowIndex.HasValue && candidate.RowIndex == link.RowIndex);
            if (inherited != null) link.InheritFrom(inherited);
        }

        static HashSet<string> CellNames(XElement row) =>
            new(row.Elements(row.Name.Namespace + "Cell").Attributes("N").Select(attribute => attribute.Value), StringComparer.Ordinal);

        // The master's value holds for the master's size. A formula gives the value for this shape.
        double Coordinate(VisioConnectionPoint inherited, string name, double masterValue, out bool followsSize) {
            string? formula = inherited.SourceRow!.Elements(inherited.SourceRow.Name.Namespace + "Cell")
                .Where(cell => (string?)cell.Attribute("N") == name).Select(cell => (string?)cell.Attribute("F")).LastOrDefault();
            bool width = formula?.IndexOf("Width", StringComparison.OrdinalIgnoreCase) >= 0;
            bool height = formula?.IndexOf("Height", StringComparison.OrdinalIgnoreCase) >= 0;
            followsSize = width || height;
            if (!followsSize) return masterValue;
            if (VisioShapeGeometry.TryParseCellLiteral(formula, source, out double check) && Math.Abs(check - masterValue) <= 1e-6 &&
                VisioShapeGeometry.TryParseCellLiteral(formula, shape, out double value)) return value;
            // A formula that can't be evaluated is taken as a share of the one dimension it names.
            if (width == height) return masterValue;
            (double size, double masterSize) = width ? (shape.WidthInches, source.WidthInches) : (shape.HeightInches, source.HeightInches);
            return masterSize > 0 ? masterValue * size / masterSize : masterValue;
        }
    }

    private static void InheritCells(VisioShapeDataRow row, VisioShapeDataRow source, IDictionary<string, string> data) {
        var inherited = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string cellName in VisioShapeDataRow.CellOrder) {
            if (row.PreservedKnownCells.ContainsKey(cellName)) continue;
            source.PreservedKnownCells.TryGetValue(cellName, out XElement? template);
            if (GetShapeDataCellValue(source, EmptyData, cellName, template) is not { } value) continue;
            ApplyShapeDataCell(row, cellName, value, formula: null, cellName == "Value" ? source.ValueUnit : null);
            if (GetShapeDataCellValue(row, EmptyData, cellName, template: null) is { } applied) inherited.Add(cellName, applied);
        }
        if (inherited.ContainsKey("Value")) {
            row.LoadedValue = row.MirroredDataValue = row.Value;
            data[row.Name] = row.Value!;
        }
        row.ResetValueAssignments();
        row.InheritedCells = inherited;
    }

    private static readonly Dictionary<string, string> EmptyData = new();

    /// <summary>Whether the cell still holds what the master gives the row, so it needs no cell of its own.</summary>
    private static bool IsInherited(VisioShapeDataRow row, string cellName, string? value) =>
        row.InheritedCells != null && row.InheritedCells.TryGetValue(cellName, out string? inherited) &&
        inherited == value && !row.AssignedValues.Contains(cellName);
}
