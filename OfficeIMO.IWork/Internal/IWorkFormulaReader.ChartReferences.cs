namespace OfficeIMO.IWork.Internal;

internal static partial class IWorkFormulaReader {
    /// <summary>Reads the fixed table coordinates in a Numbers chart mediator's private reference wrapper.</summary>
    internal static bool TryReadNumbersChartReference(IWorkWireMessage formula, int maximumNodes,
        Guid tableIdentifier, out (int FirstRow, int LastRow, int Column) reference) {
        reference = default;
        if (formula.TotalFieldCount != 1 || !TryReadNodes(formula, maximumNodes, out IReadOnlyList<IWorkWireMessage> nodes)
            || nodes.Count is not (2 or 4) || !IsChartReferenceWrapper(nodes[nodes.Count - 1])
            || !TryReadChartCellReference(nodes[0], tableIdentifier, out int firstRow, out int column)) return false;

        int lastRow = firstRow;
        if (nodes.Count == 4 && (nodes[2].TotalFieldCount != 1 || nodes[2].GetUnsigned(1) != 29
            || !TryReadChartCellReference(nodes[1], tableIdentifier, out lastRow, out int lastColumn)
            || column != lastColumn || lastRow < firstRow)) return false;

        if (lastRow >= 1_048_576 || column >= 16_384) return false;
        reference = (firstRow + 1, lastRow + 1, column + 1);
        return true;
    }

    private static bool IsChartReferenceWrapper(IWorkWireMessage node) => node.TotalFieldCount == 3
        && node.GetUnsigned(1) == 16 && node.GetUnsigned(2) == 175 && node.GetUnsigned(3) == 1;

    private static bool TryReadChartCellReference(IWorkWireMessage node, Guid tableIdentifier, out int row, out int column) {
        row = column = 0;
        return node.TotalFieldCount == 4 && node.GetUnsigned(1) == 36
            && ReadReferencedTableIdentifier(node) == tableIdentifier && TryAbsoluteCell(node, out row, out column);
    }
}
