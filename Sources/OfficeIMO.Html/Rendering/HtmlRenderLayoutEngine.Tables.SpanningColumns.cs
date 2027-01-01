namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Distributes spanning content through the same automatic, length and percentage tiers as ordinary columns.</summary>
    private void ApplyTableSpanningContentWidths(double[] minimums, double[] preferred,
        IReadOnlyList<(int Column, int Span, double Minimum, double Preferred, bool Authored)> cells, double spacing,
        IReadOnlyList<bool> authored, IReadOnlyList<double> percentages) {
        foreach (var group in cells.GroupBy(cell => cell.Span).OrderBy(group => group.Key)) {
            CheckCancellation();
            double[] priorMinimums = minimums.ToArray();
            double[] priorPreferred = preferred.ToArray();
            foreach (var cell in group) {
                CheckCancellation();
                ChargeLayoutOperations(cell.Span, "table spanning column contributions");
                double innerSpacing = spacing * (cell.Span - 1);
                int[] columns = Enumerable.Range(cell.Column, cell.Span).ToArray();
                double[] lower = columns.Select(index => priorMinimums[index]).ToArray();
                double[] upper = columns.Select(index => priorPreferred[index]).ToArray();
                bool[] constrained = columns.Select(index => authored[index]).ToArray();
                double[] shares = columns.Select(index => percentages[index]).ToArray();
                // Columns that all have a width keep it, and the text of a cell across them wraps.
                bool grows = cell.Authored || columns.Any(index => !authored[index] && percentages[index] <= 0D)
                    || columns.All(index => percentages[index] > 0D);
                double[] minimum = AllocateAutoColumnWidths(lower, upper, constrained, shares,
                    Math.Max(0D, cell.Minimum - innerSpacing));
                double[] maximum = AllocateAutoColumnWidths(minimum, upper, constrained, shares,
                    Math.Max(0D, (grows ? cell.Preferred : cell.Minimum) - innerSpacing));
                for (int index = 0; index < columns.Length; index++) {
                    int column = columns[index];
                    minimums[column] = Math.Max(minimums[column], minimum[index]);
                    preferred[column] = Math.Max(preferred[column], maximum[index]);
                }
            }
        }
    }
}
