namespace OfficeIMO.IWork.Internal;

/// <summary>Assesses only cells already materialized under the source-wide cell budget.</summary>
internal sealed class IWorkCellInventory {
    internal IWorkCellInventory(IWorkSourceDocument source, IEnumerable<IWorkTable>? tables, bool omitCellComments) {
        var formulas = new List<IWorkFormulaCellStatus>();
        var fidelity = new List<IWorkCellFidelityIssue>();
        var issues = new List<IWorkSourceCellIssue>();
        if (tables != null) {
            foreach (IWorkTable table in tables) {
                source.CancellationToken.ThrowIfCancellationRequested();
                foreach (IWorkTableCell cell in table.Cells) {
                    source.CancellationToken.ThrowIfCancellationRequested();
                    bool commentOmitted = omitCellComments && cell.Comment != null;
                    if (commentOmitted || cell.NumericValueIsApproximate || cell.UnsupportedFeatures != IWorkCellUnsupportedFeatures.None
                        || cell.HasSelectedTextStyle && cell.ParagraphStyle == null
                        || cell.RichText?.IsFormattingComplete == false || cell.BorderStyle?.FullyReconstructed == false
                        || cell.HasUnresolvedFill || cell.HasUnresolvedPadding || cell.HasUnresolvedVerticalAlignment)
                        fidelity.Add(new IWorkCellFidelityIssue(table, cell, commentOmitted));
                    if (cell.SourceFormulaIsDeclared) formulas.Add(new IWorkFormulaCellStatus(table, cell));
                    if (cell.HasDecodeError) issues.Add(new IWorkSourceCellIssue(table, cell));
                }
            }
        }
        FormulaCells = formulas;
        SourceCellIssues = issues;
        CellFidelityIssues = fidelity;
    }

    internal IReadOnlyList<IWorkFormulaCellStatus> FormulaCells { get; }
    internal IReadOnlyList<IWorkCellFidelityIssue> CellFidelityIssues { get; }
    internal IReadOnlyList<IWorkSourceCellIssue> SourceCellIssues { get; }
}
