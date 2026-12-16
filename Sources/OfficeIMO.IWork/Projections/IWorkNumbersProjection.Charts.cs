using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

internal static partial class IWorkNumbersReader {
    private static void BindCharts(IWorkSourceDocument source, List<IWorkNumbersSheet> sheets,
        List<(int Sheet, int Position, IWorkArchiveRecord Record)> candidates, IWorkProjectionBudget budget,
        IWorkSourceReferenceIssueCollector references, List<IWorkDiagnostic> diagnostics, List<IWorkObjectIdentity> omitted,
        ref bool complete) {
        if (candidates.Count == 0) return;
        var uniqueTables = sheets.SelectMany(sheet => sheet.Tables)
            .Where(table => table.FormulaIdentifier.HasValue)
            .GroupBy(table => table.FormulaIdentifier!.Value)
            .Where(group => group.Count() == 1)
            .ToDictionary(group => group.Key, group => group.Single());

        foreach (var group in candidates.GroupBy(item => item.Sheet)) {
            var sheet = sheets[group.Key];
            foreach (var candidate in group) {
                source.CancellationToken.ThrowIfCancellationRequested();
                string reason = "Only a single linked chart with an unambiguous source table on the same sheet is supported.";
                var table = sheet.Tables.Count == 1 ? sheet.Tables[0] : null;
                IWorkNumbersChart? chart = group.Count() == 1 && sheet.SourceIdentity != null
                    && table?.FormulaIdentifier is Guid identifier && uniqueTables.ContainsKey(identifier)
                    ? IWorkNumbersChartReader.Read(source, candidate.Record, sheet.SourceIdentity, table,
                        budget, references, out reason) : null;
                if (chart == null) {
                    omitted.Add(new IWorkObjectIdentity(candidate.Record));
                    complete = false;
                    diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_NUMBERS_CHART_UNSUPPORTED",
                        reason, candidate.Record.EntryPath, candidate.Record.Identifier, OfficeConversionLossKind.Omission));
                    continue;
                }
                var drawables = sheet.Drawables.ToList();
                drawables.Insert(candidate.Position, new IWorkNumbersDrawable(chart));
                sheets[group.Key] = new IWorkNumbersSheet(sheet.Name, sheet.Tables, sheet.TextBoxes, drawables, sheet.SourceIdentity);
            }
        }
    }
}
