using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private sealed record ChartGridSource((string Name, int Pool, int Index) Key, (string Name, int Pool, int Index) Label,
        (string Name, int Pool, int Index) Order, IReadOnlyList<(string Name, int Pool, int Index)> Measures);

    private readonly Dictionary<int, ChartGridSource> _chartGridSources = new();
    private readonly Dictionary<int, int> _chartGridNames = new();
    private readonly Dictionary<string, ((string Name, int Pool, int Index) Operand, int Ordinal)> _chartGridOrder = new(StringComparer.Ordinal);
    private readonly Dictionary<int, ReportChartGrid> _chartGrids = new();
    private readonly HashSet<int> _monthGridLabels = new();
    private int _groupNameOrdinal;

    private void ReadProgramChart(CrystalRecordReader opening, CrystalRecordReader records, bool isVersionTwelve, bool isVersionFourteen) {
        int offset = opening.Position;
        var (crossTabKey, detailGrid) = CrystalChartRecords.Read(opening, records, allowDetailGrid: isVersionFourteen,
            versionTwelve: isVersionTwelve, allowMonthGrid: _monthGridLabels.Count != 0);
        if (crossTabKey is int crossTab) _crossTabChartKeys.Add(crossTab);
        if (detailGrid is null) return;

        var group = detailGrid.Group;
        var key = ReadReference(group);
        bool monthly = detailGrid.Summaries.Count == 1;
        Require(monthly
            ? key.Pool == 0 && Resolve(key).Type == CrystalSavedFieldType.DateTime && group.Consume([4, 0, 0])
            : key.Pool == 1 && key.Name.StartsWith("@", StringComparison.Ordinal) && group.Consume([0, 0, 0]),
            "Detail value grid grouping");
        ReadString(group); // Inactive Top N catch-all label.
        Require(group.ReadUInt16() == 0 && group.ReadUInt16() == 1, "Detail value grid Top N");
        ReadString(group);
        var label = ReadReference(group);
        var order = ReadReference(group);
        Require(label.Pool == 4 && order.Pool == 1 && _monthGridLabels.Contains(label.Index) == monthly, "Detail value grid group references");
        ReadGroupOptions(group);

        var measures = new (string Name, int Pool, int Index)[detailGrid.Summaries.Count];
        for (int i = 0; i < measures.Length; i++) {
            var (operation, reference, percentage, kind, level, metadata) = ReadSummaryRecord(detailGrid.Summaries[i]);
            Require(operation == 0 && kind == 2 && level == 0 && !percentage && reference.Pool is 0 or 1,
                "Detail value grid Number summary scope");
            Require(monthly
                ? reference.Pool == 0 && Resolve(reference).Type == CrystalSavedFieldType.Int32
                : reference.Pool == 1 || Resolve(reference).Type == CrystalSavedFieldType.Number,
                "Detail value grid Number summary operand");
            ReadSummaryType(metadata, CrystalSavedFieldType.Number, 8);
            measures[i] = reference;
        }
        _chartGridSources.Add(offset, new ChartGridSource(key, label, order, measures));
    }

    private void BindChartGrids(Func<string, int, ReportExpression> bindNumber, CancellationToken token) {
        Require(_group is null || !_chartGridNames.ContainsKey(0), "The report group name ordinal also belongs to a detail value grid");
        var labels = new HashSet<int>();
        var groups = new HashSet<int>();
        foreach (var axis in _mapAxes) ValidateGridOrder(axis);
        foreach (var entry in _chartGridSources) {
            token.ThrowIfCancellationRequested();
            var grid = entry.Value;
            ValidateGridOrder(grid);
            if (grid.Key.Pool == 0) {
                // The month axis is qualified for row export only. Never supply a numeric chart to the renderer.
                Require(_group is { IsCalendarMonth: true } && _group.Field == grid.Key.Name, "Monthly value grid report group");
                continue;
            }

            var grouping = new ReportRecordGroup(grid.Key.Name, StringComparer.Ordinal) {
                NumericKey = bindNumber(grid.Key.Name, grid.Key.Index)
            };
            var summaries = grid.Measures.Select((measure, index) => new ReportRecordSummary(index, measure.Name, InGroup: true) {
                Calculation = measure.Pool == 1 ? bindNumber(measure.Name, measure.Index) : null
            }).ToArray();
            _chartGrids.Add(entry.Key, new ReportChartGrid(CrystalLayoutReader.DatasetName, grouping, summaries));
        }

        void ValidateGridOrder(ChartGridSource grid) {
            Require(_chartGridNames.TryGetValue(grid.Label.Index, out int id) && labels.Add(grid.Label.Index) && groups.Add(id)
                && grid.Label.Name == "Group #" + id.ToString(CultureInfo.InvariantCulture) + " Name", "Unmatched detail value grid group name");
            string order = "Detail Value Grid #" + id.ToString(CultureInfo.InvariantCulture) + " Order";
            Require(grid.Order.Name == "@" + order && _chartGridOrder.TryGetValue(order, out var direction)
                && direction == (grid.Key, grid.Order.Index), "Unmatched detail value grid order");
        }
    }

    private static bool IsChartGridOrderName(string name) =>
        name.StartsWith("Detail Value Grid #", StringComparison.Ordinal) && name.EndsWith(" Order", StringComparison.Ordinal);
}
