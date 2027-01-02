using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private bool ValidateMatrix(MatrixTemplate template, int[] measures) {
        var item = template.Item;
        if (template.Options is not { } controls || item.LeftTwips != template.X || item.TopTwips != template.Y ||
            item.WidthTwips is not int width || item.HeightTwips is not int height || item.GridSizing is not { } sizing ||
            template.LabelWidth <= 0 || template.HeadingHeight <= 0 || item.Groups.Count != (template.Grouped ? 4 : 2))
            return false;

        var rows = item.Groups.Where(group => group.Axis == CrystalGroupAxis.Row).ToArray();
        var columns = item.Groups.Where(group => group.Axis == CrystalGroupAxis.Column).ToArray();
        int depth = template.Grouped ? 2 : 1;
        if (rows.Length != depth || columns.Length != depth) return false;
        template.Axes.Validate(template.Grouped, (row, i) => (row ? rows : columns)[i].Field);
        if (template.Grouped) {
            item.CrossTabLayout = (template.LabelWidth, template.HeadingHeight, true);
            return ValidateGroupedCells(template, measures, width, height, rows, columns);
        }

        bool integer = FieldType(rows[0]) == CrystalSavedFieldType.Int32 && FieldType(columns[0]) == CrystalSavedFieldType.String
            && rows[0].Interval is null && columns[0].Interval is null;
        bool monthly = FieldType(rows[0]) == CrystalSavedFieldType.String && FieldType(columns[0]) == CrystalSavedFieldType.Date
            && rows[0].Interval is null && columns[0].Interval == CrystalGroupInterval.Month;
        if (_major != 14 || !integer && !monthly || !sizing.Fit || !integer && sizing.Mode != 1 ||
            !CrystalCrossTabRecords.MatchesControls(controls, (byte)sizing.Mode, integer, integer, monthly))
            return false;
        item.CrossTabLayout = (template.LabelWidth, template.HeadingHeight, integer);

        if (!template.Valid || item.CrossTabCells.Count != 10 || measures.Length != 1 || item.Conditions.Count != 0 ||
            item.Measures[0] is not { Operation: CrystalTotalOperation.Sum, AsPercentage: false, Binding: (0, var index) } measure ||
            (uint)index >= (uint)_fields.Count || _fields[index].Type != CrystalSavedFieldType.Number)
            return false;

        const int padding = CrystalLayoutReader.CrossTabCellPaddingTwips;
        var positions = new Dictionary<(int Row, int Column), (int X, int Y, int Width)>();
        ReportRectangle? rowLabel = null, columnLabel = null;
        var labels = new List<ReportRectangle>();
        int cellHeight = 0;
        foreach (var (row, column, cell) in item.CrossTabCells) {
            token.ThrowIfCancellationRequested();
            if (cell.LeftTwips is not int left || cell.TopTwips is not int top ||
                cell.WidthTwips is not int w || cell.HeightTwips is not int h ||
                cell.GridSizing != (1, true) || cell.Runs.Count != 1 || cell.Runs[0].FontName is null)
                return false;
            var bounds = new ReportRectangle(left / 20d, top / 20d, w / 20d, h / 20d);
            if (row is int r && column is int c) {
                if (!template.Positions.TryGetValue((r, c), out var box) || positions.ContainsKey((r, c))
                    || box.Width <= 2 * padding || box.Height <= 2 * padding || cellHeight != 0 && box.Height != cellHeight
                    || bounds != CrystalLayoutReader.CrossTabContent(box.X, box.Y, box.Width, box.Height)
                    || cell.Binding != (2, measures[0]) || !CrystalRecordReader.MatchesName(cell.Field, "Sum of ", measure.Field))
                    return false;
                foreach (var condition in cell.FormatConditions.Bindings) {
                    if (condition.Target != CrystalPrintProperty.DisplayString) return false;
                }
                cellHeight = box.Height;
                positions.Add((r, c), (box.X, box.Y, box.Width));
                continue;
            }

            if (cell.Conditions.Count > 0) return false;
            if (cell.Kind == CrystalObjectKind.Text && cell.Runs[0].Text is not null) labels.Add(bounds);
            else if (cell.Binding is (4, var ordinal) && _labels.TryGetValue(ordinal, out var label) && label.Level == 0) {
                if (label.Scope == (0x100 | template.Key) && cell.Field == rows[0].Name && rowLabel is null)
                    rowLabel = bounds;
                else if (label.Scope == (0x200 | template.Key) && cell.Field == columns[0].Name && columnLabel is null)
                    columnLabel = bounds;
                else return false;
            } else return false;
        }

        if (rowLabel is null || columnLabel is null || labels.Count != 4 || positions.Count != 4) return false;
        CrystalLayoutReader.ValidateCrossTabBounds(template.X, template.Y, template.LabelWidth, template.HeadingHeight, cellHeight,
            integer, positions, (width / 20d, height / 20d), rowLabel.Value, columnLabel.Value, labels);
        return true;
    }

    private bool ValidateGroupedCells(MatrixTemplate template, int[] measures, int width, int height,
        CrystalOrder[] rows, CrystalOrder[] columns) {
        var item = template.Item;
        if (!template.Valid || item.GridSizing != (0, false) || item.CrossTabCells.Count != 34
            || item.Conditions.Count != 0 || measures.Length != 2 || _labels.Count != 4
            || item.Measures[0] is not { Operation: CrystalTotalOperation.Sum, AsPercentage: false, Binding: (0, var index) } measure
            || item.Measures[1] is not { Operation: CrystalTotalOperation.Average, AsPercentage: false } average
            || average.Binding != measure.Binding || average.Field != measure.Field || (uint)index >= (uint)_fields.Count
            || _fields[index].Type != CrystalSavedFieldType.Currency
            || rows[0].Binding == rows[1].Binding || columns[0].Binding != columns[1].Binding
            || columns[0].Interval != CrystalGroupInterval.Year || columns[1].Interval != CrystalGroupInterval.Quarter
            || FieldType(columns[0]) != CrystalSavedFieldType.DateTime
            || rows.Any(row => row.Interval is not null || FieldType(row) != CrystalSavedFieldType.String))
            return false;

        const int padding = CrystalLayoutReader.CrossTabCellPaddingTwips;
        var positions = new Dictionary<(int Row, int Column), (int X, int Y, int Width, int Height)>();
        var headers = new Dictionary<int, ReportRectangle>();
        var labels = new Dictionary<ReportRectangle, string>();
        var read = new HashSet<(int Row, int Column, int Summary)>();
        foreach (var (row, column, cell) in item.CrossTabCells) {
            token.ThrowIfCancellationRequested();
            if (cell.LeftTwips is not int left || cell.TopTwips is not int top ||
                cell.WidthTwips is not int w || cell.HeightTwips is not int h || cell.Conditions.Count != 0 ||
                cell.GridSizing != (1, false) || cell.Runs.Count != 1 || cell.Runs[0].FontName is null)
                return false;
            var bounds = new ReportRectangle(left / 20d, top / 20d, w / 20d, h / 20d);
            if (row is int r && column is int c) {
                if (!template.Positions.TryGetValue((r, c), out var box) || box.Width <= 2 * padding ||
                    box.Height <= 2 * padding || box.Height % 2 != 0 || cell.Binding is not (2, var ordinal)) return false;
                int summary = positions.ContainsKey((r, c)) ? 1 : 0;
                int extent = (box.Height - 2 * padding) / 2;
                if (ordinal != measures[summary] || !read.Add((r, c, summary)) ||
                    !CrystalRecordReader.MatchesName(cell.Field, summary == 0 ? "Sum of " : "Avg of ", measure.Field) ||
                    (left, top, w, h) != (box.X + padding, box.Y + padding + summary * extent, box.Width - 2 * padding, extent))
                    return false;
                positions[(r, c)] = (box.X, box.Y, box.Width, box.Height);
            } else if (cell.Kind == CrystalObjectKind.Text && cell.Runs[0].Text is { } text) {
                if (labels.ContainsKey(bounds)) return false;
                labels.Add(bounds, text);
            } else if (cell.Binding is (4, var slot) && slot is >= 0 and < 4 && !headers.ContainsKey(slot)) {
                if (!_labels.TryGetValue(CrystalCrossTabRecords.GroupedLabel(slot, 4), out var label) || (uint)label.Level >= 2)
                    return false;
                var group = slot is 0 or 2 ? rows : columns;
                int axis = slot is 0 or 2 ? 0x100 : 0x200;
                if (label.Scope != (axis | template.Key) || label.Level != (slot is 0 or 3 ? 1 : 0)
                    || cell.Field != group[label.Level].Name) return false;
                headers.Add(slot, bounds);
            } else return false;
        }

        if (headers.Count != 4 || labels.Count != 12 || positions.Count != 9 || read.Count != 18) return false;
        CrystalLayoutReader.ValidateGroupedBounds((width / 20d, height / 20d), template.X, template.Y,
            template.LabelWidth, template.HeadingHeight, positions, i => headers[i],
            (bounds, _) => labels.TryGetValue(bounds, out var text) ? text : throw new NotSupportedException());
        return true;
    }

    private CrystalSavedFieldType? FieldType(CrystalOrder group) =>
        group.Binding.Pool == 0 && (uint)group.Binding.Index < (uint)_fields.Count ? _fields[group.Binding.Index].Type : null;
}
