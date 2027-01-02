using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private bool ValidateMatrix(MatrixTemplate template, int[] measures) {
        var item = template.Item;
        if (template.Options is not { } controls || item.LeftTwips != template.X || item.TopTwips != template.Y ||
            item.WidthTwips is not int width || item.HeightTwips is not int height || item.GridSizing is not { } sizing ||
            template.LabelWidth <= 0 || template.HeadingHeight <= 0 || item.Groups.Count != (template.Grouped ? 4 : 2))
            return false;

        var rows = item.Groups.Where(group => group.Axis == "Row").ToArray();
        var columns = item.Groups.Where(group => group.Axis == "Column").ToArray();
        int depth = template.Grouped ? 2 : 1;
        if (rows.Length != depth || columns.Length != depth) return false;
        template.Axes.Validate(template.Grouped, (row, i) => (row ? rows : columns)[i].Field);
        if (template.Grouped) {
            item.CrossTabLayout = (template.LabelWidth, template.HeadingHeight, true);
            // The individual measures can still be inspected when the producer's
            // merged group spans or calendar controls cannot be resolved.
            return false;
        }

        bool integer = FieldType(rows[0]) == CrystalSavedFieldType.Int32 && FieldType(columns[0]) == CrystalSavedFieldType.String
            && rows[0].Interval is null && columns[0].Interval is null;
        bool monthly = FieldType(rows[0]) == CrystalSavedFieldType.String && FieldType(columns[0]) == CrystalSavedFieldType.Date
            && rows[0].Interval is null && columns[0].Interval == "Month";
        if (_major != 14 || !integer && !monthly || !sizing.Fit || !integer && sizing.Mode != 1 ||
            !CrystalCrossTabRecords.MatchesControls(controls, (byte)sizing.Mode, integer, integer, monthly))
            return false;
        item.CrossTabLayout = (template.LabelWidth, template.HeadingHeight, integer);

        if (!template.Valid || item.CrossTabCells.Count != 10 || measures.Length != 1 || item.Conditions.Count != 0 ||
            item.Measures[0] is not { Operation: "Sum", AsPercentage: false, Binding: (0, var index) } measure ||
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
                    || cell.Binding != (2, measures[0]) || cell.Field != "Sum of " + measure.Field)
                    return false;
                foreach (var condition in cell.FormatConditions.Bindings) {
                    if (condition.Property != "DisplayString" || !_propertyFormulas.TryGetValue(condition.Ordinal, out var formula) ||
                        condition.Formula != "@" + formula.Name || formula.Evaluation?.Selector != 23) return false;
                }
                cellHeight = box.Height;
                positions.Add((r, c), (box.X, box.Y, box.Width));
                continue;
            }

            if (cell.Conditions.Count > 0) return false;
            if (cell.Kind == "Text" && cell.Runs[0].Text is not null) labels.Add(bounds);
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

        CrystalSavedFieldType? FieldType(CrystalOrder group) =>
            group.Binding.Pool == 0 && (uint)group.Binding.Index < (uint)_fields.Count ? _fields[group.Binding.Index].Type : null;
    }
}
