using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>
    /// Hides the items that the label, value and date filters of a pivot leave out, because ODF has no such conditions.
    /// When an item is left out under some outer items only, the source records are filtered instead.
    /// Returns why the pivot cannot be translated, or null.
    /// </summary>
    private static string? PlanPivotFilters(ExcelPivotTableInfo pivot, ExcelSheet sheet, SpreadsheetRangeReference source,
        Dictionary<string, int> headers, Func<int, PivotSourceColumn> readColumn, Func<int, string[]> readTexts,
        List<(string Name, string Orientation, string? Function, OdsDataPilotFieldSettings? Settings)> fields,
        List<IReadOnlyList<OdsDataPilotCondition>> recordFilter) {
        if (sheet.ReadPivotFilterRows(pivot.Name) is not { WithFilters: bool[] kept } rows)
            return "Pivots with a label, value or date filter that follows today's date or cannot be calculated are not translated.";
        long count = source.End!.Row!.Value - source.Start.Row!.Value;
        if (kept.Length != count) return PivotRangeReason;
        var shown = (bool[])rows.WithoutFilters.Clone();
        var hidden = new List<(OdsDataPilotFieldSettings Settings, HashSet<string> Items)>();
        foreach (string name in pivot.Filters.Select(filter => filter.FieldName).Distinct(StringComparer.OrdinalIgnoreCase)) {
            int position = fields.FindIndex(field => field.Function == null && string.Equals(field.Name, name, StringComparison.OrdinalIgnoreCase));
            if (position < 0) return PivotFieldReason;
            OdsDataPilotFieldSettings settings = fields[position].Settings ?? new OdsDataPilotFieldSettings();
            if (!headers.TryGetValue(settings.Groups?.SourceFieldName ?? fields[position].Name, out int column)) return PivotHeaderReason;
            PivotSourceColumn values = readColumn(column);
            string[] items = readTexts(column);
            if (settings.Groups != null) {
                var groups = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (KeyValuePair<string, IReadOnlyList<string>> group in settings.Groups.Members) {
                    foreach (string member in group.Value) {
                        if (groups.ContainsKey(member)) return PivotAmbiguousItemReason;
                        groups.Add(member, group.Key);
                    }
                }
                for (int row = 0; row < items.Length; row++) if (groups.TryGetValue(items[row], out string? group)) items[row] = group;
            }
            var used = new HashSet<string>(StringComparer.Ordinal);
            var left = new HashSet<string>(StringComparer.Ordinal);
            for (int row = 0; row < items.Length; row++) {
                if (kept[row]) left.Add(items[row]);
                else if (rows.WithoutFilters[row]) used.Add(items[row]);
            }
            used.ExceptWith(left);
            var names = settings.Groups == null ? null : new HashSet<string>(settings.Groups.Members.Select(group => group.Key), StringComparer.Ordinal);
            if (used.Any(item => names?.Contains(item) != true && !values.IsNamedAlone(item))) return PivotAmbiguousItemReason;
            for (int row = 0; row < items.Length; row++) if (used.Contains(items[row])) shown[row] = false;
            hidden.Add((settings, used));
            fields[position] = (fields[position].Name, fields[position].Orientation, null, settings);
        }
        if (shown.SequenceEqual(kept)) {
            foreach ((OdsDataPilotFieldSettings settings, HashSet<string> items) in hidden)
                settings.HiddenMembers = settings.HiddenMembers.Concat(items).Distinct(StringComparer.Ordinal).ToList();
            return null;
        }
        return PlanRecordFilter(pivot, source, headers, readColumn, readTexts, fields, rows.WithoutFilters, kept, recordFilter);
    }

    // Each condition is compared with every record.
    private const int MaximumPivotConditions = 1_000;
    private const string PivotConditionReason = "Pivots whose filters need more than 1,000 conditions are not translated.";

    /// <summary>Lists the combinations of items that the filters of a pivot keep.</summary>
    private static string? PlanRecordFilter(ExcelPivotTableInfo pivot, SpreadsheetRangeReference source, Dictionary<string, int> headers,
        Func<int, PivotSourceColumn> readColumn, Func<int, string[]> readTexts,
        List<(string Name, string Orientation, string? Function, OdsDataPilotFieldSettings? Settings)> fields, bool[] withoutFilters, bool[] kept,
        List<IReadOnlyList<OdsDataPilotCondition>> recordFilter) {
        var filtered = new HashSet<string>(pivot.Filters.Select(filter => filter.FieldName), StringComparer.OrdinalIgnoreCase);
        var columns = new List<int>();
        // Excel compares an item of an inner field within the items of the fields before it.
        foreach (IReadOnlyList<string> axis in new[] { pivot.RowSourceFields, pivot.ColumnSourceFields }) {
            for (int index = axis.Count - 1, last = -1; index >= 0; index--) {
                if (last < 0 && !filtered.Contains(axis[index])) continue;
                last = index;
                var field = fields.First(item => item.Function == null && item.Name == axis[index]);
                if (!headers.TryGetValue(field.Settings?.Groups?.SourceFieldName ?? field.Name, out int column)) return PivotHeaderReason;
                if (!columns.Contains(column)) columns.Add(column);
            }
        }
        string[][] texts = columns.Select(readTexts).ToArray();
        var combinations = new Dictionary<string, (int Row, bool IsKept)>(StringComparer.Ordinal);
        var key = new System.Text.StringBuilder();
        for (int row = 0; row < kept.Length; row++) {
            if (!withoutFilters[row]) continue;
            key.Clear();
            foreach (string[] column in texts) key.Append(column[row].Length).Append(':').Append(column[row]);
            string combination = key.ToString();
            if (!combinations.TryGetValue(combination, out var known)) combinations.Add(combination, (row, kept[row]));
            else if (known.IsKept != kept[row]) return PivotAmbiguousItemReason;
        }
        if ((long)combinations.Values.Count(item => item.IsKept) * columns.Count > MaximumPivotConditions) return PivotConditionReason;
        int firstColumn = (int)source.Start.Column!.Value;
        foreach ((int row, bool isKept) in combinations.Values) {
            if (!isKept) continue;
            var conditions = new List<OdsDataPilotCondition>();
            for (int index = 0; index < columns.Count; index++) {
                if (readColumn(columns[index]).GetConditions(columns[index] - firstColumn, texts[index][row], isEqual: true) is not { Count: 1 } condition)
                    return PivotAmbiguousItemReason;
                conditions.AddRange(condition);
            }
            recordFilter.Add(conditions);
        }
        return null;
    }

    /// <summary>
    /// Leaves out the records of hidden numbers, dates and blank cells as well, because readers name such items in their own language and format
    /// and would show them again.
    /// </summary>
    private static string? PlanHiddenValues(SpreadsheetRangeReference source, Dictionary<string, int> headers, Func<int, PivotSourceColumn> readColumn,
        List<(string Name, string Orientation, string? Function, OdsDataPilotFieldSettings? Settings)> fields,
        List<IReadOnlyList<OdsDataPilotCondition>> recordFilter) {
        var conditions = new List<OdsDataPilotCondition>();
        foreach (var field in fields) {
            if (field.Function != null || field.Settings is not { Groups: null, HiddenMembers.Count: > 0 } settings
                || !headers.TryGetValue(field.Name, out int column)) continue;
            foreach (string item in settings.HiddenMembers) {
                if (readColumn(column).GetConditions(column - (int)source.Start.Column!.Value, item, isEqual: false) is { } values)
                    conditions.AddRange(values.Where(value => value.Text == null));
            }
        }
        if (conditions.Count == 0) return null;
        if (recordFilter.Count == 0) {
            recordFilter.Add(conditions);
            return null;
        }
        // Every alternative repeats the conditions.
        if ((long)conditions.Count * recordFilter.Count + recordFilter.Sum(item => item.Count) > MaximumPivotConditions) return PivotConditionReason;
        for (int index = 0; index < recordFilter.Count; index++) recordFilter[index] = recordFilter[index].Concat(conditions).ToList();
        return null;
    }

    /// <summary>Plans a field whose items were grouped by hand; returns why the pivot cannot be translated, or null.</summary>
    private static string? PlanHandPickedGroups(ExcelPivotTableInfo pivot, ExcelPivotGroupingInfo grouping, ExcelPivotFieldInfo? info,
        string baseName, PivotSourceColumn source, ref long remainingGroupItems, out OdsDataPilotFieldSettings? settings) {
        settings = null;
        const string reason = "Pivots with groups of hand-picked items that are grouped again, contain blank cells or share a name are not translated.";
        if (grouping.HandPickedMembers is not IReadOnlyList<KeyValuePair<string, int>> members
            || string.Equals(baseName, grouping.FieldName, StringComparison.OrdinalIgnoreCase)
            || pivot.Groupings.Any(other => string.Equals(other.FieldName, baseName, StringComparison.OrdinalIgnoreCase))) return reason;
        if (members.Count > remainingGroupItems) return PivotLimitReason;
        remainingGroupItems -= members.Count;
        var texts = new List<string>?[grouping.GroupItems.Count];
        var items = new int[texts.Length];
        foreach (KeyValuePair<string, int> member in members) {
            if (member.Value >= texts.Length) return reason;
            if (!source.TryFindText(member.Key, out string? text)) return PivotAmbiguousItemReason;
            items[member.Value]++;
            // A member that the data no longer has belongs to no group.
            if (text != null) (texts[member.Value] ??= new List<string>()).Add(text);
        }
        var names = new string?[texts.Length];
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var grouped = new HashSet<string>(StringComparer.Ordinal);
        var groups = new List<KeyValuePair<string, IReadOnlyList<string>>>();
        for (int index = 0; index < texts.Length; index++) {
            if (texts[index] is not List<string> group) continue;
            string caption = grouping.GroupCaptions[index];
            // Excel lists an item that is in no group as a group of its own.
            bool alone = items[index] == 1 && caption == grouping.GroupItems[index];
            if (alone) {
                names[index] = group[0];
            } else {
                if (caption.Length == 0 || group.Contains(string.Empty)) return reason;
                names[index] = caption;
                groups.Add(new KeyValuePair<string, IReadOnlyList<string>>(caption, group));
                grouped.UnionWith(group);
            }
            if (!used.Add(names[index]!)) return reason;
        }
        // An item that the groups don't know yet stays on its own and must not look like a group.
        if (groups.Count == 0 || source.ValuesByText.Keys.Any(text => !grouped.Contains(text) && groups.Any(group =>
            string.Equals(group.Key, text, StringComparison.OrdinalIgnoreCase)))) return reason;
        var positions = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int index = 0; index < names.Length; index++) if (!positions.ContainsKey(grouping.GroupItems[index])) positions.Add(grouping.GroupItems[index], index);
        string? FindName(string item) => positions.TryGetValue(item, out int position) ? names[position] : null;
        string? selected = info?.SelectedItem == null ? null : FindName(info.SelectedItem);
        if (info?.SelectedItem != null && string.IsNullOrEmpty(selected)) return reason;
        settings = new OdsDataPilotFieldSettings {
            SelectedPage = selected,
            HiddenMembers = info?.HiddenItems.Select(FindName).OfType<string>().Distinct(StringComparer.Ordinal).ToList()
                ?? (IReadOnlyList<string>)Array.Empty<string>(),
            Groups = new OdsDataPilotFieldGroups(baseName) { Members = groups }
        };
        return null;
    }
}
