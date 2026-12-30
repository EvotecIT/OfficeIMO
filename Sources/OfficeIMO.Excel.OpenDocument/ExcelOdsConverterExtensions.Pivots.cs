using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const string PivotRangeReason =
        "Pivots whose source or output range is outside the conversion limits, was not completely converted or lies over merged cells are not translated.";
    private const string PivotLimitReason = "Pivots beyond the limit of 1,000,000 source cells and group items in one conversion are not translated.";
    private const string PivotHeaderReason =
        "Pivots whose fields do not each match exactly one header cell of the source range are not translated.";
    private const string PivotNameReason = "Pivots without a name, or with a name that an earlier pivot of the workbook already uses, are not translated.";
    private const string PivotFieldReason = "Pivots without row and column fields, with more than 16 of them, or with a field on two axes are not translated.";

    private static int ConvertExcelPivots(ExcelDocument source, ExcelWorkbookInfo snapshot,
        OdsDocument target, ExcelOdsExportOptions options,
        IReadOnlyDictionary<string, HashSet<(int Row, int Column)>> convertedCellsBySheet, Dictionary<string, int> omitted, out int filtered) {
        int converted = 0;
        filtered = 0;
        void Omit(string reason) {
            omitted.TryGetValue(reason, out int count);
            omitted[reason] = count + 1;
        }
        var authoredNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        List<ExcelPivotTableInfo> pivots = source.Sheets.SelectMany(sheet => sheet.GetPivotTables()).ToList();
        if (pivots.Count == 0) return 0;
        var canonicalSheets = source.Sheets.GroupBy(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.First().Name, StringComparer.OrdinalIgnoreCase);
        var pivotSheets = source.Sheets.GroupBy(sheet => sheet.Name, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
        var plans = new List<(ExcelPivotTableInfo Pivot, ExcelPivotFootprint Ranges)>();
        var neededHeaderRows = new Dictionary<string, HashSet<int>>(StringComparer.Ordinal);
        var neededRanges = new Dictionary<string, List<PivotRangeIndex.Entry>>(StringComparer.Ordinal);
        foreach (ExcelPivotTableInfo pivot in pivots) {
            if (pivot.SourceSheet == null || pivot.SourceRange == null) {
                Omit("Pivots that take their data from a table, a named range, another workbook or a data connection are not translated.");
                continue;
            }
            if (!canonicalSheets.TryGetValue(pivot.SourceSheet, out string? sourceSheetName)
                || ExcelPivotFootprint.TryCreate(pivot, sourceSheetName, options) is not ExcelPivotFootprint ranges) {
                Omit(PivotRangeReason);
                continue;
            }
            plans.Add((pivot, ranges));
            if (!neededHeaderRows.TryGetValue(sourceSheetName, out HashSet<int>? rows)) {
                rows = new HashSet<int>();
                neededHeaderRows.Add(sourceSheetName, rows);
            }
            rows.Add((int)ranges.Source.Start.Row!.Value);
            AddRange(sourceSheetName, ranges.Source.Start.Row.Value, ranges.Source.End!.Row!.Value,
                ranges.Source.Start.Column!.Value, ranges.Source.End.Column!.Value);
            AddRange(pivot.SheetName, ranges.FirstRow, ranges.LastRow, ranges.FirstColumn, ranges.LastColumn);
        }
        void AddRange(string sheet, long firstRow, long lastRow, long firstColumn, long lastColumn) {
            if (!neededRanges.TryGetValue(sheet, out List<PivotRangeIndex.Entry>? ranges)) {
                ranges = new List<PivotRangeIndex.Entry>();
                neededRanges.Add(sheet, ranges);
            }
            ranges.Add(new PivotRangeIndex.Entry(firstRow, lastRow, firstColumn, lastColumn));
        }
        var rangeIndexes = neededRanges.ToDictionary(pair => pair.Key,
            pair => new PivotRangeIndex(pair.Value), StringComparer.Ordinal);
        var mergeIndexes = snapshot.Worksheets.ToDictionary(sheet => sheet.Name,
            sheet => new PivotRangeIndex(sheet.MergedRanges.Select(merge =>
                new PivotRangeIndex.Entry(merge.StartRow, merge.EndRow, merge.StartColumn, merge.EndColumn))),
            StringComparer.Ordinal);
        long remainingIndexWork = 32_000_000;
        var omittedCellsBySheet = new Dictionary<string, List<(int Row, int Column)>>(StringComparer.Ordinal);
        var headersBySheet = new Dictionary<string, Dictionary<int, List<(int Column, string Name)>>>(StringComparer.Ordinal);
        SharedStringCache? sharedStrings = null;
        foreach (ExcelWorksheetInfo worksheet in snapshot.Worksheets) {
            if (!rangeIndexes.TryGetValue(worksheet.Name, out PivotRangeIndex? rangeIndex)) continue;
            if (!convertedCellsBySheet.TryGetValue(worksheet.Name, out HashSet<(int Row, int Column)>? convertedCells)) continue;
            ExcelSheet? sourceSheet = source.Sheets.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, worksheet.Name, StringComparison.Ordinal));
            var omittedCells = new List<(int Row, int Column)>();
            var headerRows = new Dictionary<int, List<(int Column, string Name)>>();
            neededHeaderRows.TryGetValue(worksheet.Name, out HashSet<int>? neededRows);
            foreach (ExcelCellInfo cell in worksheet.Cells) {
                bool relevant = rangeIndex.Intersects(cell.Row, cell.Row, cell.Column, cell.Column, ref remainingIndexWork);
                if (remainingIndexWork <= 0) {
                    foreach (var _ in plans) Omit(PivotRangeReason);
                    return 0;
                }
                if (!relevant) continue;
                if (!convertedCells.Contains((cell.Row, cell.Column))) omittedCells.Add((cell.Row, cell.Column));
                if (neededRows?.Contains(cell.Row) == true && sourceSheet != null
                    && sourceSheet.TryGetCellText(cell.Row, cell.Column,
                        sharedStrings ??= sourceSheet.BuildCellTextSharedStringSnapshot(), out string? text)
                    && !string.IsNullOrWhiteSpace(text)) {
                    if (!headerRows.TryGetValue(cell.Row, out List<(int Column, string Name)>? headers)) {
                        headers = new List<(int Column, string Name)>();
                        headerRows.Add(cell.Row, headers);
                    }
                    headers.Add((cell.Column, text.Trim()));
                }
            }
            omittedCells.Sort((left, right) => left.Row != right.Row
                ? left.Row.CompareTo(right.Row) : left.Column.CompareTo(right.Column));
            omittedCellsBySheet.Add(worksheet.Name, omittedCells);
            headersBySheet.Add(worksheet.Name, headerRows);
        }
        long remainingGroupItems = 1_000_000;
        var sourceColumns = new Dictionary<(string Sheet, long FirstRow, long LastRow, long Column), PivotSourceColumn>();
        var rowRuns = new Dictionary<string, IReadOnlyList<OdsRowRun>>(StringComparer.Ordinal);
        foreach ((ExcelPivotTableInfo pivot, ExcelPivotFootprint ranges) in plans) {
            string? reason = GetUnsupportedPivotContent(pivot);
            if (reason == null && (string.IsNullOrWhiteSpace(pivot.Name) || authoredNames.Contains(pivot.Name))) reason = PivotNameReason;
            Dictionary<string, int>? headers = null;
            if (reason == null && !PivotRangesRetained(ranges, pivot.SheetName, omittedCellsBySheet, mergeIndexes, ref remainingIndexWork))
                reason = PivotRangeReason;
            if (reason == null && (headers = ReadPivotHeaders(ranges, target, headersBySheet)) == null) reason = PivotHeaderReason;
            if (reason != null) {
                Omit(reason);
                continue;
            }
            PivotSourceColumn ReadColumn(int column) {
                var key = (ranges.SourceSheet, ranges.Source.Start.Row!.Value, ranges.Source.End!.Row!.Value, (long)column);
                if (sourceColumns.TryGetValue(key, out PivotSourceColumn? values)) return values;
                if (!rowRuns.TryGetValue(ranges.SourceSheet, out IReadOnlyList<OdsRowRun>? rows)) {
                    rows = target.GetSheet(ranges.SourceSheet)!.RowRuns;
                    rowRuns.Add(ranges.SourceSheet, rows);
                }
                values = PivotSourceColumn.Read(rows, ranges.Source, column - 1);
                sourceColumns.Add(key, values);
                return values;
            }
            // Every field is planned first, so a pivot that cannot be completed leaves nothing behind.
            var fields = new List<(string Name, string Orientation, string? Function, OdsDataPilotFieldSettings? Settings)>();
            reason = PlanPivotFields(pivot, headers!, ReadColumn, fields, ref remainingGroupItems);
            var recordFilter = new List<IReadOnlyList<OdsDataPilotCondition>>();
            if (reason == null && pivot.Filters.Count != 0) reason = PlanPivotFilters(pivot, pivotSheets[pivot.SheetName], ranges.Source, headers!, ReadColumn,
                column => PivotSourceColumn.ReadTexts(rowRuns[ranges.SourceSheet], ranges.Source, column - 1), fields, recordFilter);
            if (reason == null) reason = PlanHiddenValues(ranges.Source, headers!, ReadColumn, fields, recordFilter);
            if (reason != null) {
                Omit(reason);
                continue;
            }
            OdsDataPilotTable authored = target.AddDataPilotTable(pivot.Name,
                SpreadsheetAddressConverter.ExcelRangeToOpenAddress(pivot.SourceRange!, ranges.SourceSheet),
                SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                    SpreadsheetAddressConverter.ToA1((int)ranges.FirstRow, (int)ranges.FirstColumn) + ":"
                    + SpreadsheetAddressConverter.ToA1((int)ranges.LastRow, (int)ranges.LastColumn), pivot.SheetName));
            authored.GrandTotal = pivot.RowGrandTotals != false
                ? pivot.ColumnGrandTotals != false ? "both" : "row"
                : pivot.ColumnGrandTotals != false ? "column" : "none";
            foreach (var field in fields) authored.AppendField(field.Name, field.Orientation, field.Function, field.Settings);
            if (recordFilter.Count > 0) authored.SetRecordFilter(recordFilter);
            authoredNames.Add(pivot.Name);
            converted++;
            if (pivot.Filters.Count != 0) filtered++;
        }
        return converted;
    }

    private static string? GetUnsupportedPivotContent(ExcelPivotTableInfo pivot) {
        int axisFields = pivot.RowSourceFields.Count + pivot.ColumnSourceFields.Count;
        if (axisFields == 0 || axisFields > 16 || pivot.PageFields.Count > 16
            || pivot.RowSourceFields.Concat(pivot.ColumnSourceFields).Concat(pivot.PageFields)
                .Distinct(StringComparer.OrdinalIgnoreCase).Count() != axisFields + pivot.PageFields.Count) return PivotFieldReason;
        if (pivot.DataFields.Count == 0) return "Pivots without values are not translated.";
        if (pivot.DataFields.Any(field => field.HasNewerShowDataAs))
            return "Pivots that show a value as a share of its parent, a rank or a running percentage are not translated.";
        if (pivot.DataFields.Any(field => pivot.CalculatedFields.Any(calculated =>
            string.Equals(calculated.Name, field.FieldName, StringComparison.OrdinalIgnoreCase))))
            return "Pivots with calculated fields are not translated; ODF data pilots have no such fields.";
        return pivot.Fields.Any(item => item.SubtotalCaption != null || item.InsertPageBreak == true || item.InsertBlankRow == true)
            ? "Pivots with own subtotal captions, blank lines or page breaks after items are not translated." : null;
    }

    /// <summary>Plans the ODF fields of a pivot; returns why the pivot cannot be translated, or null.</summary>
    private static string? PlanPivotFields(ExcelPivotTableInfo pivot, Dictionary<string, int> headers, Func<int, PivotSourceColumn> readColumn,
        List<(string Name, string Orientation, string? Function, OdsDataPilotFieldSettings? Settings)> fields, ref long remainingGroupItems) {
        var infos = new Dictionary<string, ExcelPivotFieldInfo>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelPivotFieldInfo info in pivot.Fields) if (!infos.ContainsKey(info.FieldName)) infos.Add(info.FieldName, info);
        foreach ((IReadOnlyList<string> names, string orientation) in new[] {
            (pivot.ColumnSourceFields, "column"), (pivot.RowSourceFields, "row"), (pivot.PageFields, "page") }) {
            int first = fields.Count;
            foreach (string name in names) {
                infos.TryGetValue(name, out ExcelPivotFieldInfo? info);
                string? reason = PlanPivotAxisField(pivot, name, info, headers, readColumn, ref remainingGroupItems, out OdsDataPilotFieldSettings? settings);
                if (reason != null) return reason;
                fields.Add((name, orientation, null, settings));
            }
            // Several values form a field of their own, which stands on one of the axes.
            bool valuesOnRows = pivot.ValuesAxis == ExcelPivotTableAxis.AxisRow;
            if (pivot.DataFields.Count > 1 && orientation == (valuesOnRows ? "row" : "column")) {
                int position = Math.Min(Math.Max(pivot.ValuesAxisPosition ?? names.Count, 0), names.Count);
                fields.Insert(first + position, (string.Empty, orientation, null, new OdsDataPilotFieldSettings { IsDataLayout = true }));
            }
        }
        foreach (ExcelPivotDataFieldInfo data in pivot.DataFields) {
            if (!headers.ContainsKey(data.FieldName)) return PivotHeaderReason;
            if (!TryMapPivotFunction(data.Function, out string? function)) return "Pivots with an unknown summary function are not translated.";
            if (!TryMapShowDataAs(pivot, data, headers, out OdsDataPilotFieldReference? reference))
                return "Pivots that show a value relative to one named item of a field are not translated.";
            fields.Add((data.FieldName, "data", function, reference == null ? null : new OdsDataPilotFieldSettings { Reference = reference }));
        }
        return null;
    }

    private static string? PlanPivotAxisField(ExcelPivotTableInfo pivot, string name, ExcelPivotFieldInfo? info,
        Dictionary<string, int> headers, Func<int, PivotSourceColumn> readColumn, ref long remainingGroupItems, out OdsDataPilotFieldSettings? settings) {
        settings = null;
        ExcelPivotGroupingInfo? grouping = pivot.Groupings.FirstOrDefault(item =>
            string.Equals(item.FieldName, name, StringComparison.OrdinalIgnoreCase));
        bool filtered = info != null && (info.HiddenItems.Count > 0 || info.SelectedItem != null);
        if (grouping == null) {
            if (!headers.TryGetValue(name, out int column)) return PivotHeaderReason;
            if (!filtered) return null;
            PivotSourceColumn values = readColumn(column);
            // A hidden item that the data no longer has hides nothing.
            var hidden = new List<string>();
            foreach (string item in info!.HiddenItems.Distinct(StringComparer.Ordinal)) {
                if (!values.TryFindText(item, out string? text)) return PivotAmbiguousItemReason;
                if (text != null) hidden.Add(text);
            }
            string? selected = null;
            if (info.SelectedItem != null) {
                if (!values.TryFindText(info.SelectedItem, out selected)) return PivotAmbiguousItemReason;
                if (selected == null) return "Pivots whose page filter selects an item that the source data does not contain are not translated.";
                // ODF selects no item by an empty name, so a filter for blank cells hides all the others.
                if (selected.Length == 0) hidden = values.ValuesByText.Keys.ToList();
            }
            settings = new OdsDataPilotFieldSettings { SelectedPage = string.IsNullOrEmpty(selected) ? null : selected, HiddenMembers = hidden };
            return null;
        }
        // Excel leaves out the kind of number groups, its default.
        bool numbers = grouping.StartNumber.HasValue || grouping.EndNumber.HasValue || grouping.Interval.HasValue;
        int baseIndex = grouping.BaseFieldIndex is uint index && index < pivot.Fields.Count ? (int)index : -1;
        string baseName = baseIndex < 0 ? name : pivot.Fields[baseIndex].FieldName;
        if (!headers.TryGetValue(baseName, out int baseColumn)
            || !string.Equals(name, baseName, StringComparison.OrdinalIgnoreCase) && headers.ContainsKey(name)) return PivotHeaderReason;
        if ((grouping.GroupBy ?? (numbers ? ExcelPivotGroupBy.Range : null)) is not ExcelPivotGroupBy groupBy)
            return PlanHandPickedGroups(pivot, grouping, info, baseName, readColumn(baseColumn), ref remainingGroupItems, out settings);
        const string groupReason = "Pivots whose number or date groups do not fit the values of the source data are not translated.";
        PivotSourceColumn source = readColumn(baseColumn);
        PivotGroupRange? range = PivotGroupRange.Create(groupBy, source, grouping.StartNumber, grouping.EndNumber, grouping.Interval,
            grouping.StartDate, grouping.EndDate);
        if (range == null) return groupReason;
        int groupCount = range.Count;
        if (groupCount > remainingGroupItems) return PivotLimitReason;
        remainingGroupItems -= groupCount;
        IReadOnlyList<string>? labels = grouping.GroupItems.Count == groupCount ? grouping.GroupItems : range.GetNames(name);
        if (labels == null || labels.Count != groupCount) return groupReason;
        if (filtered) {
            var known = new HashSet<string>(labels, StringComparer.Ordinal);
            if (info!.SelectedItem != null && (info.SelectedItem.Length == 0 || !known.Contains(info.SelectedItem))
                || info.HiddenItems.Any(item => !known.Contains(item))) return groupReason;
        }
        var members = new SortedDictionary<int, List<string>>();
        foreach (KeyValuePair<string, List<OdsCellValue>> values in source.ValuesByText) {
            // Values that look alike can belong to different groups.
            foreach (int position in values.Value.Select(range.IndexOf).Distinct()) {
                if (position < 0) continue;
                if (!members.TryGetValue(position, out List<string>? names)) members.Add(position, names = new List<string>());
                names.Add(values.Key);
            }
        }
        settings = new OdsDataPilotFieldSettings {
            SelectedPage = info?.SelectedItem,
            HiddenMembers = info?.HiddenItems.Distinct(StringComparer.Ordinal).ToList() ?? (IReadOnlyList<string>)Array.Empty<string>(),
            Groups = new OdsDataPilotFieldGroups(baseName) {
                HasBounds = true,
                GroupedBy = groupBy == ExcelPivotGroupBy.Range ? null : groupBy.ToString().ToLowerInvariant(),
                Start = grouping.AutoStart != false ? null : groupBy == ExcelPivotGroupBy.Range
                    ? InvariantNumberText.Get(range.Start) : FormatPivotGroupDate(grouping.StartDate),
                End = grouping.AutoEnd != false ? null : groupBy == ExcelPivotGroupBy.Range
                    ? InvariantNumberText.Get(range.End) : FormatPivotGroupDate(grouping.EndDate),
                Step = groupBy == ExcelPivotGroupBy.Range ? grouping.Interval ?? 1
                    : groupBy == ExcelPivotGroupBy.Days && grouping.Interval > 1 ? grouping.Interval : null,
                Members = members.Select(group => new KeyValuePair<string, IReadOnlyList<string>>(labels[group.Key], group.Value)).ToList()
            }
        };
        return null;
    }

    private static string? FormatPivotGroupDate(DateTime? date) => date?.ToString(
        date.Value.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);

    // Excel numbers these two relative items after the largest number of items that a field can have.
    private const uint PreviousPivotItem = 1048828, NextPivotItem = 1048829;

    private static bool TryMapShowDataAs(ExcelPivotTableInfo pivot, ExcelPivotDataFieldInfo data, Dictionary<string, int> headers,
        out OdsDataPilotFieldReference? reference) {
        reference = null;
        (string Type, bool NeedsField, bool NeedsItem)? mapped = data.ShowDataAs switch {
            ExcelPivotShowDataAs.Difference => ("member-difference", true, true),
            ExcelPivotShowDataAs.Percent => ("member-percentage", true, true),
            ExcelPivotShowDataAs.PercentageDifference => ("member-percentage-difference", true, true),
            ExcelPivotShowDataAs.RunTotal => ("running-total", true, false),
            ExcelPivotShowDataAs.PercentOfRow => ("row-percentage", false, false),
            ExcelPivotShowDataAs.PercentOfColumn => ("column-percentage", false, false),
            ExcelPivotShowDataAs.PercentOfTotal => ("total-percentage", false, false),
            ExcelPivotShowDataAs.Index => ("index", false, false),
            _ => null
        };
        if (mapped == null) return true;
        string field = data.BaseField is int index && index >= 0 && index < pivot.Fields.Count ? pivot.Fields[index].FieldName : string.Empty;
        if (mapped.Value.NeedsField && !headers.ContainsKey(field)
            || mapped.Value.NeedsItem && data.BaseItem is not (PreviousPivotItem or NextPivotItem)) return false;
        reference = new OdsDataPilotFieldReference(mapped.Value.Type, mapped.Value.NeedsField ? field : string.Empty,
            data.BaseItem == NextPivotItem ? "next" : "previous");
        return true;
    }

    /// <summary>The source range of an Excel pivot and the cells that it takes in ODF, on the sheet of the pivot.</summary>
    private sealed class ExcelPivotFootprint {
        private ExcelPivotFootprint(string sourceSheet, SpreadsheetRangeReference source) {
            SourceSheet = sourceSheet;
            Source = source;
        }

        internal string SourceSheet { get; }
        internal SpreadsheetRangeReference Source { get; }
        internal long FirstRow { get; private set; }
        internal long LastRow { get; private set; }
        internal long FirstColumn { get; private set; }
        internal long LastColumn { get; private set; }

        internal static ExcelPivotFootprint? TryCreate(ExcelPivotTableInfo pivot, string sourceSheet, ExcelOdsExportOptions options) {
            if (!SpreadsheetRangeReference.TryParse(pivot.SourceRange, SpreadsheetAddressDialect.ExcelA1,
                    out SpreadsheetRangeReference? source)
                || !SpreadsheetRangeReference.TryParse(pivot.Location, SpreadsheetAddressDialect.ExcelA1,
                    out SpreadsheetRangeReference? destination)
                || !source!.IsRange || !source.Start.IsCell || !source.End!.IsCell
                || !destination!.Start.IsCell || destination.IsRange && !destination.End!.IsCell) return null;
            SpreadsheetCellReference corner = destination.End ?? destination.Start;
            if (source.End.Row > options.MaxRows || source.End.Column > options.MaxColumns
                || corner.Row > options.MaxRows || corner.Column > options.MaxColumns
                || source.End.Row < source.Start.Row || source.End.Column < source.Start.Column
                || corner.Row < destination.Start.Row || corner.Column < destination.Start.Column) return null;
            var result = new ExcelPivotFootprint(sourceSheet, source) {
                FirstRow = destination.Start.Row!.Value, LastRow = corner.Row!.Value,
                FirstColumn = destination.Start.Column!.Value, LastColumn = corner.Column!.Value
            };
            // Excel leaves the page filters and the empty row below them out of the location, ODF counts them in.
            long filterRows = pivot.PageFields.Count == 0 ? 0 : (pivot.PageRows ?? (uint)pivot.PageFields.Count) + 1L;
            long firstRow = result.FirstRow - filterRows, lastRow = result.LastRow;
            if (firstRow < 1) {
                firstRow = result.FirstRow;
                lastRow += filterRows;
            }
            // ODF has no compact layout: every row field takes a column of its own.
            // Filters that Excel puts next to each other take a row each as well.
            long stackedFilterRows = pivot.PageFields.Count == 0 ? 0 : pivot.PageFields.Count + 1L;
            lastRow = Math.Min(options.MaxRows, Math.Max(lastRow, firstRow + Math.Max(filterRows, stackedFilterRows) + 1));
            long lastColumn = Math.Min(options.MaxColumns, Math.Max(result.LastColumn, result.FirstColumn - 1 + Math.Max(
                pivot.PageFields.Count > 0 ? 2 : 1, pivot.RowSourceFields.Count + pivot.ColumnSourceFields.Count + pivot.DataFields.Count)));
            if (!string.Equals(sourceSheet, pivot.SheetName, StringComparison.Ordinal)
                || !PivotFootprintsOverlap(source.Start.Row!.Value, source.End.Row!.Value, source.Start.Column!.Value, source.End.Column!.Value,
                    firstRow, lastRow, result.FirstColumn, lastColumn)) {
                result.FirstRow = firstRow;
                result.LastRow = lastRow;
                result.LastColumn = lastColumn;
            }
            return result;
        }
    }

    private static bool PivotRangesRetained(ExcelPivotFootprint ranges, string pivotSheet,
        IReadOnlyDictionary<string, List<(int Row, int Column)>> omittedCellsBySheet,
        IReadOnlyDictionary<string, PivotRangeIndex> mergeIndexes, ref long remainingIndexWork) =>
        !HasOmittedCell(omittedCellsBySheet, ranges.SourceSheet, ranges.Source.Start.Row!.Value, ranges.Source.End!.Row!.Value,
            ranges.Source.Start.Column!.Value, ranges.Source.End.Column!.Value)
        && !HasOmittedCell(omittedCellsBySheet, pivotSheet, ranges.FirstRow, ranges.LastRow, ranges.FirstColumn, ranges.LastColumn)
        && mergeIndexes.TryGetValue(pivotSheet, out PivotRangeIndex? merges)
        && !merges.Intersects(ranges.FirstRow, ranges.LastRow, ranges.FirstColumn, ranges.LastColumn, ref remainingIndexWork);

    private static bool HasOmittedCell(IReadOnlyDictionary<string, List<(int Row, int Column)>> omittedCellsBySheet, string sheet,
        long firstRow, long lastRow, long firstColumn, long lastColumn) {
        if (!omittedCellsBySheet.TryGetValue(sheet, out List<(int Row, int Column)>? omitted)) return true;
        int low = 0, high = omitted.Count;
        while (low < high) {
            int middle = low + (high - low) / 2;
            if (omitted[middle].Row < firstRow) low = middle + 1;
            else high = middle;
        }
        for (int index = low; index < omitted.Count && omitted[index].Row <= lastRow; index++) {
            if (omitted[index].Column >= firstColumn && omitted[index].Column <= lastColumn) return true;
        }
        return false;
    }

    /// <summary>The column of every header of the source range; null unless each column has a header of its own that ODF keeps as it is.</summary>
    private static Dictionary<string, int>? ReadPivotHeaders(ExcelPivotFootprint ranges, OdsDocument target,
        IReadOnlyDictionary<string, Dictionary<int, List<(int Column, string Name)>>> headersBySheet) {
        long row = ranges.Source.Start.Row!.Value, firstColumn = ranges.Source.Start.Column!.Value, lastColumn = ranges.Source.End!.Column!.Value;
        OdsSheet? sheet = target.GetSheet(ranges.SourceSheet);
        if (sheet == null || !headersBySheet.TryGetValue(ranges.SourceSheet, out Dictionary<int, List<(int Column, string Name)>>? rows)
            || !rows.TryGetValue((int)row, out List<(int Column, string Name)>? cells)) return null;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var headers = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach ((int column, string name) in cells) {
            if (column < firstColumn || column > lastColumn) continue;
            if (!names.Add(name) || !string.Equals(sheet.Cell(row - 1, column - 1).Text, name, StringComparison.Ordinal)) return null;
            headers.Add(name, column);
        }
        return headers.Count == lastColumn - firstColumn + 1 ? headers : null;
    }

    private static bool TryMapPivotFunction(ExcelPivotDataFunction function, out string? result) {
        result = function switch {
            ExcelPivotDataFunction.Sum => "sum",
            ExcelPivotDataFunction.Count => "count",
            ExcelPivotDataFunction.CountNumbers => "countnums",
            ExcelPivotDataFunction.Average => "average",
            ExcelPivotDataFunction.Minimum => "min",
            ExcelPivotDataFunction.Maximum => "max",
            ExcelPivotDataFunction.Product => "product",
            ExcelPivotDataFunction.StandardDeviation => "stdev",
            ExcelPivotDataFunction.StandardDeviationP => "stdevp",
            ExcelPivotDataFunction.Variance => "var",
            ExcelPivotDataFunction.VarianceP => "varp",
            _ => null
        };
        return result != null;
    }
}
