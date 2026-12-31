using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const string PivotSettingsReason =
        "Data pilots with a source other than a cell range, filters, descending or data sorting, own subtotals or settings outside ODF are not translated.";

    private static int ConvertOdsDataPilots(OdsDocument source,
        IReadOnlyList<(OdsSheet Source, ExcelSheet Target)> sheets,
        OdsExcelExportOptions options,
        IReadOnlyDictionary<string, List<long>> convertedCellsBySheet, Dictionary<string, int> omitted) {
        int converted = 0;
        void Omit(string reason) {
            omitted.TryGetValue(reason, out int count);
            omitted[reason] = count + 1;
        }
        // The Excel cache scans the source for each pivot. Bound the total work across the conversion.
        long remainingPivotScanCells = 1_000_000;
        var convertedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var generatedEntries = new Dictionary<string, List<PivotRangeIndex.Entry>>(StringComparer.Ordinal);
        IReadOnlyList<OdsDataPilotTable> pivots = source.DataPilotTables;
        foreach (OdsDataPilotTable pivot in pivots) {
            if (!TryGetLocalPivotRanges(pivot, options, out _, out string? sheet, out _, out long row, out long column)
                || sheet == null) continue;
            int width = pivot.Fields.Count(field => !field.IsDataLayout && field.Orientation is "row" or "column" or "data");
            if (width == 0) continue;
            if (!generatedEntries.TryGetValue(sheet, out List<PivotRangeIndex.Entry>? entries)) {
                entries = new List<PivotRangeIndex.Entry>(); generatedEntries.Add(sheet, entries);
            }
            int filters = pivot.Fields.Count(field => field.Orientation == "page");
            entries.Add(new PivotRangeIndex.Entry(row, row + 1 + (filters == 0 ? 0 : filters + 1), column, column + width - 1, pivot));
        }
        var generatedIndexes = generatedEntries.ToDictionary(pair => pair.Key,
            pair => new PivotRangeIndex(pair.Value), StringComparer.Ordinal);
        var mergeIndexes = sheets.GroupBy(pair => pair.Source.Name, StringComparer.Ordinal).ToDictionary(group => group.Key,
            group => new PivotRangeIndex(group.First().Target.GetMergedRanges().Select(merge =>
                new PivotRangeIndex.Entry(merge.StartRow, merge.EndRow, merge.StartColumn, merge.EndColumn))),
            StringComparer.Ordinal);
        long remainingCollisionWork = 1_000_000;
        var sourceFootprints = new List<(string Sheet, long FirstRow, long LastRow, long FirstColumn, long LastColumn)>();
        // Reserve every retained local source before any output is authored, including later pivots.
        foreach (OdsDataPilotTable pivot in pivots) {
            if (SpreadsheetRangeReference.TryParse(pivot.SourceRangeAddress, SpreadsheetAddressDialect.OpenDocument,
                    out SpreadsheetRangeReference? bounds) && bounds?.End != null
                && bounds.Start.IsCell && bounds.End.IsCell && bounds.Start.SheetName != null
                && string.Equals(bounds.Start.SheetName, bounds.End.SheetName, StringComparison.Ordinal)) {
                sourceFootprints.Add((bounds.Start.SheetName, bounds.Start.Row!.Value, bounds.End.Row!.Value,
                    bounds.Start.Column!.Value, bounds.End.Column!.Value));
            }
        }
        var sourceIndexes = sourceFootprints.GroupBy(item => item.Sheet, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => new PivotRangeIndex(group.Select(item =>
                new PivotRangeIndex.Entry(item.FirstRow, item.LastRow, item.FirstColumn, item.LastColumn))), StringComparer.Ordinal);
        var rowRunsBySheet = new Dictionary<OdsSheet, IReadOnlyList<OdsRowRun>>();
        foreach (OdsDataPilotTable pivot in pivots) {
            string? reason = pivot.HasUnreadSettings ? PivotSettingsReason
                : string.IsNullOrWhiteSpace(pivot.Name) || pivot.Name != pivot.Name.Trim() || convertedNames.Contains(pivot.Name) ? PivotNameReason
                : GetUnsupportedPilotSettings(pivot);
            if (reason != null) {
                Omit(reason);
                continue;
            }
            if (!TryGetLocalPivotRanges(pivot, options, out string? sourceSheetName, out string? targetSheetName, out string? sourceRange,
                    out long destinationRow, out long destinationColumn)
                || !SpreadsheetRangeReference.TryParse(pivot.SourceRangeAddress, SpreadsheetAddressDialect.OpenDocument,
                    out SpreadsheetRangeReference? sourceBounds) || sourceBounds?.End == null
                || !SpreadsheetRangeReference.TryParse(pivot.TargetRangeAddress, SpreadsheetAddressDialect.OpenDocument,
                    out SpreadsheetRangeReference? targetBounds) || targetBounds?.End == null) {
                Omit(PivotRangeReason);
                continue;
            }
            long sourceRows = sourceBounds.End.Row!.Value - sourceBounds.Start.Row!.Value + 1;
            long sourceColumns = sourceBounds.End.Column!.Value - sourceBounds.Start.Column!.Value + 1;
            long targetRows = targetBounds.End.Row!.Value - targetBounds.Start.Row!.Value + 1;
            long targetColumns = targetBounds.End.Column!.Value - targetBounds.Start.Column!.Value + 1;
            (OdsSheet Source, ExcelSheet Target) sourcePair = sheets.FirstOrDefault(item =>
                string.Equals(item.Source.Name, sourceSheetName, StringComparison.Ordinal));
            (OdsSheet Source, ExcelSheet Target) targetPair = sheets.FirstOrDefault(item =>
                string.Equals(item.Source.Name, targetSheetName, StringComparison.Ordinal));
            bool RetainsRange(OdsSheet sheet, string address, long area) {
                if (!convertedCellsBySheet.TryGetValue(sheet.Name, out List<long>? convertedCells)) return false;
                // Debit only scans actually attempted; a rejected range must not consume the next pivot's budget.
                remainingPivotScanCells -= area;
                return PivotRangeRetained(GetRowRuns(sheet), address, convertedCells);
            }
            IReadOnlyList<OdsRowRun> GetRowRuns(OdsSheet sheet) {
                if (!rowRunsBySheet.TryGetValue(sheet, out IReadOnlyList<OdsRowRun>? rows)) {
                    rows = sheet.RowRuns;
                    rowRunsBySheet.Add(sheet, rows);
                }
                return rows;
            }
            if (sourcePair.Target == null || targetPair.Target == null
                || sourceRows > remainingPivotScanCells / sourceColumns
                || targetRows > (remainingPivotScanCells - sourceRows * sourceColumns) / targetColumns
                || !RetainsRange(sourcePair.Source, pivot.SourceRangeAddress!, sourceRows * sourceColumns)
                || !RetainsRange(targetPair.Source, pivot.TargetRangeAddress!, targetRows * targetColumns)) {
                Omit(PivotRangeReason);
                continue;
            }
            IReadOnlyList<OdsRowRun> rowRuns = GetRowRuns(sourcePair.Source);
            Dictionary<string, int>? headers = ReadPivotHeaders(rowRuns, sourceBounds, sourcePair.Target);
            if (headers == null) {
                Omit(PivotHeaderReason);
                continue;
            }
            var values = new Dictionary<int, PivotSourceColumn>();
            var pivotOptions = new ExcelPivotTableOptions { Name = pivot.Name, Layout = ExcelPivotLayout.Outline };
            reason = PlanExcelPivot(pivot, headers, column => {
                if (!values.TryGetValue(column, out PivotSourceColumn? read)) {
                    read = PivotSourceColumn.Read(rowRuns, sourceBounds, sourceBounds.Start.Column!.Value - 1 + column);
                    values.Add(column, read);
                }
                return read;
            }, pivotOptions, ref remainingPivotScanCells);
            if (reason != null) {
                Omit(reason);
                continue;
            }
            long outputFirstRow = destinationRow;
            // Excel places the table below its filters and an empty row; ODF counts them in.
            if (pivotOptions.PageFields.Count > 0) destinationRow += pivotOptions.PageFields.Count + 1;
            long generatedLastRow = destinationRow + 1;
            long generatedLastColumn = destinationColumn + pivotOptions.RowFields.Count + pivotOptions.ColumnFields.Count
                + pivotOptions.DataFields.Count - 1;
            if (generatedLastRow > Math.Min(options.MaxRows, 1_048_576)
                || generatedLastColumn > Math.Min(options.MaxColumns, 16_384)
                || generatedLastRow > targetBounds.End.Row!.Value
                || generatedLastColumn > targetBounds.End.Column!.Value
                || mergeIndexes[targetPair.Source.Name].Intersects(outputFirstRow, generatedLastRow,
                    destinationColumn, generatedLastColumn, ref remainingCollisionWork)
                || generatedIndexes.TryGetValue(targetPair.Source.Name, out PivotRangeIndex? generatedIndex)
                    && generatedIndex.Intersects(outputFirstRow, generatedLastRow, destinationColumn, generatedLastColumn, ref remainingCollisionWork)
                || generatedIndexes.TryGetValue(sourcePair.Source.Name, out PivotRangeIndex? sourceSheetOutputs)
                    && sourceSheetOutputs.Intersects(sourceBounds.Start.Row!.Value, sourceBounds.End.Row!.Value,
                        sourceBounds.Start.Column!.Value, sourceBounds.End.Column!.Value, ref remainingCollisionWork)
                || sourceIndexes.TryGetValue(targetPair.Source.Name, out PivotRangeIndex? sourceIndex)
                    && sourceIndex.Intersects(outputFirstRow, generatedLastRow, destinationColumn, generatedLastColumn, ref remainingCollisionWork)) {
                Omit("Data pilots whose output does not fit its target range, or would cover merged cells, source data or another pivot, are not translated.");
                continue;
            }
            try {
                targetPair.Target.AddPivotTable(sourcePair.Target, sourceRange!,
                    SpreadsheetAddressConverter.ToA1((int)destinationRow, (int)destinationColumn), pivotOptions);
                convertedNames.Add(pivot.Name);
                generatedIndexes[targetPair.Source.Name].Enable(pivot);
                converted++;
            } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or NotSupportedException) {
                // The source values do not allow the pivot, for example text in a column that is grouped by date.
                Omit("Data pilots with source values that an Excel pivot cannot use in the same way are not translated.");
            }
        }
        return converted;
    }

    private static bool PivotFootprintsOverlap(long firstRow, long lastRow, long firstColumn, long lastColumn,
        long otherFirstRow, long otherLastRow, long otherFirstColumn, long otherLastColumn) =>
        firstRow <= otherLastRow && lastRow >= otherFirstRow &&
        firstColumn <= otherLastColumn && lastColumn >= otherFirstColumn;

    /// <summary>The position of every source header in the range; null unless each column has a header that Excel reads the same way.</summary>
    private static Dictionary<string, int>? ReadPivotHeaders(IReadOnlyList<OdsRowRun> rowRuns, SpreadsheetRangeReference range, ExcelSheet target) {
        long firstRow = range.Start.Row!.Value - 1;
        long firstColumn = range.Start.Column!.Value - 1;
        long lastColumn = range.End!.Column!.Value - 1;
        OdsRowRun? header = rowRuns.FirstOrDefault(run =>
            firstRow >= run.StartRow && firstRow < SaturatingAdd(run.StartRow, run.RepeatCount));
        if (header == null) return null;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var headers = new Dictionary<string, int>(StringComparer.Ordinal);
        SharedStringCache sharedStrings = target.BuildCellTextSharedStringSnapshot();
        long nextColumn = firstColumn;
        foreach (OdsCellRun cell in header.CellRuns) {
            if (cell.StartColumn > lastColumn) break;
            long end = Math.Min(lastColumn, SaturatingAdd(cell.StartColumn, cell.RepeatCount) - 1);
            if (end < firstColumn) continue;
            long start = Math.Max(cell.StartColumn, firstColumn);
            if (cell.IsCovered || start != nextColumn) return null;
            OdsCellValue value = cell.Value;
            string name = value.DisplayText;
            if (value.Kind == OdsCellValueKind.Empty || string.IsNullOrWhiteSpace(name)
                || name != name.Trim() || !names.Add(name) || end > start
                || !target.TryGetCellText((int)(firstRow + 1), (int)(start + 1), sharedStrings, out string projectedName)
                || !string.Equals(projectedName, name, StringComparison.Ordinal))
                return null;
            headers.Add(name, (int)(start - firstColumn));
            nextColumn = end + 1;
        }
        return nextColumn <= lastColumn ? null : headers;
    }

    /// <summary>Why the settings of a data pilot cannot be translated whatever its cells hold, or null.</summary>
    private static string? GetUnsupportedPilotSettings(OdsDataPilotTable pivot) {
        int axisFields = 0;
        bool hasData = false;
        foreach (OdsDataPilotField item in pivot.Fields) {
            if (item.Orientation == "hidden") continue;
            if (item.ReadSettings() is not OdsDataPilotFieldSettings settings) return PivotSettingsReason;
            bool onAxis = item.Orientation is "row" or "column";
            if (settings.IsDataLayout) {
                if (!onAxis) return PivotSettingsReason;
            } else if (item.Orientation == "data") {
                hasData = true;
                if (!TryMapPivotFunction(item.Function, out _) || !TryMapFieldReference(settings.Reference, null, out _, out _, out _))
                    return PivotSettingsReason;
            } else {
                if (!onAxis && item.Orientation != "page" || item.Function is not (null or "auto")) return PivotSettingsReason;
                if (settings.Groups is OdsDataPilotFieldGroups groups && GetGroupLevel(groups) == null) return PivotGroupKindReason;
                if (onAxis) axisFields++;
            }
        }
        return !hasData ? PivotNoValuesReason : axisFields is 0 or > 16 ? PivotFieldReason : null;
    }

    private const string PivotNoValuesReason = "Data pilots without values are not translated.";
    private const string PivotGroupKindReason = "Data pilots with named groups, or with dates grouped by days or parts of a day, are not translated.";

    private static ExcelPivotGroupBy? GetGroupLevel(OdsDataPilotFieldGroups groups) => groups.GroupedBy switch {
        null when groups.HasBounds => ExcelPivotGroupBy.Range,
        "months" => ExcelPivotGroupBy.Months,
        "quarters" => ExcelPivotGroupBy.Quarters,
        "years" => ExcelPivotGroupBy.Years,
        _ => null
    };

    /// <summary>Plans the Excel pivot of a data pilot; returns why it cannot be translated, or null.</summary>
    private static string? PlanExcelPivot(OdsDataPilotTable pivot, Dictionary<string, int> headers, Func<int, PivotSourceColumn> readColumn,
        ExcelPivotTableOptions result, ref long remainingItems) {
        var rows = new List<string>();
        var columns = new List<string>();
        var pages = new List<string>();
        var data = new List<ExcelPivotDataField>();
        var captions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var groups = new Dictionary<string, List<(ExcelPivotGroupBy Level, OdsDataPilotFieldGroups Groups)>>(StringComparer.Ordinal);
        var plainFields = new HashSet<string>(StringComparer.Ordinal);
        var leftOut = new List<OdsDataPilotCondition>(pivot.ReadLeftOutRecords() ?? Array.Empty<OdsDataPilotCondition>());
        foreach (OdsDataPilotField item in pivot.Fields) {
            if (item.Orientation == "hidden") continue;
            if (item.ReadSettings() is not OdsDataPilotFieldSettings settings) return PivotSettingsReason;
            List<string>? axis = item.Orientation switch { "row" => rows, "column" => columns, "page" => pages, _ => null };
            if (settings.IsDataLayout) {
                if (axis == null || axis == pages || result.ValuesAxisPosition != null) return PivotSettingsReason;
                result.DataOnRows = axis == rows;
                result.ValuesAxisPosition = axis.Count;
                continue;
            }
            if (item.Orientation == "data") {
                if (!headers.ContainsKey(item.SourceFieldName)) return PivotHeaderReason;
                if (!TryMapPivotFunction(item.Function, out ExcelPivotDataFunction function)
                    || !TryMapFieldReference(settings.Reference, headers, out ExcelPivotShowDataAs? showDataAs, out int? baseField, out uint? baseItem))
                    return PivotSettingsReason;
                string caption = function + " of " + item.SourceFieldName, unique = caption;
                for (int number = 2; !captions.Add(unique); number++) unique = caption + " " + number.ToString(CultureInfo.InvariantCulture);
                data.Add(new ExcelPivotDataField(item.SourceFieldName, function, unique, showDataAs: showDataAs, baseField: baseField, baseItem: baseItem));
                continue;
            }
            if (axis == null || item.Function is not (null or "auto")) return PivotSettingsReason;
            string name = item.SourceFieldName;
            PivotSourceColumn? values = null;
            Func<string, (bool IsClear, string? Item)> findItem = member => (values!.TryFindExcelItem(member, out string? item), item);
            if (settings.Groups is OdsDataPilotFieldGroups grouped) {
                if (!headers.TryGetValue(grouped.SourceFieldName, out int column)) return PivotHeaderReason;
                if (GetGroupLevel(grouped) is not ExcelPivotGroupBy level) return PivotGroupKindReason;
                values = readColumn(column);
                if (!TryReadPivotGroups(level, grouped, values, out ExcelPivotGrouping? bounds, out PivotGroupRange? range))
                    return PivotGroupReason;
                int groupCount = range!.Count;
                if (groupCount > remainingItems) return PivotLimitReason;
                remainingItems -= groupCount;
                if (range.GetNames(name) is not IReadOnlyList<string> labels) return PivotGroupReason;
                if (!groups.TryGetValue(grouped.SourceFieldName, out List<(ExcelPivotGroupBy Level, OdsDataPilotFieldGroups Groups)>? levels)) {
                    levels = new List<(ExcelPivotGroupBy Level, OdsDataPilotFieldGroups Groups)>();
                    groups.Add(grouped.SourceFieldName, levels);
                }
                // One source column has one set of bounds in Excel, and numbers have a single level.
                if (levels.Any(other => other.Level == level || other.Level == ExcelPivotGroupBy.Range || level == ExcelPivotGroupBy.Range
                    || other.Groups.Start != grouped.Start || other.Groups.End != grouped.End)) return PivotGroupReason;
                levels.Add((level, grouped));
                if (level == ExcelPivotGroupBy.Range) result.Groupings.Add(bounds!);
                name = level == ExcelPivotGroupBy.Range ? grouped.SourceFieldName : grouped.SourceFieldName + " " + level;
                if (name != grouped.SourceFieldName && headers.Keys.Contains(name, StringComparer.OrdinalIgnoreCase)) return PivotGroupReason;
                // The groups can have names in any language; a member that belongs to one group only tells which one is meant.
                findItem = member => {
                    bool hasData = false;
                    foreach (string value in grouped.Members.Where(group => group.Key == member).SelectMany(group => group.Value)) {
                        if (values!.FindMember(value) is not string text) continue;
                        hasData = true;
                        List<int> positions = values.ValuesByText[text].Select(range.IndexOf).Distinct().Take(2).ToList();
                        if (positions.Count == 1 && positions[0] >= 0 && positions[0] < labels.Count) return (true, labels[positions[0]]);
                    }
                    return labels.Contains(member) ? (true, member) : (!hasData, null);
                };
            } else {
                if (!headers.ContainsKey(name)) return PivotHeaderReason;
                plainFields.Add(name);
            }
            axis.Add(name);
            if (settings.HiddenMembers.Count == 0 && settings.SelectedPage == null) continue;
            values ??= readColumn(headers[name]);
            string? selected = null;
            if (settings.SelectedPage != null) {
                (bool isClear, selected) = findItem(settings.SelectedPage);
                if (!isClear) return PivotAmbiguousItemReason;
                if (selected == null) return "Data pilots whose filter selects an item that the source data does not contain are not translated.";
            }
            // A hidden item that the data no longer has hides nothing.
            List<(bool IsClear, string? Item)> found = settings.HiddenMembers.Select(findItem).ToList();
            if (found.Any(item => !item.IsClear)) return PivotAmbiguousItemReason;
            if (leftOut.Count > 0 && settings.Groups == null) {
                // A record filter that only repeats hidden items says nothing new.
                int column = headers[name];
                var repeated = new HashSet<double?>(settings.HiddenMembers.SelectMany(member =>
                    values.GetConditions(column, values.FindMember(member) ?? member, isEqual: false) ?? Array.Empty<OdsDataPilotCondition>())
                    .Where(condition => condition.Text == null).Select(condition => condition.Number));
                leftOut.RemoveAll(condition => condition.Column == column && repeated.Contains(condition.Number));
            }
            List<string> hidden = found.Select(item => item.Item).OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            result.FieldOptions.Add(new ExcelPivotFieldOptions(name, hiddenItems: hidden, selectedItem: selected,
                multipleItemSelectionAllowed: axis == pages && hidden.Count > 0 ? true : null));
        }
        if (leftOut.Count > 0) return PivotSettingsReason;
        if (rows.Count + columns.Count == 0 || rows.Count + columns.Count > 16 || data.Count == 0 || plainFields.Overlaps(groups.Keys)
            || rows.Concat(columns).Concat(pages).Distinct(StringComparer.OrdinalIgnoreCase).Count() != rows.Count + columns.Count + pages.Count)
            return data.Count == 0 ? PivotNoValuesReason : PivotFieldReason;
        foreach (KeyValuePair<string, List<(ExcelPivotGroupBy Level, OdsDataPilotFieldGroups Groups)>> field in groups) {
            if (field.Value[0].Level == ExcelPivotGroupBy.Range) continue;
            _ = TryReadPivotDate(field.Value[0].Groups.Start, out DateTime? start);
            _ = TryReadPivotDate(field.Value[0].Groups.End, out DateTime? end);
            // The largest unit is the parent of the smaller ones.
            result.Groupings.Add(ExcelPivotGrouping.DateHierarchy(field.Key, field.Value.Select(item => item.Level).OrderByDescending(level => level), start, end));
        }
        if (data.Count == 1) {
            result.DataOnRows = null;
            result.ValuesAxisPosition = null;
        }
        result.RowFields = rows;
        result.ColumnFields = columns;
        result.PageFields = pages;
        result.DataFields = data;
        result.ShowRowGrandTotals = pivot.GrandTotal is "both" or "row";
        result.ShowColumnGrandTotals = pivot.GrandTotal is "both" or "column";
        return null;
    }

    private const string PivotGroupReason =
        "Data pilots whose number or date groups do not fit the source values, or group one column in different ways, are not translated.";

    private static bool TryReadPivotGroups(ExcelPivotGroupBy level, OdsDataPilotFieldGroups groups, PivotSourceColumn values,
        out ExcelPivotGrouping? grouping, out PivotGroupRange? range) {
        grouping = null;
        range = null;
        if (level != ExcelPivotGroupBy.Range) {
            if (!TryReadPivotDate(groups.Start, out DateTime? startDate) || !TryReadPivotDate(groups.End, out DateTime? endDate)) return false;
            range = PivotGroupRange.Create(level, values, null, null, null, startDate, endDate);
            return range != null;
        }
        if (!TryReadNumber(groups.Start, out double? start) || !TryReadNumber(groups.End, out double? end)) return false;
        double step = groups.Step is double given && given > 0 ? given : 1;
        range = PivotGroupRange.Create(level, values, start, end, step, null, null);
        if (range == null) return false;
        grouping = ExcelPivotGrouping.Number(groups.SourceFieldName, step, range.Start, range.End).WithAutomaticBounds(start == null, end == null);
        return true;

        static bool TryReadNumber(string? text, out double? number) {
            number = null;
            if (text == null) return true;
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
                || double.IsNaN(value) || double.IsInfinity(value)) return false;
            number = value;
            return true;
        }
    }

    private static bool TryReadPivotDate(string? text, out DateTime? date) {
        date = null;
        if (text == null) return true;
        if (!DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime value)) return false;
        date = value;
        return true;
    }

    private static bool TryMapFieldReference(OdsDataPilotFieldReference? reference, Dictionary<string, int>? headers,
        out ExcelPivotShowDataAs? showDataAs, out int? baseField, out uint? baseItem) {
        showDataAs = null;
        baseField = null;
        baseItem = null;
        if (reference == null) return true;
        switch (reference.Type) {
            case "row-percentage": showDataAs = ExcelPivotShowDataAs.PercentOfRow; return true;
            case "column-percentage": showDataAs = ExcelPivotShowDataAs.PercentOfColumn; return true;
            case "total-percentage": showDataAs = ExcelPivotShowDataAs.PercentOfTotal; return true;
            case "index": showDataAs = ExcelPivotShowDataAs.Index; return true;
            case "running-total": showDataAs = ExcelPivotShowDataAs.RunTotal; break;
            case "member-difference": showDataAs = ExcelPivotShowDataAs.Difference; break;
            case "member-percentage": showDataAs = ExcelPivotShowDataAs.Percent; break;
            case "member-percentage-difference": showDataAs = ExcelPivotShowDataAs.PercentageDifference; break;
            default: return false;
        }
        if (headers != null) {
            if (!headers.TryGetValue(reference.FieldName, out int field)) return false;
            baseField = field;
        }
        if (reference.Type == "running-total") return true;
        if (reference.MemberType is not ("previous" or "next")) return false;
        baseItem = reference.MemberType == "next" ? NextPivotItem : PreviousPivotItem;
        return true;
    }

    private static bool PivotRangeRetained(IReadOnlyList<OdsRowRun> rowRuns, string address,
        List<long> convertedCells) {
        if (!SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument,
                out SpreadsheetRangeReference? range) || !range!.IsRange || !range.Start.IsCell || !range.End!.IsCell) return false;
        long firstRow = range.Start.Row!.Value, lastRow = range.End.Row!.Value;
        long firstColumn = range.Start.Column!.Value, lastColumn = range.End.Column!.Value;
        foreach (OdsRowRun rowRun in rowRuns) {
            long runFirstRow = rowRun.StartRow + 1;
            long runLastRow = SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount);
            if (runFirstRow > lastRow) break;
            if (runLastRow < firstRow) continue;
            foreach (OdsCellRun cellRun in rowRun.CellRuns) {
                if (cellRun.IsCovered || !IsSignificant(cellRun)) continue;
                long runFirstColumn = cellRun.StartColumn + 1;
                long runLastColumn = SaturatingAdd(cellRun.StartColumn, cellRun.RepeatCount);
                if (runFirstColumn > lastColumn) break;
                if (runLastColumn < firstColumn) continue;
                for (long row = Math.Max(firstRow, runFirstRow); row <= Math.Min(lastRow, runLastRow); row++) {
                    for (long column = Math.Max(firstColumn, runFirstColumn); column <= Math.Min(lastColumn, runLastColumn); column++) {
                        if (convertedCells.BinarySearch((row << 15) | (uint)column) < 0) return false;
                    }
                }
            }
        }
        return true;
    }

    private static bool TryGetLocalPivotRanges(OdsDataPilotTable pivot,
        OdsExcelExportOptions options, out string? sourceSheetName,
        out string? targetSheetName, out string? sourceRange,
        out long destinationRow, out long destinationColumn) {
        sourceSheetName = targetSheetName = sourceRange = null;
        destinationRow = destinationColumn = 0;
        if (!SpreadsheetRangeReference.TryParse(pivot.SourceRangeAddress, SpreadsheetAddressDialect.OpenDocument,
                out SpreadsheetRangeReference? source)
            || !SpreadsheetRangeReference.TryParse(pivot.TargetRangeAddress, SpreadsheetAddressDialect.OpenDocument,
                out SpreadsheetRangeReference? target)
            || !source!.IsRange || !target!.IsRange || !source.Start.IsCell || !source.End!.IsCell
            || !target.Start.IsCell || !target.End!.IsCell) return false;
        sourceSheetName = source.Start.SheetName;
        targetSheetName = target.Start.SheetName;
        if (string.IsNullOrEmpty(sourceSheetName) || string.IsNullOrEmpty(targetSheetName)
            || !string.Equals(sourceSheetName, source.End.SheetName, StringComparison.Ordinal)
            || !string.Equals(targetSheetName, target.End.SheetName, StringComparison.Ordinal)
            || source.End.Row > options.MaxRows || source.End.Column > options.MaxColumns
            || target.End.Row > options.MaxRows || target.End.Column > options.MaxColumns
            || source.End.Row < source.Start.Row || source.End.Column < source.Start.Column
            || target.End.Row < target.Start.Row || target.End.Column < target.Start.Column) return false;
        sourceRange = SpreadsheetAddressConverter.ToA1((int)source.Start.Row!.Value, source.Start.Column!.Value)
            + ":" + SpreadsheetAddressConverter.ToA1((int)source.End.Row!.Value, source.End.Column!.Value);
        destinationRow = target.Start.Row!.Value;
        destinationColumn = target.Start.Column!.Value;
        return true;
    }

    private static bool TryMapPivotFunction(string? function, out ExcelPivotDataFunction result) {
        switch (function) {
            case "sum": result = ExcelPivotDataFunction.Sum; return true;
            case "count": result = ExcelPivotDataFunction.Count; return true;
            case "countnums": result = ExcelPivotDataFunction.CountNumbers; return true;
            case "average": result = ExcelPivotDataFunction.Average; return true;
            case "min": result = ExcelPivotDataFunction.Minimum; return true;
            case "max": result = ExcelPivotDataFunction.Maximum; return true;
            case "product": result = ExcelPivotDataFunction.Product; return true;
            case "stdev": result = ExcelPivotDataFunction.StandardDeviation; return true;
            case "stdevp": result = ExcelPivotDataFunction.StandardDeviationP; return true;
            case "var": result = ExcelPivotDataFunction.Variance; return true;
            case "varp": result = ExcelPivotDataFunction.VarianceP; return true;
            default: result = default; return false;
        }
    }
}
