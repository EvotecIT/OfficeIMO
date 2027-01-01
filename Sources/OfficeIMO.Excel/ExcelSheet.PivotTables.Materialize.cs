using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Generates saved pivot views and their shared source cache from current worksheet values.
        /// Supports up to 256 measures and fields across ordinary, numeric-range, derived date and manual text group axes, selected page items,
        /// hidden row, column, or page items, deterministic first-seen key order, and optional grand totals.
        /// Source formulas use their saved typed caches.
        /// </summary>
        /// <param name="pivotTableName">Pivot definition on this worksheet.</param>
        /// <param name="options">Source, measure-input, output and rollback limits. Each cell/work budget uses MaxAffectedCells, capped at one million.</param>
        /// <param name="referenceDate">Local calendar date used for relative date filters. Defaults to today's date, captured once for all shared-cache views.</param>
        /// <param name="cancellationToken">Cancels preparation or rolls back an interrupted write.</param>
        /// <exception cref="NotSupportedException">A cache view uses an unqualified grouping, filter, calculated field, measure layout, or incompatible cache representation.</exception>
        /// <exception cref="InvalidOperationException">A destination collision prevents generation.</exception>
        /// <exception cref="OfficeIMO.OfficeLimitExceededException">A budget is too small for the pivot table.</exception>
        public ExcelPivotMaterializationResult MaterializePivotTable(string pivotTableName, ExcelMutationPlanOptions? options = null,
            DateTime? referenceDate = null, CancellationToken cancellationToken = default) =>
            MaterializePivotTable(pivotTableName, options, referenceDate, cellsOnly: false, undoFailedWrite: true, cancellationToken)!;

        /// <summary>
        /// Writes the cells of a pivot table into a workbook that is read once and then discarded: its cache keeps no
        /// source records, and the workbook is not validated afterwards, which needs temporary files. A pivot table that
        /// cannot be calculated throws before anything is written. A write that fails is undone and throws, or without
        /// <paramref name="undoFailedWrite"/> returns false and leaves the workbook unusable.
        /// </summary>
        internal bool TryRenderPivotTable(string pivotTableName, bool undoFailedWrite, CancellationToken cancellationToken) =>
            MaterializePivotTable(pivotTableName, options: null, referenceDate: null, cellsOnly: true, undoFailedWrite, cancellationToken) != null;

        private ExcelPivotMaterializationResult? MaterializePivotTable(string pivotTableName, ExcelMutationPlanOptions? options,
            DateTime? referenceDate, bool cellsOnly, bool undoFailedWrite, CancellationToken cancellationToken) {
            ArgumentException.ThrowIfNullOrWhiteSpace(pivotTableName);
            var effective = (options ?? new ExcelMutationPlanOptions()).CloneAndValidate();
            DateTime pivotReferenceDate = DateTime.SpecifyKind((referenceDate ?? DateTime.Today).Date, DateTimeKind.Unspecified);
            ExcelPivotMaterializationResult? result = null;
            Batch(_ => {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelPartRef requestedPart = FindPivotForMaterialization(pivotTableName);
                if (requestedPart.IsNone) throw new ArgumentException("The pivot table was not found on this worksheet.", nameof(pivotTableName));
                ExcelPartRef cachePart = requestedPart.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition);
                if (cachePart.IsNone) throw new InvalidOperationException("The pivot cache is missing.");
                var views = _excelDocument.GetSheetsForLockedOperation()
                    .SelectMany(sheet => ExcelPartRef.WorksheetForMetadata(sheet).PartsOfKind(ExcelPartKind.Pivot)
                        .Where(part => part.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition) == cachePart)
                        .Select(part => (Sheet: sheet, Part: part)))
                    .OrderBy(view => view.Part == requestedPart ? 0 : 1)
                    .ThenBy(view => view.Sheet.Name, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(view => view.Part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name, StringComparer.OrdinalIgnoreCase)
                    .ToArray();
                var source = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?.WorksheetSource;
                int limit = Math.Min(MaximumPivotMaterializationCells, effective.MaxAffectedCells);
                if (views.Length > 1 && ExcelA1.TryParseRange(source?.Reference ?? "",
                        out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                    && (long)views.Length * (lastRow - firstRow) * (lastColumn - firstColumn + 1)
                        > limit)
                    throw PivotMaterializationLimit(limit, "The combined pivot source work exceeds the materialization budget.");
                int remainingInputVisits = limit;
                int remainingOutputCells = remainingInputVisits;
                int[] dateFilterFields = views.SelectMany(view =>
                        view.Part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.PivotFilters?.Elements<PivotXml.PivotFilter>()
                            ?? Enumerable.Empty<PivotXml.PivotFilter>())
                    .Where(filter => IsMaterializedPivotFixedDateFilter(filter) || IsMaterializedPivotCalendarFilter(filter)
                        || IsMaterializedPivotRelativeDateFilter(filter))
                    .Select(filter => filter.Field).Where(field => field.HasValue)
                    .Select(field => (int)field!.Value).Distinct().ToArray();
                // Views that share a cache are compared by the records each of them would write.
                bool writeRecords = !cellsOnly || views.Length > 1;
                var prepared = new List<(ExcelSheet Sheet, PivotMaterializationPlan Plan)>();
                foreach (var view in views) {
                    PivotMaterializationPlan current = view.Sheet.PreparePivotMaterialization(
                        view.Part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name
                            ?? throw new InvalidOperationException("A shared pivot view has no name."),
                        effective, remainingInputVisits, remainingOutputCells, dateFilterFields,
                        pivotReferenceDate, cancellationToken, buildRecords: writeRecords, keepsLayout: cellsOnly)!;
                    prepared.Add((view.Sheet, current));
                    remainingInputVisits -= (int)current.MeasureInputVisits;
                    remainingOutputCells -= (current.AffectedBottom - current.Top + 1)
                        * (current.AffectedRight - current.Left + 1);
                }
                var plans = prepared.ToArray();
                PivotMaterializationPlan plan = plans.Single(item => item.Plan.Part == requestedPart).Plan;
                int affectedCells = ValidateCoordinatedPivotPlans(plans, effective);
                int WriteViews(CancellationToken token) {
                    if (plan.Records != null) {
                        ExcelPartRef recordPart = cachePart.FirstPartOfKind(ExcelPartKind.PivotCacheRecords);
                        if (recordPart.IsNone) recordPart = cachePart.AddNewPart(ExcelPartKind.PivotCacheRecords);
                        plan.Cache.Id = cachePart.GetIdOfPart(recordPart);
                        recordPart.WritePivotXml(plan.Records.PreserveExtensionPayload(recordPart.ReadPivotXml<PivotXml.PivotCacheRecords>()));
                    }

                    cachePart.WritePivotXml(plan.Cache);
                    using (BeginNoLock()) {
                        foreach (var item in plans) {
                            token.ThrowIfCancellationRequested();
                            item.Sheet.WritePivotMaterializationView(item.Plan, token);
                        }
                    }
                    if (plan.Records != null) PivotXml.PivotRefreshValidation.ValidateRefresh(plan.Cache, plan.Records);
                    foreach (var item in plans) {
                        token.ThrowIfCancellationRequested();
                        PivotXml.PivotRefreshValidation.ValidateRefresh(item.Plan.Definition);
                    }
                    return affectedCells;
                }
                ExcelMutationResult mutation;
                if (!undoFailedWrite) {
                    try {
                        mutation = new ExcelMutationResult(WriteViews(cancellationToken), Array.Empty<ExcelMutationDiagnostic>());
                    } catch (Exception exception) when (exception is not OperationCanceledException) {
                        return;
                    }
                } else {
                    try {
                        mutation = ApplyTransactionalMutation(WriteViews, effective, cancellationToken, collectDiagnostics: !cellsOnly);
                    } catch {
                        foreach (var item in plans) item.Sheet.ResetMutationCaches();
                        throw;
                    }
                }
                result = new ExcelPivotMaterializationResult(plan.Definition.Name!, plan.Definition.Location!.Reference!,
                    plan.SourceRecords, mutation, plans.Select(item => item.Plan.Definition.Name!).ToArray());
            });
            return result;
        }

        private sealed class PivotMaterializationPlan {
            internal ExcelPartRef Part;
            internal ExcelPartRef CachePart;
            internal PivotXml.PivotTableDefinition Definition = null!;
            internal PivotXml.PivotCacheDefinition Cache = null!;
            /// <summary>Null when only the cells of the view are written.</summary>
            internal PivotXml.PivotCacheRecords? Records;
            internal ExcelCellData?[,] Values = null!;
            internal ExcelDateSystem SourceDateSystem;
            internal HashSet<(int Row, int Column)> DateCells = new();
            internal Dictionary<(int Row, int Column), uint> NumberFormatCells = new();
            internal int Top, Left, Bottom, Right, OldBottom, OldRight, AffectedBottom, AffectedRight, SourceRecords;
            internal long SourceCellVisits, MeasureInputVisits;
            /// <summary>The view is rendered in the form of its definition, with groups above their items or all labels in one column.</summary>
            internal bool KeepsLayout, GroupsFirst, Compact;
            /// <summary>The labels below the first level of a compact view, and their levels.</summary>
            internal List<(int Row, int Level)> IndentedLabels = new();
            /// <summary>The selected item of each page field that has one.</summary>
            internal Dictionary<int, ExcelCellData> PageItems = new();
        }

        /// <summary>Ceiling that applies whatever <see cref="ExcelMutationPlanOptions.MaxAffectedCells"/> allows.</summary>
        private const int MaximumPivotMaterializationCells = 1_000_000;

        private static Exception PivotMaterializationLimit(int limit, string message) => limit < MaximumPivotMaterializationCells
            ? new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(ExcelMutationPlanOptions.MaxAffectedCells), limit, message: message)
            : new InvalidOperationException(message);

        private static int ValidateCoordinatedPivotPlans(
            (ExcelSheet Sheet, PivotMaterializationPlan Plan)[] plans, ExcelMutationPlanOptions options) {
            if (plans.Length == 0) throw new InvalidOperationException("The pivot cache has no views.");
            PivotMaterializationPlan first = plans[0].Plan;
            int limit = Math.Min(MaximumPivotMaterializationCells, options.MaxAffectedCells);
            long totalCells = 0, sourceCellVisits = 0, measureInputVisits = 0;
            foreach (var item in plans) {
                PivotMaterializationPlan current = item.Plan;
                if (plans.Length > 1 && !ReferenceEquals(current, first)
                    && (!string.Equals(current.Cache.OuterXml, first.Cache.OuterXml, StringComparison.Ordinal)
                        || !string.Equals(current.Records!.OuterXml, first.Records!.OuterXml, StringComparison.Ordinal)))
                    throw new NotSupportedException("Shared pivot views require identical generated cache fields and records.");
                totalCells += (long)(current.AffectedBottom - current.Top + 1) * (current.AffectedRight - current.Left + 1);
                sourceCellVisits += current.SourceCellVisits;
                measureInputVisits += current.MeasureInputVisits;
                if (totalCells > limit) throw PivotMaterializationLimit(limit, "The combined pivot output exceeds the materialization budget.");
                if (sourceCellVisits > limit || measureInputVisits > limit)
                    throw PivotMaterializationLimit(limit, "The combined pivot source work exceeds the materialization budget.");
            }
            for (int left = 0; left < plans.Length; left++) {
                for (int right = left + 1; right < plans.Length; right++) {
                    if (ExcelPartRef.WorksheetForMetadata(plans[left].Sheet) != ExcelPartRef.WorksheetForMetadata(plans[right].Sheet)) continue;
                    PivotMaterializationPlan a = plans[left].Plan, b = plans[right].Plan;
                    if (a.Top <= b.AffectedBottom && a.AffectedBottom >= b.Top
                        && a.Left <= b.AffectedRight && a.AffectedRight >= b.Left)
                        throw new InvalidOperationException("The materialized pivot views would overlap.");
                }
            }
            return (int)totalCells;
        }

        private void WritePivotMaterializationView(PivotMaterializationPlan plan, CancellationToken token) {
            plan.Part.WritePivotXml(plan.Definition);
            ClearExistingCellFieldsInRange((plan.Top, plan.Left, plan.AffectedBottom, plan.AffectedRight), ExcelClearOptions.Values);
            ClearHeaderCache();
            var dateStyles = new Dictionary<uint, uint>();
            var numberStyles = new Dictionary<(uint BaseStyle, uint Format), uint>();
            var existingDateStyles = plan.DateCells.Count == 0 ? null : StylesCache.Build(ExcelPartRef.Workbook(_excelDocument));
            for (int row = plan.Top; row <= plan.AffectedBottom; row++) {
                token.ThrowIfCancellationRequested();
                for (int column = plan.Left; column <= plan.AffectedRight; column++) {
                    if (row > plan.Bottom || column > plan.Right) continue;
                    var value = plan.Values[row - plan.Top, column - plan.Left];
                    if (value?.Kind == ExcelCellDataKind.Error) CellError(row, column, (string)value.Value!);
                    else if (value != null) CellValue(row, column, value.Value);
                    if (plan.NumberFormatCells.TryGetValue((row - plan.Top, column - plan.Left), out uint formatId)) {
                        var cell = GetCell(row, column);
                        uint style = cell.StyleIndex ?? 0U;
                        if (!numberStyles.TryGetValue((style, formatId), out uint numberStyle))
                            numberStyles.Add((style, formatId), numberStyle = GetOrCreateBuiltInNumberFormatStyleIndex(style, formatId));
                        cell.StyleIndex = numberStyle;
                    } else if (plan.DateCells.Contains((row - plan.Top, column - plan.Left))) {
                        var cell = GetCell(row, column);
                        uint style = cell.StyleIndex ?? 0U;
                        if (existingDateStyles?.IsDateLike(style) != true) {
                            if (!dateStyles.TryGetValue(style, out uint dateStyle))
                                dateStyles.Add(style, dateStyle = GetOrCreateBuiltInNumberFormatStyleIndex(style, 22));
                            cell.StyleIndex = dateStyle;
                        }
                    }
                }
            }
            if (plan.KeepsLayout) {
                WriteRenderedPivotPages(plan);
                FitRenderedPivotColumns(plan, token);
            }
            SaveWorksheetMetadata();
            MarkRequiresSavePreparation();
        }

        private ExcelPartRef FindPivotForMaterialization(string name) =>
            ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot).FirstOrDefault(part =>
                string.Equals(part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name, name, StringComparison.OrdinalIgnoreCase));

        private PivotMaterializationPlan? PreparePivotMaterialization(string name, ExcelMutationPlanOptions options,
            int remainingInputVisits, int remainingOutputCells, IReadOnlyList<int> dateFilterFields,
            DateTime referenceDate, CancellationToken token, ExcelPivotFilterRows? filterRows = null, bool buildRecords = true, bool keepsLayout = false) {
            ExcelPartRef part = FindPivotForMaterialization(name);
            if (part.IsNone) throw new ArgumentException("The pivot table was not found on this worksheet.", nameof(name));
            var definition = part.ReadPivotXml<PivotXml.PivotTableDefinition>() ?? throw new InvalidOperationException("The pivot definition is missing.");
            ExcelPartRef cachePart = part.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition);
            if (cachePart.IsNone) throw new InvalidOperationException("The pivot cache is missing.");
            var cache = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>() ?? throw new InvalidOperationException("The pivot cache definition is missing.");
            var source = cache.CacheSource?.WorksheetSource;
            if (cache.CacheSource?.Type != PivotXml.SourceValues.Worksheet || source == null || source.Id != null || source.Name != null
                || string.IsNullOrEmpty(source.Sheet) || !ExcelA1.TryParseRange(source.Reference ?? "", out int r1, out int c1, out int r2, out int c2))
                throw new NotSupportedException("Materialization requires a local worksheet source range.");
            var sourceSheet = _excelDocument.GetSheetForLockedOperation(source.Sheet!);
            sourceSheet.MaterializePendingDirectCellValues();
            sourceSheet._pivotStylesCache = null;
            int fieldCount = c2 - c1 + 1;
            int limit = Math.Min(MaximumPivotMaterializationCells, options.MaxAffectedCells);
            if (r2 <= r1 || fieldCount > 256)
                throw new InvalidOperationException("The pivot source has no data records or more than 256 fields.");
            if ((long)(r2 - r1) * fieldCount > limit)
                throw PivotMaterializationLimit(limit, "The pivot source exceeds the materialization budget.");
            var fields = cache.CacheFields?.Elements<PivotXml.CacheField>().Take(257).ToArray() ?? Array.Empty<PivotXml.CacheField>();
            var pivotFields = definition.PivotFields?.Elements<PivotXml.PivotField>().Take(257).ToArray() ?? Array.Empty<PivotXml.PivotField>();
            var measures = definition.DataFields?.Elements<PivotXml.DataField>().Take(257).ToArray() ?? Array.Empty<PivotXml.DataField>();
            var pages = definition.PageFields?.Elements<PivotXml.PageField>().Take(257).ToArray() ?? Array.Empty<PivotXml.PageField>();
            if (fields.Length < fieldCount || fields.Length > 256 || pivotFields.Length != fields.Length || measures.Length == 0 || measures.Length > 256
                || fields.Any(f => f.Formula != null || f.DatabaseField == false && !IsDerivedDateGroup(f) && !IsDerivedManualGroup(f))
                || pages.Length > 256 || pages.Length != (definition.PageFields?.ChildElements.Count ?? 0)
                || filterRows == null && measures.Any(m => m.ShowDataAs is string mode && mode != PivotXml.ShowDataAsValues.Normal))
                throw new NotSupportedException("Materialization requires ordinary measures and no calculated fields.");
            if (!sourceSheet.BuildPivotHeaders(r1, c1, c2).SequenceEqual(fields.Take(fieldCount).Select(f => f.Name ?? ""), StringComparer.OrdinalIgnoreCase))
                throw new InvalidOperationException("The source headers no longer match the pivot cache fields.");
            var rowAxis = ResolveMaterializationAxis(definition.RowFields);
            var columnAxis = ResolveMaterializationAxis(definition.ColumnFields);
            int rowField = rowAxis.RealField;
            int columnField = columnAxis.RealField;
            if (measures.Any(m => m.Field == null || m.Field.Value >= fieldCount))
                throw new NotSupportedException("The pivot measure does not match the source fields.");
            if (measures.Length > 1 && (measures.Any(m => string.IsNullOrWhiteSpace(m.Name))
                || measures.Select(m => m.Name!).Distinct(StringComparer.OrdinalIgnoreCase).Count() != measures.Length))
                throw new InvalidOperationException("Multiple pivot measures require unique non-empty captions.");
            int valuesAxes = (rowAxis.HasValues ? 1 : 0) + (columnAxis.HasValues ? 1 : 0);
            if ((measures.Length > 1 && valuesAxes != 1) || (measures.Length == 1 && valuesAxes != 0))
                throw new NotSupportedException("Multiple measures require exactly one Values axis; single measures use real axes only.");
            var realFields = rowAxis.RealFields.Concat(columnAxis.RealFields).ToArray();
            var pageFields = pages.Select(page => page.Field ?? -1).ToArray();
            if (realFields.Any(field => field >= fields.Length) || pageFields.Any(field => field < 0 || field >= fieldCount)
                || realFields.Concat(pageFields).Distinct().Count() != realFields.Length + pageFields.Length)
                throw new NotSupportedException("The pivot axes or page fields do not match distinct source fields.");
            if (realFields.Any(field => pivotFields[field].ShowAll == true))
                throw new NotSupportedException("Pivot fields set to show all items can add empty combinations on Excel refresh and are not qualified for headless materialization.");
            var groupings = new Dictionary<int, PivotNumericGrouping>();
            var dateGroupings = new Dictionary<int, PivotDateGrouping>();
            var manualGroupings = new Dictionary<int, PivotManualGrouping>();
            var sourceDateGroupings = new Dictionary<int, ExcelPivotGrouping>();
            for (int field = fieldCount; field < fields.Length; field++) {
                if (!realFields.Contains(field))
                    throw new NotSupportedException("Derived fields require a row or column axis.");
                if (IsDerivedDateGroup(fields[field])) {
                    var date = ReadPivotDateGrouping(fields, field, fieldCount);
                    dateGroupings.Add(field, date);
                    sourceDateGroupings[date.SourceField] = ExcelPivotGrouping.Date(fields[date.SourceField].Name ?? "", date.GroupBy);
                } else if (IsDerivedManualGroup(fields[field])) {
                    manualGroupings.Add(field, ReadPivotManualGrouping(fields, pivotFields, field, fieldCount));
                } else throw new NotSupportedException("The derived pivot field is not qualified for materialization.");
            }
            for (int field = 0; field < fieldCount; field++) {
                if (fields[field].FieldGroup == null) continue;
                if (!realFields.Contains(field) && sourceDateGroupings.ContainsKey(field)) continue;
                if (manualGroupings.Values.Any(group => group.SourceField == field)) continue;
                if (!realFields.Contains(field) || pageFields.Contains(field))
                    throw new NotSupportedException("Grouped fields require a row or column axis.");
                groupings.Add(field, ReadPivotNumericGrouping(fields[field], field)!);
            }
            if (pivotFields.Where((field, index) => !realFields.Contains(index) && !pageFields.Contains(index))
                .Any(field => field.Items?.Elements<PivotXml.Item>().Any(item => item.Hidden == true) == true))
                throw new NotSupportedException("Hidden items outside the pivot axes and page fields cannot be materialized.");
            bool rowTotal = rowField >= 0 && definition.ColumnGrandTotals != false;
            bool columnTotal = columnField >= 0 && definition.RowGrandTotals != false;
            long visits = (long)(r2 - r1) * measures.Length * MaterializedInputLevels(rowAxis, pivotFields)
                * MaterializedInputLevels(columnAxis, pivotFields);
            if (visits > remainingInputVisits)
                throw PivotMaterializationLimit(limit, "The combined pivot measure input visits, including intermediate subtotals, exceed the materialization budget.");
            if (filterRows == null && _excelDocument.GetWorkbookSlicerCaches().Concat(_excelDocument.GetWorkbookTimelineCaches())
                .Any(c => string.IsNullOrEmpty(c.PivotTableName) || string.Equals(c.PivotTableName, definition.Name, StringComparison.OrdinalIgnoreCase)))
                throw new NotSupportedException("Materialization of pivot interaction caches requires coordinated cache updates.");
            if (!ExcelA1.TryParseRange(definition.Location?.Reference ?? "", out int top, out int left, out int oldBottom, out int oldRight))
                throw new InvalidOperationException("The pivot output location is invalid.");
            var grouping = groupings.ToDictionary(pair => pair.Key, pair => pair.Value.SourceGrouping);
            foreach (var pair in sourceDateGroupings) grouping.Add(pair.Key, pair.Value);
            // Every field is saved in the source cache, including fields absent from the axes.
            for (int row = r1 + 1; row <= r2; row++) {
                token.ThrowIfCancellationRequested();
                for (int column = c1; column <= c2; column++) {
                    ExcelGridCell? cell = sourceSheet.ProbeCell(row, column, out ExcelGridRow? storedRow, out ExcelStoredCell stored);
                    if (storedRow != null ? stored.HasFormula : cell?.CellFormula != null && cell.ValueText == null)
                        throw new InvalidOperationException("Pivot source formulas must have saved cached values before materialization.");
                }
            }
            var collect = Enumerable.Repeat(true, fieldCount).ToArray();
            var maps = sourceSheet.BuildPivotFieldValueMap(fieldCount, r1 + 1, r2, c1, grouping, collect);
            if (maps.Any(m => m.Items.Count > 100_000)) throw new InvalidOperationException("A pivot cache field exceeds 100,000 distinct items.");
            // Shared-cache keys use one chronological order across every view. Each
            // view can retain a different manual or descending axis order below.
            foreach (int field in dateFilterFields) {
                if (field >= fieldCount || fields[field].FieldGroup != null
                    || sourceDateGroupings.ContainsKey(field)
                    || !maps[field].Items.Any(key => key.Kind == PivotFieldValueKind.Date)
                    || maps[field].Items.Any(key => key.Kind != PivotFieldValueKind.Date && key.Kind != PivotFieldValueKind.Blank))
                    continue;
                var sorted = maps[field].Items.OrderBy(key => key.Kind == PivotFieldValueKind.Blank)
                    .ThenBy(key => key.Date).ToArray();
                maps[field] = new PivotFieldValues(sorted);
            }
            var dateFieldOrders = new Dictionary<int, int[]>();
            foreach (int field in dateFilterFields) {
                if (field >= fieldCount || !realFields.Contains(field)
                    || maps[field].Items.Count == 0 || maps[field].Items.Any(key =>
                        key.Kind != PivotFieldValueKind.Date && key.Kind != PivotFieldValueKind.Blank))
                    continue;
                var sort = pivotFields[field].SortType;
                IReadOnlyList<PivotFieldValue> ordered = sort == PivotXml.FieldSortValues.Descending
                    ? maps[field].Items.Where(key => key.Kind == PivotFieldValueKind.Date).Reverse()
                            .Concat(maps[field].Items.Where(key => key.Kind == PivotFieldValueKind.Blank)).ToArray()
                    : sort == PivotXml.FieldSortValues.Manual || HasSavedPivotDateOrder(pivotFields[field])
                        ? OrderManualDateValues(maps[field], fields[field], pivotFields[field]).Items
                        : maps[field].Items;
                var index = IndexPivotMaterializationKeys(maps[field]);
                dateFieldOrders.Add(field, ordered.Select(key => index[key]).ToArray());
            }
            foreach (int sourceField in manualGroupings.Values.Select(g => g.SourceField).Distinct())
                maps[sourceField] = OrderManualSourceValues(maps[sourceField], fields[sourceField], pivotFields[sourceField]);
            foreach (var manual in manualGroupings.Values) manual.IncludeSourceKeys(maps[manual.SourceField]);
            var displayMaps = maps.ToList();
            foreach (var pair in groupings) displayMaps[pair.Key] = pair.Value.Labels;
            for (int field = fieldCount; field < fields.Length; field++)
                displayMaps.Add(dateGroupings.TryGetValue(field, out var date) ? date.Labels : manualGroupings[field].Labels);
            var captions = ReadPivotMaterializationCaptions(fields, pivotFields, displayMaps,
                realFields.Concat(pageFields),
                groupings, dateGroupings, manualGroupings);
            var visibility = BuildPivotMaterializationVisibility(sourceSheet, fields, pivotFields, pages,
                displayMaps, realFields, groupings, dateGroupings, manualGroupings, r1, r2, c1, limit, token);
            if (filterRows != null) filterRows.WithoutFilters = (bool[])visibility.IncludedRows.Clone();
            ApplyMaterializedPivotFilters(sourceSheet, definition, fields, displayMaps, captions, measures,
                realFields, rowAxis.RealFields, columnAxis.RealFields,
                (columnAxis.Fields.Length == 2 && (columnAxis.Fields[0] == -2 || columnAxis.Fields[1] == -2))
                    || (rowAxis.Fields.Length == 3 && Array.IndexOf(rowAxis.Fields, -2) >= 0),
                rowAxis.Fields.Length == 3 && (rowAxis.Fields[0] == -2 || rowAxis.Fields[1] == -2),
                groupings, dateGroupings, manualGroupings, visibility, r1, r2, c1, limit,
                referenceDate, token);
            if (filterRows != null) {
                // Rows that count for one value only have no common answer.
                if (visibility.MeasureIncludedRows == null) filterRows.WithFilters = visibility.IncludedRows;
                return null;
            }
            // Lookup indexes both the saved field items and their shared keys. Keep every
            // possible criterion combination usable, rather than accepting an unreadable view.
            foreach (var axis in new[] { rowAxis, columnAxis }) {
                long indexedItems = axis.RealFields.Sum(field => 2L * displayMaps[field].Items.Count
                    + (MaterializedAutomaticSubtotal(pivotFields[field]) ? 1 : 0));
                if (indexedItems > limit)
                    throw PivotMaterializationLimit(limit, "The pivot criteria index exceeds the materialization budget.");
            }
            // A refreshed pivot table changes to the tabular form. One that is only rendered keeps the form it was given.
            var rowFormFields = rowAxis.RealFields.Length > 1 ? rowAxis.RealFields.Take(rowAxis.RealFields.Length - 1) : rowAxis.RealFields;
            bool groupsFirst = keepsLayout && !rowAxis.HasValues && rowField >= 0 && rowFormFields.All(field => pivotFields[field].Outline != false);
            bool compact = groupsFirst && rowFormFields.All(field => pivotFields[field].Compact != false);
            var rows = BuildMaterializedHierarchyAxis(sourceSheet, r1, r2, c1, displayMaps, rowAxis, pivotFields,
                groupings, dateGroupings, manualGroupings, dateFieldOrders,
                visibility.IncludedRows, visibility.MeasureIncludedRows, measures.Length, rowTotal, groupsFirst, token);
            var columns = BuildMaterializedHierarchyAxis(sourceSheet, r1, r2, c1, displayMaps, columnAxis, pivotFields,
                groupings, dateGroupings, manualGroupings, dateFieldOrders,
                visibility.IncludedRows, null, measures.Length, columnTotal, groupsFirst: false, token);
            int dataRow = columnField >= 0 ? columnAxis.Fields.Length + 1 : 1;
            int dataColumn = compact ? 1 : rowAxis.Fields.Length > 0 ? rowAxis.Fields.Length : measures.Length == 1 && columnField >= 0 ? 1 : 0;
            int height = dataRow + rows.Entries.Count;
            int width = dataColumn + columns.Entries.Count;
            bool hasOldView = definition.RowItems?.ChildElements.Count > 0 && definition.ColumnItems?.ChildElements.Count > 0;
            if (!hasOldView) { oldBottom = top - 1; oldRight = left - 1; }
            long bottom = (long)top + height - 1, right = (long)left + width - 1;
            long affectedBottom = Math.Max(bottom, oldBottom), affectedRight = Math.Max(right, oldRight);
            if (bottom > 1_048_576 || right > 16_384)
                throw new InvalidOperationException("The pivot output exceeds the worksheet.");
            if ((long)height * width > limit
                || (affectedBottom - top + 1) * (affectedRight - left + 1) > remainingOutputCells)
                throw PivotMaterializationLimit(limit, "The pivot output exceeds the materialization budget.");
            ValidatePivotMaterializationDestination(part, sourceSheet, r1, c1, r2, c2, top, left, (int)affectedBottom, (int)affectedRight, oldBottom, oldRight, token);
            var plan = new PivotMaterializationPlan { Part = part, CachePart = cachePart, Definition = (PivotXml.PivotTableDefinition)definition.CloneNode(true),
                Cache = (PivotXml.PivotCacheDefinition)cache.CloneNode(true), Top = top, Left = left, Bottom = (int)bottom, Right = (int)right,
                OldBottom = oldBottom, OldRight = oldRight, AffectedBottom = (int)affectedBottom, AffectedRight = (int)affectedRight, SourceRecords = r2 - r1,
                SourceDateSystem = _excelDocument.DateSystem, SourceCellVisits = (long)(r2 - r1) * fieldCount,
                MeasureInputVisits = visits, KeepsLayout = keepsLayout, GroupsFirst = groupsFirst, Compact = compact };
            UpdateMaterializedPivotRelativeDateBounds(plan.Definition, referenceDate, _excelDocument.DateSystem);
            int[] measureColumns = measures.Select(measure => c1 + (int)measure.Field!.Value).ToArray();
            var aggregates = AggregateMaterializedHierarchy(sourceSheet, r1, r2, rows, columns,
                visibility.IncludedRows, visibility.MeasureIncludedRows, measureColumns, limit, token);
            foreach (KeyValuePair<int, PivotFieldValue> page in visibility.SelectedPages) {
                plan.PageItems[page.Key] = captions.TryGetValue(page.Key, out var pageCaptions) && pageCaptions.TryGetValue(page.Value, out string? renamed)
                    ? PivotMaterializedText(renamed) : page.Value.Kind == PivotFieldValueKind.Date
                        ? PivotMaterializedText(PivotMaterializedDateCaption(page.Value, _excelDocument.DateSystem)) : PivotMaterializedKey(page.Value, _excelDocument.DateSystem);
            }
            bool dateRowHierarchy = rowAxis.RealFields.Length > 1 && rowAxis.RealFields.All(dateGroupings.ContainsKey);
            bool dateColumnHierarchy = columnAxis.RealFields.Length > 1 && columnAxis.RealFields.All(dateGroupings.ContainsKey);
            bool manualRowHierarchy = rowAxis.RealFields.Length == 2 && manualGroupings.TryGetValue(rowAxis.RealFields[0], out var rowManual)
                && rowManual.SourceField == rowAxis.RealFields[1];
            bool manualColumnHierarchy = columnAxis.RealFields.Length == 2 && manualGroupings.TryGetValue(columnAxis.RealFields[0], out var columnManual)
                && columnManual.SourceField == columnAxis.RealFields[1];
            FillMaterializedHierarchy(plan, displayMaps, captions, rows, columns, visibility, measures, dateFieldOrders,
                dataRow, dataColumn, aggregates,
                dateRowHierarchy, dateColumnHierarchy, manualRowHierarchy, manualColumnHierarchy, token);
            var cacheFields = plan.Cache.CacheFields!.Elements<PivotXml.CacheField>().ToArray();
            var savedPivotFields = plan.Definition.PivotFields!.Elements<PivotXml.PivotField>().ToArray();
            for (int field = 0; field < fieldCount; field++) {
                if (realFields.Contains(field) || pageFields.Contains(field) || savedPivotFields[field].Items == null) continue;
                bool hasDefault = savedPivotFields[field].Items!.Elements<PivotXml.Item>()
                    .Any(item => item.ItemType == PivotXml.ItemValues.Default);
                savedPivotFields[field].Items = CreateMaterializedFilteredItems(maps[field], null, hasDefault, false);
            }
            for (int field = 0; field < fieldCount; field++) cacheFields[field].SharedItems = BuildSharedItems(maps[field], null);
            foreach (var pair in manualGroupings) pair.Value.RewriteCacheField(cacheFields[pair.Key], maps[pair.Value.SourceField]);
            if (buildRecords) plan.Records = sourceSheet.BuildPivotCacheRecords(fieldCount, r1 + 1, r2, c1, grouping, maps, collect);
            plan.Cache.RecordCount = (uint)plan.SourceRecords;
            plan.Cache.SaveData = true;
            plan.Cache.RefreshOnLoad = false;
            return plan;
        }

        private static PivotFieldValues OrderManualDateValues(PivotFieldValues current, PivotXml.CacheField source,
            PivotXml.PivotField pivotField) {
            var saved = source.SharedItems?.ChildElements.ToArray() ?? Array.Empty<PivotXml.Element>();
            var available = new HashSet<PivotFieldValue>(current.Items);
            var ordered = new List<PivotFieldValue>(current.Items.Count);
            foreach (PivotXml.Item item in pivotField.Items?.Elements<PivotXml.Item>() ?? Enumerable.Empty<PivotXml.Item>()) {
                if (item.ItemType == PivotXml.ItemValues.Default) continue;
                PivotFieldValue key = OriginalPivotMaterializationKey(item, saved, false);
                if (available.Remove(key)) ordered.Add(key);
            }
            foreach (var value in current.Items) if (available.Remove(value)) ordered.Add(value);
            return new PivotFieldValues(ordered);
        }

        private static bool HasSavedPivotDateOrder(PivotXml.PivotField field) {
            int position = 0;
            foreach (PivotXml.Item item in field.Items?.Elements<PivotXml.Item>() ?? Enumerable.Empty<PivotXml.Item>()) {
                if (item.ItemType == PivotXml.ItemValues.Default) continue;
                if (item.Index != position) return true;
                position++;
            }
            return false;
        }

        private sealed class PivotMaterializationAxis {
            internal int[] Fields = Array.Empty<int>();
            internal int[] RealFields = Array.Empty<int>();
            internal int RealField => RealFields.Length == 0 ? -1 : RealFields[0];
            internal bool HasValues => Fields.Contains(-2);
        }

        private static PivotMaterializationAxis ResolveMaterializationAxis(PivotXml.Element? axis) {
            if (axis == null || axis.ChildElements.Count == 0) return new PivotMaterializationAxis();
            if (axis.ChildElements.Count > 257 || axis.ChildElements.Any(f => f is not PivotXml.Field))
                throw new NotSupportedException("Materialization supports at most 256 source fields and one Values field across its axes.");
            var indices = axis.Elements<PivotXml.Field>().Select(f => f.Index ?? int.MinValue).ToArray();
            if (indices.Count(f => f == -2) > 1 || indices.Any(f => f < 0 && f != -2))
                throw new NotSupportedException("Materialization requires ordinary source fields and at most one Values field per axis.");
            return new PivotMaterializationAxis { Fields = indices, RealFields = indices.Where(f => f >= 0).ToArray() };
        }
    }
}
