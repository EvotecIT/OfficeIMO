using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        private static readonly IReadOnlyDictionary<int, IReadOnlyList<int>> EmptyGeneratedPivotGroupingFieldMap =
            new Dictionary<int, IReadOnlyList<int>>(0);

        private StylesCache? _pivotStylesCache;

        /// <summary>
        /// Adds a basic pivot table based on a source range and places it at a destination cell.
        /// </summary>
        /// <param name="sourceSheet">Worksheet containing source headers and values.</param>
        /// <param name="sourceRange">Source data range (including header row), e.g. "A1:D100".</param>
        /// <param name="destinationCell">Top-left cell for the pivot table (e.g. "F2").</param>
        /// <param name="name">Optional pivot table name. Defaults to "PivotTable1" style.</param>
        /// <param name="rowFields">Optional row fields (header names).</param>
        /// <param name="columnFields">Optional column fields (header names).</param>
        /// <param name="pageFields">Optional page fields (header names) used as filters.</param>
        /// <param name="dataFields">Optional data field definitions. Defaults to last column with Sum.</param>
        /// <param name="showRowGrandTotals">Show row grand totals.</param>
        /// <param name="showColumnGrandTotals">Show column grand totals.</param>
        /// <param name="pivotStyleName">Optional pivot table style name.</param>
        /// <param name="layout">Layout mode (Compact, Outline, Tabular).</param>
        /// <param name="dataOnRows">Whether to show data fields on rows instead of columns.</param>
        /// <param name="showHeaders">Whether to show field headers.</param>
        /// <param name="showEmptyRows">Whether to show empty rows.</param>
        /// <param name="showEmptyColumns">Whether to show empty columns.</param>
        /// <param name="showDrill">Whether to show drill indicators.</param>
        /// <param name="fieldOptions">Optional formatting and display options for source fields.</param>
        /// <param name="rowHeaderCaption">Optional row header caption.</param>
        /// <param name="columnHeaderCaption">Optional column header caption.</param>
        /// <param name="grandTotalCaption">Optional grand total caption.</param>
        /// <param name="missingCaption">Optional caption for missing values.</param>
        /// <param name="errorCaption">Optional caption for error values.</param>
        /// <param name="showDataDropDown">Whether to show the data drop-down.</param>
        /// <param name="showDropZones">Whether to show drop zones.</param>
        /// <param name="showDataTips">Whether to show data tips.</param>
        /// <param name="showMemberPropertyTips">Whether to show member property tips.</param>
        /// <param name="fieldListSortAscending">Whether field list sorting is ascending.</param>
        /// <param name="customListSort">Whether custom-list sorting is enabled.</param>
        /// <param name="pivotFilters">Optional label and value filters.</param>
        /// <param name="calculatedFields">Optional formula-backed pivot cache fields.</param>
        /// <param name="groupings">Optional date or numeric grouping metadata.</param>
        /// <param name="options">Optional pivot layout, cache and workbook-interaction settings.</param>
        private ExcelPivotTable AddPivotTableCore(
            ExcelSheet sourceSheet,
            string sourceRange,
            string destinationCell,
            string? name = null,
            IEnumerable<string>? rowFields = null,
            IEnumerable<string>? columnFields = null,
            IEnumerable<string>? pageFields = null,
            IEnumerable<ExcelPivotDataField>? dataFields = null,
            bool showRowGrandTotals = true,
            bool showColumnGrandTotals = true,
            string? pivotStyleName = null,
            ExcelPivotLayout layout = ExcelPivotLayout.Compact,
            bool? dataOnRows = null,
            bool? showHeaders = null,
            bool? showEmptyRows = null,
            bool? showEmptyColumns = null,
            bool? showDrill = null,
            IEnumerable<ExcelPivotFieldOptions>? fieldOptions = null,
            string? rowHeaderCaption = null,
            string? columnHeaderCaption = null,
            string? grandTotalCaption = null,
            string? missingCaption = null,
            string? errorCaption = null,
            bool? showDataDropDown = null,
            bool? showDropZones = null,
            bool? showDataTips = null,
            bool? showMemberPropertyTips = null,
            bool? fieldListSortAscending = null,
            bool? customListSort = null,
            IEnumerable<ExcelPivotFilter>? pivotFilters = null,
            IEnumerable<ExcelPivotCalculatedField>? calculatedFields = null,
            IEnumerable<ExcelPivotGrouping>? groupings = null,
            ExcelPivotTableOptions? options = null) {
            ExcelPivotTable? created = null;
            int? valuesAxisPosition = options?.ValuesAxisPosition;
            if (string.IsNullOrWhiteSpace(sourceRange)) throw new ArgumentNullException(nameof(sourceRange));
            if (string.IsNullOrWhiteSpace(destinationCell)) throw new ArgumentNullException(nameof(destinationCell));
            if (!ExcelA1.TryParseRange(sourceRange, out int r1, out int c1, out int r2, out int c2)) {
                throw new ArgumentException($"Invalid A1 range '{sourceRange}'.", nameof(sourceRange));
            }

            var (destRow, destCol) = ExcelA1.ParseCellRef(destinationCell);
            if (destRow <= 0 || destCol <= 0) {
                throw new ArgumentException($"Invalid destination cell '{destinationCell}'.", nameof(destinationCell));
            }

            _excelDocument.TryGetDeferredDirectTabularPivotSource(sourceSheet, r1, c1, r2, c2, out var deferredPivotSource);

            WriteLockWorksheetPreparationOnly(() => {
                if (sourceSheet.SheetEntryMarkup != SheetEntryMarkup) sourceSheet.MaterializePendingDirectCellValues();
                Stopwatch? pivotWatch = EffectiveExecution.OnTiming == null ? null : Stopwatch.StartNew();
                void ReportPivotTiming(string operation) {
                    if (pivotWatch == null) {
                        return;
                    }

                    EffectiveExecution.ReportTiming(operation, pivotWatch.Elapsed);
                    pivotWatch.Restart();
                }

                var headers = deferredPivotSource != null
                    ? BuildPivotHeaders(deferredPivotSource, c1, c2)
                    : sourceSheet.BuildPivotHeaders(r1, c1, c2);
                if (headers.Count == 0) {
                    throw new InvalidOperationException("Pivot source range must include at least one header column.");
                }
                ReportPivotTiming("AddPivotTable.BuildHeaders");

                var calculatedFieldList = NormalizeCalculatedFields(calculatedFields, headers);
                var sourceHeaderIndex = BuildFieldIndex(headers);
                var groupingMap = BuildPivotGroupingMap(groupings, sourceHeaderIndex, headers.Count);
                var generatedGroupingFields = BuildGeneratedPivotGroupingFields(headers, groupingMap, calculatedFieldList);

                IReadOnlyList<string> allFields = headers;
                var headerIndex = sourceHeaderIndex;
                if (generatedGroupingFields.Count != 0 || calculatedFieldList.Count != 0) {
                    var allFieldList = new List<string>(headers.Count + generatedGroupingFields.Count + calculatedFieldList.Count);
                    for (int i = 0; i < headers.Count; i++) {
                        allFieldList.Add(headers[i]);
                    }

                    for (int i = 0; i < generatedGroupingFields.Count; i++) {
                        allFieldList.Add(generatedGroupingFields[i].FieldName);
                    }

                    for (int i = 0; i < calculatedFieldList.Count; i++) {
                        allFieldList.Add(calculatedFieldList[i].Name);
                    }

                    allFields = allFieldList;
                    headerIndex = BuildFieldIndex(allFieldList);
                }

                var dataFieldList = ToNonNullList(dataFields);
                if (dataFieldList.Count == 0) {
                    dataFieldList.Add(new ExcelPivotDataField(headers[headers.Count - 1], ExcelPivotDataFunction.Sum));
                }
                var pivotFilterList = ToNonNullList(pivotFilters);
                var generatedFieldsBySource = BuildGeneratedPivotGroupingFieldMap(generatedGroupingFields);

                var rowFieldIndices = ResolveFieldIndices(rowFields, headerIndex, nameof(rowFields));
                var columnFieldIndices = ResolveFieldIndices(columnFields, headerIndex, nameof(columnFields));
                var pageFieldIndices = ResolveFieldIndices(pageFields, headerIndex, nameof(pageFields));
                if (pageFieldIndices.Count > 0) {
                    rowFieldIndices.RemoveAll(idx => pageFieldIndices.Contains(idx));
                    columnFieldIndices.RemoveAll(idx => pageFieldIndices.Contains(idx));
                }

                // If no row/column fields provided, default to the first non-data field when possible.
                if (rowFields == null && columnFields == null && rowFieldIndices.Count == 0 && columnFieldIndices.Count == 0) {
                    int dataIdx = ResolveFieldIndex(dataFieldList[0].FieldName, headerIndex, nameof(dataFields));
                    int fallback = headers.Count > 1 && dataIdx == 0 ? 1 : 0;
                    if (fallback >= 0 && fallback < headers.Count && fallback != dataIdx) {
                        rowFieldIndices.Add(fallback);
                    }
                }

                if (generatedFieldsBySource.Count != 0) {
                    (rowFieldIndices, columnFieldIndices, pageFieldIndices) = ExpandGeneratedGroupingFieldIndices(
                        rowFieldIndices,
                        columnFieldIndices,
                        pageFieldIndices,
                        generatedFieldsBySource);
                }
                ReportPivotTiming("AddPivotTable.ResolveFields");

                var dataFieldIndices = new HashSet<int>();
                var measureCaptions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var df in dataFieldList) {
                    int idx = ResolveFieldIndex(df.FieldName, headerIndex, nameof(dataFields));
                    string caption = df.DisplayName ?? $"{df.Function} of {allFields[idx]}";
                    if (string.IsNullOrWhiteSpace(caption) || !measureCaptions.Add(caption))
                        throw new ArgumentException("Pivot measures require unique non-empty captions.", nameof(dataFields));
                    dataFieldIndices.Add(idx);
                }
                if (valuesAxisPosition.HasValue) {
                    int axisFieldCount = dataOnRows == true ? rowFieldIndices.Count : columnFieldIndices.Count;
                    if (dataFieldList.Count < 2 || valuesAxisPosition.Value < 0 || valuesAxisPosition.Value > axisFieldCount)
                        throw new ArgumentOutOfRangeException(nameof(valuesAxisPosition),
                            "Values placement requires multiple measures and a position within the selected axis.");
                }

                var fieldOptionMap = BuildPivotFieldOptionMap(fieldOptions, headerIndex);
                bool[] sourceSharedItemRequirements = BuildPivotSharedItemRequirements(
                    headers.Count,
                    rowFieldIndices,
                    columnFieldIndices,
                    pageFieldIndices,
                    groupingMap,
                    pivotFilterList,
                    headerIndex,
                    fieldOptionMap);

                // Saved records need the type and range of every field, not only of those with shared items.
                bool effectiveSavePivotCacheRecords = options?.SaveSourceData == true;

                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
                OfficeXmlNode root = workbook.Root;
                sourceSheet._pivotStylesCache = null;
                bool canUseDeferredPivotValues = deferredPivotSource != null
                    && groupingMap.Count == 0
                    && generatedGroupingFields.Count == 0;
                // Counted before the table goes into the sheet, which then has a cell for each empty value too.
                sourceSheet.ValidatePivotFieldScan(r1 + 1, r2, sourceSharedItemRequirements, c1, c2, generatedGroupingFields.Count,
                    effectiveSavePivotCacheRecords, deferredPivotSource);
                if (deferredPivotSource != null && !canUseDeferredPivotValues) {
                    _excelDocument.MaterializeDeferredDataSetImport();
                }

                var fieldValueMap = canUseDeferredPivotValues
                    ? BuildPivotFieldValueMap(deferredPivotSource!, headers.Count, r1 + 1, r2, c1, sourceSharedItemRequirements, describeOthers: effectiveSavePivotCacheRecords)
                    : sourceSheet.BuildPivotFieldValueMap(headers.Count, r1 + 1, r2, c1, groupingMap, sourceSharedItemRequirements, describeOthers: effectiveSavePivotCacheRecords);
                PrepareNativeDateGroupingFields(generatedGroupingFields, fieldValueMap);
                var generatedFieldValueMap = sourceSheet.BuildGeneratedPivotFieldValueMap(generatedGroupingFields, r1 + 1, r2, c1);
                ReportPivotTiming("AddPivotTable.BuildFieldValueMap");
                if (deferredPivotSource != null && canUseDeferredPivotValues) {
                    _excelDocument.PreserveDeferredDataSetFastSaveModelAndClearCandidate();
                }
                ReportPivotTiming("AddPivotTable.PreserveFastSaveModel");

                var allFieldValueMap = BuildPivotTextValueMap(fieldValueMap, generatedFieldValueMap, calculatedFieldList.Count, allFields.Count);
                foreach (var pair in groupingMap) {
                    PivotFieldValues? numericLabels = BuildAuthorNumericGroupLabels(pair.Value);
                    if (numericLabels != null) allFieldValueMap[pair.Key] = numericLabels.TextValues;
                }
                ExpandGeneratedGroupingFieldOptions(fieldOptionMap, generatedFieldsBySource, allFields, allFieldValueMap);
                uint cacheId = NextPivotCacheId(root);
                ReportPivotTiming("AddPivotTable.PrepareCacheMetadata");

                int sourceRecordCount = Math.Max(0, r2 - r1);
                var cacheDef = new PivotXml.PivotCacheDefinition {
                    CacheSource = new PivotXml.CacheSource {
                        Type = PivotXml.SourceValues.Worksheet,
                        WorksheetSource = new PivotXml.WorksheetSource {
                            Sheet = sourceSheet.Name,
                            Reference = sourceRange
                        }
                    },
                    CacheFields = new PivotXml.CacheFields { Count = (uint)allFields.Count },
                    CreatedVersion = PivotAuthoringVersion,
                    RefreshedVersion = PivotAuthoringVersion,
                    MinRefreshableVersion = PivotMinimumRefreshableVersion,
                    RecordCount = effectiveSavePivotCacheRecords ? (uint)sourceRecordCount : null,
                    SaveData = effectiveSavePivotCacheRecords,
                    // The sheet holds no results yet, so without a refresh Excel opens an empty pivot table.
                    RefreshOnLoad = options?.RefreshOnOpen ?? true
                };

                for (int i = 0; i < headers.Count; i++) {
                    string header = headers[i];
                    var cacheField = new PivotXml.CacheField { Name = header };
                    groupingMap.TryGetValue(i, out var grouping);
                    cacheField.SharedItems = BuildSharedItems(fieldValueMap[i], grouping, sourceSharedItemRequirements[i]);
                    if (grouping != null) {
                        cacheField.FieldGroup = generatedFieldsBySource.TryGetValue(i, out var dateFields)
                            && generatedGroupingFields.Where(field => field.SourceIndex == i).All(field => field.NativeGrouping != null)
                            ? new PivotXml.FieldGroup { ParentId = (uint)OutermostDateField(generatedGroupingFields, i) }
                            : CreatePivotFieldGroup(grouping, fieldValueMap[i],
                                grouping.GroupBy == ExcelPivotGroupBy.Range ? (uint)i : null);
                    }
                    cacheDef.CacheFields.Append(cacheField);
                }

                for (int i = 0; i < generatedGroupingFields.Count; i++) {
                    var generatedField = generatedGroupingFields[i];
                    var cacheField = new PivotXml.CacheField {
                        Name = generatedField.FieldName,
                        DatabaseField = false
                    };
                    cacheField.FieldGroup = CreatePivotFieldGroup(
                        generatedField.NativeGrouping?.Grouping ?? generatedField.Grouping,
                        generatedFieldValueMap[i],
                        (uint)generatedField.SourceIndex);
                    cacheDef.CacheFields.Append(cacheField);
                }

                foreach (var calculatedField in calculatedFieldList) {
                    var cacheField = new PivotXml.CacheField {
                        Name = calculatedField.Name,
                        Formula = calculatedField.Formula,
                        DatabaseField = false
                    };
                    if (!string.IsNullOrWhiteSpace(calculatedField.Caption)) cacheField.Caption = calculatedField.Caption;
                    uint? numberFormatId = ResolveNumberFormatId(calculatedField.NumberFormatId, calculatedField.NumberFormat);
                    if (numberFormatId.HasValue) cacheField.NumberFormatId = numberFormatId.Value;
                    cacheDef.CacheFields.Append(cacheField);
                }
                ReportPivotTiming("AddPivotTable.BuildCacheFields");

                PivotXml.PivotCacheRecords? cacheRecords = !effectiveSavePivotCacheRecords ? new PivotXml.PivotCacheRecords { Count = 0U }
                    : canUseDeferredPivotValues ? null
                    : sourceSheet.BuildPivotCacheRecords(
                        headers.Count,
                        r1 + 1,
                        r2,
                        c1,
                        groupingMap,
                        fieldValueMap,
                        sourceSharedItemRequirements);
                ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
                string pivotName = EnsureUniquePivotTableName(name, worksheet.PartsOfKind(ExcelPartKind.Pivot)
                    .Select(part => part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name)
                    .Where(existing => !string.IsNullOrWhiteSpace(existing)).Select(existing => existing!));

                var pivotFields = new PivotXml.PivotFields { Count = (uint)allFields.Count };
                PivotXml.CacheField[] cacheFieldsForItems = cacheDef.CacheFields!.Elements<PivotXml.CacheField>().ToArray();
                for (int i = 0; i < allFields.Count; i++) {
                    ExcelPivotFieldOptions? options = null;
                    if (fieldOptionMap != null) {
                        fieldOptionMap.TryGetValue(i, out options);
                    }

                    var pivotField = new PivotXml.PivotField { ShowAll = options?.ShowAll ?? false };
                    // Excel lays each field out by its own flags, which default to the compact form.
                    if (layout != ExcelPivotLayout.Compact) pivotField.Compact = false;
                    if (layout == ExcelPivotLayout.Tabular) pivotField.Outline = false;
                    if (pageFieldIndices.Contains(i)) pivotField.Axis = PivotXml.PivotTableAxisValues.AxisPage;
                    if (rowFieldIndices.Contains(i)) pivotField.Axis = PivotXml.PivotTableAxisValues.AxisRow;
                    if (columnFieldIndices.Contains(i)) pivotField.Axis = PivotXml.PivotTableAxisValues.AxisColumn;
                    if (dataFieldIndices.Contains(i)) pivotField.DataField = true;
                    IReadOnlyList<string> values = options != null ? allFieldValueMap[i] : Array.Empty<string>();
                    ApplyPivotFieldOptions(pivotField, options, values);
                    if (pivotField.Axis != null) EnsurePivotFieldItems(pivotField, cacheFieldsForItems[i]);
                    pivotFields.Append(pivotField);
                }
                ReportPivotTiming("AddPivotTable.BuildPivotFields");

                var rowFieldsElement = rowFieldIndices.Count > 0 ? new PivotXml.RowFields { Count = (uint)rowFieldIndices.Count } : null;
                if (rowFieldsElement != null) {
                    foreach (int idx in rowFieldIndices) rowFieldsElement.Append(new PivotXml.Field { Index = idx });
                }

                var columnFieldsElement = columnFieldIndices.Count > 0 ? new PivotXml.ColumnFields { Count = (uint)columnFieldIndices.Count } : null;
                if (columnFieldsElement != null) {
                    foreach (int idx in columnFieldIndices) columnFieldsElement.Append(new PivotXml.Field { Index = idx });
                }
                if (dataFieldList.Count > 1) {
                    if (dataOnRows == true) {
                        rowFieldsElement ??= new PivotXml.RowFields();
                        rowFieldsElement.InsertAt(new PivotXml.Field { Index = -2 }, valuesAxisPosition ?? rowFieldIndices.Count);
                        rowFieldsElement.Count = (uint)rowFieldsElement.ChildElements.Count;
                    } else {
                        columnFieldsElement ??= new PivotXml.ColumnFields();
                        columnFieldsElement.InsertAt(new PivotXml.Field { Index = -2 }, valuesAxisPosition ?? columnFieldIndices.Count);
                        columnFieldsElement.Count = (uint)columnFieldsElement.ChildElements.Count;
                    }
                }

                var pageFieldsElement = pageFieldIndices.Count > 0 ? new PivotXml.PageFields { Count = (uint)pageFieldIndices.Count } : null;
                if (pageFieldsElement != null) {
                    foreach (int idx in pageFieldIndices) {
                        ExcelPivotFieldOptions? options = null;
                        if (fieldOptionMap != null) {
                            fieldOptionMap.TryGetValue(idx, out options);
                        }

                        IReadOnlyList<string> values = options?.SelectedItem != null ? allFieldValueMap[idx] : Array.Empty<string>();
                        pageFieldsElement.Append(CreatePageField(idx, options, values));
                    }
                }

                var dataFieldsElement = new PivotXml.DataFields { Count = (uint)dataFieldList.Count };
                foreach (var df in dataFieldList) {
                    int idx = ResolveFieldIndex(df.FieldName, headerIndex, nameof(dataFields));
                    string display = df.DisplayName ?? $"{df.Function} of {allFields[idx]}";
                    var dataField = new PivotXml.DataField {
                        Name = display,
                        Field = (uint)idx,
                        Subtotal = df.Function.ToOpenXmlToken()
                    };
                    uint? numberFormatId = ResolveNumberFormatId(df.NumberFormatId, df.NumberFormat);
                    if (numberFormatId.HasValue) dataField.NumberFormatId = numberFormatId.Value;
                    if (df.ShowDataAs.HasValue) dataField.ShowDataAs = df.ShowDataAs.Value.ToOpenXmlToken();
                    if (df.BaseField.HasValue) dataField.BaseField = df.BaseField.Value;
                    if (df.BaseItem.HasValue) dataField.BaseItem = df.BaseItem.Value;
                    dataFieldsElement.Append(dataField);
                }

                PivotXml.PivotFilters? pivotFiltersElement = CreatePivotFilters(pivotFilterList, headerIndex, dataFieldList, _excelDocument.DateSystem);
                if (pivotFiltersElement != null) {
                    var savedPivotFields = pivotFields.Elements<PivotXml.PivotField>().ToArray();
                    foreach (PivotXml.PivotFilter filter in pivotFiltersElement.Elements<PivotXml.PivotFilter>()) {
                        if (filter.MeasureField != null && filter.Field != null)
                            savedPivotFields[filter.Field.Value].MeasureFilter = true;
                    }
                }

                PivotXml.Location location = BuildPivotLocation(destRow, destCol, layout, rowFieldsElement, columnFieldsElement,
                    columnFieldIndices.Count, pageFieldIndices.Count, dataFieldList.Count);

                var pivotDefinition = new PivotXml.PivotTableDefinition {
                    Name = pivotName,
                    CacheId = cacheId,
                    CreatedVersion = PivotAuthoringVersion,
                    UpdatedVersion = PivotAuthoringVersion,
                    MinRefreshableVersion = PivotMinimumRefreshableVersion,
                    ApplyNumberFormats = true,
                    ApplyBorderFormats = true,
                    ApplyAlignmentFormats = true,
                    ApplyWidthHeightFormats = true,
                    ApplyPatternFormats = true,
                    UseAutoFormatting = true,
                    PreserveFormatting = options?.PreserveFormatting ?? true,
                    RowGrandTotals = showRowGrandTotals,
                    ColumnGrandTotals = showColumnGrandTotals,
                    MultipleFieldFilters = true,
                    DataCaption = "Values",
                    Location = location,
                    PivotFields = pivotFields,
                    PivotFilters = pivotFiltersElement,
                    DataFields = dataFieldsElement
                };
                if (!string.IsNullOrWhiteSpace(pivotStyleName)) {
                    pivotDefinition.StyleInfo = new PivotXml.PivotTableStyleInfo {
                        Name = pivotStyleName,
                        ShowRowHeaders = true,
                        ShowColumnHeaders = true,
                        ShowRowStripes = false,
                        ShowColumnStripes = false,
                        ShowLastColumn = true
                    };
                }

                if (rowFieldsElement != null) pivotDefinition.RowFields = rowFieldsElement;
                if (columnFieldsElement != null) pivotDefinition.ColumnFields = columnFieldsElement;
                if (pageFieldsElement != null) pivotDefinition.PageFields = pageFieldsElement;

                switch (layout) {
                    case ExcelPivotLayout.Compact:
                        pivotDefinition.CompactData = true;
                        pivotDefinition.Outline = true;
                        pivotDefinition.OutlineData = true;
                        break;
                    case ExcelPivotLayout.Outline:
                        pivotDefinition.Compact = false;
                        pivotDefinition.CompactData = false;
                        pivotDefinition.Outline = true;
                        pivotDefinition.OutlineData = true;
                        break;
                    case ExcelPivotLayout.Tabular:
                        pivotDefinition.Compact = false;
                        pivotDefinition.CompactData = false;
                        pivotDefinition.OutlineData = false;
                        break;
                }

                if (dataOnRows.HasValue) pivotDefinition.DataOnRows = dataOnRows.Value;
                if (showHeaders.HasValue) pivotDefinition.ShowHeaders = showHeaders.Value;
                if (showEmptyRows.HasValue) pivotDefinition.ShowEmptyRow = showEmptyRows.Value;
                if (showEmptyColumns.HasValue) pivotDefinition.ShowEmptyColumn = showEmptyColumns.Value;
                if (showDrill.HasValue) pivotDefinition.ShowDrill = showDrill.Value;
                if (!string.IsNullOrWhiteSpace(rowHeaderCaption)) pivotDefinition.RowHeaderCaption = rowHeaderCaption;
                if (!string.IsNullOrWhiteSpace(columnHeaderCaption)) pivotDefinition.ColumnHeaderCaption = columnHeaderCaption;
                if (!string.IsNullOrWhiteSpace(grandTotalCaption)) pivotDefinition.GrandTotalCaption = grandTotalCaption;
                if (!string.IsNullOrWhiteSpace(missingCaption)) pivotDefinition.MissingCaption = missingCaption;
                if (!string.IsNullOrWhiteSpace(errorCaption)) pivotDefinition.ErrorCaption = errorCaption;
                if (showDataDropDown.HasValue) pivotDefinition.ShowDataDropDown = showDataDropDown.Value;
                if (showDropZones.HasValue) pivotDefinition.ShowDropZones = showDropZones.Value;
                if (showDataTips.HasValue) pivotDefinition.ShowDataTips = showDataTips.Value;
                if (showMemberPropertyTips.HasValue) pivotDefinition.ShowMemberPropertyTips = showMemberPropertyTips.Value;
                if (fieldListSortAscending.HasValue) pivotDefinition.FieldListSortAscending = fieldListSortAscending.Value;
                if (customListSort.HasValue) pivotDefinition.CustomListSort = customListSort.Value;
                if (options?.EnableDrill.HasValue == true) pivotDefinition.EnableDrill = options.EnableDrill.Value;

                // Everything that can refuse the pivot has run by now, so a refused one leaves no part behind.
                byte[]? cacheRecordContent = cacheRecords?.ToBytes();
                cacheDef.Write(Stream.Null);
                pivotDefinition.Write(Stream.Null);
                var cacheDefPart = workbook.AddNewPart(ExcelPartKind.PivotCacheDefinition);
                var cacheRecordsPart = cacheDefPart.AddNewPart(ExcelPartKind.PivotCacheRecords);
                cacheDef.Id = cacheDefPart.GetIdOfPart(cacheRecordsPart);
                cacheDefPart.WritePivotXml(cacheDef);
                if (cacheRecords != null) {
                    cacheRecordsPart.WritePivotXml(cacheRecords, cacheRecordContent);
                } else {
                    WritePivotCacheRecords(
                        cacheRecordsPart,
                        deferredPivotSource!,
                        headers.Count,
                        r1 + 1,
                        r2,
                        c1,
                        fieldValueMap,
                        sourceSharedItemRequirements);
                }
                ReportPivotTiming("AddPivotTable.BuildAndSaveCacheRecords");

                OfficeXmlNode pivotCaches = root.Child(spreadsheet, "pivotCaches");
                if (pivotCaches.IsNone) pivotCaches = root.Append(root.CreateElement(spreadsheet, "pivotCaches"));
                OfficeXmlNode cacheEntry = pivotCaches.Append(pivotCaches.CreateElement(spreadsheet, "pivotCache"));
                cacheEntry.SetUInt32Attribute("cacheId", cacheId);
                cacheEntry.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbook.GetIdOfPart(cacheDefPart));

                ExcelPartRef pivotPart = worksheet.AddNewPart(ExcelPartKind.Pivot);
                pivotPart.AddRelatedPart(cacheDefPart);
                pivotPart.WritePivotXml(pivotDefinition);
                string pivotRelationship = worksheet.GetIdOfPart(pivotPart)!;
                created = new ExcelPivotTable(this,
                    () => ExcelPartRef.WorksheetForMetadata(this).GetPartById(pivotRelationship)
                        .ReadPivotXml<PivotXml.PivotTableDefinition>()!.Name!,
                    sourceRange, destinationCell);
                ReportPivotTiming("AddPivotTable.BuildAndSavePivotDefinition");
            });
            return created!;
        }

        private static int ResolveFieldIndex(string field, IDictionary<string, int> headerIndex, string paramName) {
            var key = field.Trim();
            if (!headerIndex.TryGetValue(key, out int idx)) {
                throw new ArgumentException($"Field '{field}' was not found in pivot source headers.", paramName);
            }
            return idx;
        }

        // Excel 2016. Slicers and timelines need a pivot table and cache of at least the version that introduced them.
        internal const uint PivotAuthoringVersion = 6U;
        internal const uint PivotMinimumRefreshableVersion = 3U;

        private static int OutermostDateField(IReadOnlyList<GeneratedPivotGroupingField> fields, int sourceIndex) =>
            fields.Where(field => field.SourceIndex == sourceIndex).OrderByDescending(field => field.GroupBy).First().FieldIndex;

        // The offsets have to lie inside the range: Excel reads the headers and the first data cell from them.
        private static PivotXml.Location BuildPivotLocation(int startRow, int startColumn, ExcelPivotLayout layout,
            PivotXml.RowFields? rowFields, PivotXml.ColumnFields? columnFields, int realColumnFields, int pageFields, int dataFields) {
            int rowLevels = rowFields?.ChildElements.Count ?? 0;
            int columnLevels = columnFields?.ChildElements.Count ?? 0;
            int firstDataRow = realColumnFields > 0 ? columnLevels + 1 : 1;
            int firstDataColumn = layout == ExcelPivotLayout.Compact ? Math.Min(rowLevels, 1) : rowLevels;
            if (firstDataColumn == 0 && dataFields == 1 && realColumnFields > 0) firstDataColumn = 1;
            int dataColumns = columnLevels > realColumnFields ? dataFields : 1;
            var location = new PivotXml.Location {
                Reference = $"{ExcelA1.CellReference(startRow, startColumn)}:"
                    + ExcelA1.CellReference(startRow + firstDataRow, startColumn + firstDataColumn + dataColumns - 1),
                FirstHeaderRow = realColumnFields > 0 || columnLevels == 0 ? 1U : 0U,
                FirstDataRow = (uint)firstDataRow,
                FirstDataColumn = (uint)firstDataColumn
            };
            if (pageFields > 0) {
                location.RowPageCount = (uint)pageFields;
                location.ColumnPageCount = 1U;
            }
            return location;
        }

        /// <summary>Gives a pivot table written by OfficeIMO 4.0 or 4.1 its versions and offsets that lie inside its range.</summary>
        internal static void RepairEarlierPivotTable(PivotXml.PivotTableDefinition table) {
            table.CreatedVersion ??= PivotAuthoringVersion;
            table.UpdatedVersion ??= PivotAuthoringVersion;
            table.MinRefreshableVersion ??= PivotMinimumRefreshableVersion;

            // Those versions wrote two rows with the data in a third. Results stored later have a range and offsets of their own.
            if (table.Location is not { FirstHeaderRow: 1U, FirstDataRow: 2U, FirstDataColumn: 1U } location
                || !ExcelA1.TryParseRange(location.Reference ?? string.Empty, out int row, out int column, out int lastRow, out _)
                || lastRow != row + 1) return;
            // They set no layout on the fields, so Excel shows each of these pivots in the compact form.
            table.Location = BuildPivotLocation(row, column, ExcelPivotLayout.Compact, table.RowFields, table.ColumnFields,
                table.ColumnFields?.Elements<PivotXml.Field>().Count(field => field.Index != -2) ?? 0,
                table.PageFields?.ChildElements.Count ?? 0, table.DataFields?.ChildElements.Count ?? 0);
        }

        private static uint NextPivotCacheId(OfficeXmlNode workbook) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            uint maximum = 0;
            foreach (OfficeXmlNode cache in workbook.Child(spreadsheet, "pivotCaches").Children(spreadsheet, "pivotCache")) {
                maximum = Math.Max(maximum, cache.UInt32Attribute("cacheId") ?? 0U);
            }
            return maximum + 1U;
        }
    }
}
