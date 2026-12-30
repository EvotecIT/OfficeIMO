using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal const string SlicerGraphicDataUri = "http://schemas.microsoft.com/office/drawing/2010/slicer";
        internal const string TimelineGraphicDataUri = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";
        private const string Excel2010PivotInteractionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string Excel2013PivotInteractionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

        /// <summary>Adds a native Excel slicer view that filters a PivotTable field or an Excel table column.</summary>
        /// <param name="source">
        /// Name of the PivotTable or of the Excel table (name or display name) the slicer filters. A name used by both a
        /// PivotTable and a table is refused as ambiguous.
        /// </param>
        /// <param name="sourceField">PivotTable field or table column the slicer lists.</param>
        /// <param name="worksheetName">Worksheet that displays the slicer.</param>
        /// <param name="options">Placement, caption, style and cache options.</param>
        /// <remarks>
        /// A table slicer starts with every item selected; Excel builds its item list from the table when the workbook
        /// opens. <see cref="ExcelSlicerViewOptions.CacheName"/> reuses an existing cache bound to the same source.
        /// </remarks>
        public ExcelPivotInteractionInfo AddSlicer(
            string source,
            string sourceField,
            string worksheetName,
            ExcelSlicerViewOptions? options = null) {
            options ??= new ExcelSlicerViewOptions();
            if (string.IsNullOrWhiteSpace(source)) throw new ArgumentNullException(nameof(source));
            if (string.IsNullOrWhiteSpace(sourceField)) throw new ArgumentNullException(nameof(sourceField));
            if (TryFindSlicerTable(source, out SlicerTableSource table)) {
                if (GetPivotTables().Any(pivotTable => string.Equals(pivotTable.Name, source.Trim(), StringComparison.OrdinalIgnoreCase))) {
                    throw new InvalidOperationException($"'{source}' names both a PivotTable and an Excel table; rename one of them to add a slicer.");
                }
                return AddTableSlicer(table, sourceField.Trim(), worksheetName, options);
            }

            RepairEarlierPivots();
            string pivotTableName = source;
            ExcelPivotTableInfo pivot = ValidatePivotInteractionBinding(pivotTableName, sourceField);
            ExcelSheet targetSheet = ResolvePivotInteractionWorksheet(worksheetName);
            ValidatePivotInteractionPlacement(options.Row, options.Column, options.Width, options.Height);
            if (options.ItemColumns < 1 || options.ItemColumns > 20000) {
                throw new ArgumentOutOfRangeException(nameof(options), "Slicer item columns must be between 1 and 20,000.");
            }

            ExcelPivotInteractionInfo? created = null;
            targetSheet.ApplyTransactionalMutation(_ => {
                string viewName = ResolveNativeInteractionName(
                    options.Name,
                    "Slicer_" + sourceField.Trim(),
                    EnumeratePivotInteractionNames());
                ExcelPartRef pivotPart = RequirePivotTablePart(pivot);
                ExcelPartRef cachePart = ResolveOrCreateSlicerCache(
                    pivot,
                    pivotPart,
                    sourceField.Trim(),
                    options.CacheName);
                string cacheName = cachePart.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name
                    ?? throw new InvalidDataException("Native slicer cache has no name.");

                ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(targetSheet);
                ExcelPartRef slicersPart = FindSlicerViewPart(worksheetPart, tableSlicers: false);
                if (slicersPart.IsNone) slicersPart = worksheetPart.AddNewPart(ExcelPartKind.Slicers);
                var views = slicersPart.ReadPivotXml<PivotXml.Slicers>() ?? new PivotXml.Slicers();
                views.Append(new PivotXml.Slicer {
                    Name = viewName,
                    Cache = cacheName,
                    Caption = string.IsNullOrWhiteSpace(options.Caption) ? sourceField.Trim() : options.Caption!.Trim(),
                    ColumnCount = (uint)options.ItemColumns,
                    ShowCaption = options.ShowCaption,
                    LockedPosition = options.LockedPosition,
                    RowHeight = 19U * 12700U,
                    Style = ValidateBuiltInInteractionStyle(options.Style, "SlicerStyle", 6)
                });
                slicersPart.WritePivotXml(views);
                EnsureWorksheetSlicerReference(ExcelPartRef.Worksheet(targetSheet), slicersPart);
                targetSheet.AddPivotInteractionDrawing(
                    viewName,
                    options.Row,
                    options.Column,
                    options.Width,
                    options.Height,
                    timeline: false);
                ExcelPartRef.SaveWorksheetElement(targetSheet);
                MarkMetadataPartChanged();
                created = new ExcelPivotInteractionInfo(
                    ExcelPivotInteractionCacheKind.Slicer,
                    viewName,
                    cacheName,
                    sourceField.Trim(),
                    pivot.Name,
                    targetSheet.Name,
                    RequireRelationshipId(ExcelPartRef.Worksheet(targetSheet), slicersPart));
                return 1;
            }, new ExcelMutationPlanOptions(), CancellationToken.None);
            return created!;
        }

        /// <summary>Adds a native Excel timeline view bound to a date-only PivotTable field.</summary>
        public ExcelPivotInteractionInfo AddPivotTimeline(
            string pivotTableName,
            string sourceField,
            string worksheetName,
            ExcelTimelineViewOptions? options = null) {
            options ??= new ExcelTimelineViewOptions();
            RepairEarlierPivots();
            ExcelSheet targetSheet = ResolvePivotInteractionWorksheet(worksheetName);
            ValidatePivotInteractionPlacement(options.Row, options.Column, options.Width, options.Height);
            if (!Enum.IsDefined(typeof(ExcelTimelineLevel), options.Level)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Timeline level is invalid.");
            }

            ExcelPivotInteractionInfo? created = null;
            targetSheet.ApplyTransactionalMutation(_ => {
                ExcelPivotTableInfo pivot = ValidatePivotInteractionBinding(pivotTableName, sourceField);
                ExcelPartRef pivotPart = RequirePivotTablePart(pivot);
                if (!IsDateOnlyPivotSourceField(pivot, sourceField.Trim())) {
                    throw new ArgumentException(
                        $"Field '{sourceField}' is not a date-only source field and cannot be used for a timeline.",
                        nameof(sourceField));
                }
                ExcelPartRef compatibleCache = FindCompatibleTimelineCache(
                    pivot,
                    sourceField.Trim(),
                    options.CacheName);
                (DateTime Minimum, DateTime Maximum)? sourceBounds = null;
                if (compatibleCache.IsNone) {
                    PivotXml.CacheField sourceCacheField = GetPivotSourceCacheField(pivotPart, sourceField.Trim(), out int _);
                    sourceBounds = GetTimelineBounds(sourceCacheField, pivot);
                }
                string viewName = ResolveNativeInteractionName(
                    options.Name,
                    "Timeline_" + sourceField.Trim(),
                    EnumeratePivotInteractionNames());
                ExcelPartRef cachePart = ResolveOrCreateTimelineCache(
                    pivot,
                    pivotPart,
                    sourceField.Trim(),
                    options.CacheName,
                    compatibleCache,
                    sourceBounds);
                string cacheName = cachePart.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.Name
                    ?? throw new InvalidDataException("Native timeline cache has no name.");

                ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(targetSheet);
                ExcelPartRef timelinesPart = worksheetPart.FirstPartOfKind(ExcelPartKind.Timeline);
                if (timelinesPart.IsNone) timelinesPart = worksheetPart.AddNewPart(ExcelPartKind.Timeline);
                var views = timelinesPart.ReadPivotXml<PivotXml.Timelines>() ?? new PivotXml.Timelines();
                views.Append(new PivotXml.Timeline {
                    Name = viewName,
                    Cache = cacheName,
                    Caption = string.IsNullOrWhiteSpace(options.Caption) ? sourceField.Trim() : options.Caption!.Trim(),
                    ShowHeader = options.ShowHeader,
                    ShowSelectionLabel = options.ShowSelectionLabel,
                    ShowTimeLevel = options.ShowTimeLevel,
                    ShowHorizontalScrollbar = options.ShowHorizontalScrollbar,
                    Level = (uint)options.Level,
                    SelectionLevel = (uint)options.Level,
                    Style = ValidateBuiltInInteractionStyle(NormalizeTimelineStyle(options.Style), "TimeSlicerStyle", 6)
                });
                timelinesPart.WritePivotXml(views);
                EnsureWorksheetTimelineReference(ExcelPartRef.Worksheet(targetSheet), timelinesPart);
                targetSheet.AddPivotInteractionDrawing(
                    viewName,
                    options.Row,
                    options.Column,
                    options.Width,
                    options.Height,
                    timeline: true);
                ExcelPartRef.SaveWorksheetElement(targetSheet);
                MarkMetadataPartChanged();
                created = new ExcelPivotInteractionInfo(
                    ExcelPivotInteractionCacheKind.Timeline,
                    viewName,
                    cacheName,
                    sourceField.Trim(),
                    pivot.Name,
                    targetSheet.Name,
                    RequireRelationshipId(ExcelPartRef.Worksheet(targetSheet), timelinesPart));
                return 1;
            }, new ExcelMutationPlanOptions(), CancellationToken.None);
            return created!;
        }

        /// <summary>Returns native slicer and timeline views across the workbook.</summary>
        public IReadOnlyList<ExcelPivotInteractionInfo> GetPivotInteractions() {
            return ExecuteReadAfterMaterializing(() => {
                var interactions = new List<ExcelPivotInteractionInfo>();
                ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
                var slicerCaches = workbookPart.PartsOfKind(ExcelPartKind.SlicerCache)
                    .Where(part => part.ReadPivotXml<PivotXml.SlicerCacheDefinition>() != null)
                    .GroupBy(part => part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()!.Name ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
                var timelineCaches = workbookPart.PartsOfKind(ExcelPartKind.TimelineCache)
                    .Where(part => part.ReadPivotXml<PivotXml.TimelineCacheDefinition>() != null)
                    .GroupBy(part => part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()!.Name ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);

                Dictionary<uint, string> tableNames = ReadTableNamesById();
                foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                    foreach (ExcelPartRef part in ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Slicers)) {
                        foreach (PivotXml.Slicer view in part.ReadPivotXml<PivotXml.Slicers>()?.Elements<PivotXml.Slicer>() ?? Enumerable.Empty<PivotXml.Slicer>()) {
                            string cacheName = view.Cache ?? string.Empty;
                            slicerCaches.TryGetValue(cacheName, out ExcelPartRef cache);
                            PivotXml.SlicerCacheDefinition? definition = cache.ReadPivotXml<PivotXml.SlicerCacheDefinition>();
                            PivotXml.SlicerCachePivotTable? pivot = definition?
                                .SlicerCachePivotTables?.Elements<PivotXml.SlicerCachePivotTable>().FirstOrDefault();
                            string? tableName = ReadTableSlicerBinding(definition) is { } binding
                                && tableNames.TryGetValue(binding.TableId, out string? boundTable) ? boundTable : null;
                            interactions.Add(new ExcelPivotInteractionInfo(
                                ExcelPivotInteractionCacheKind.Slicer,
                                view.Name ?? string.Empty,
                                cacheName,
                                tableName == null ? definition?.SourceName ?? string.Empty : Utilities.ExcelSanitizer.DecodeXString(definition?.SourceName ?? string.Empty),
                                pivot?.Name,
                                sheet.Name,
                                RequireRelationshipId(ExcelPartRef.Worksheet(sheet), part),
                                tableName));
                        }
                    }
                    foreach (ExcelPartRef part in ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Timeline)) {
                        foreach (PivotXml.Timeline view in part.ReadPivotXml<PivotXml.Timelines>()?.Elements<PivotXml.Timeline>() ?? Enumerable.Empty<PivotXml.Timeline>()) {
                            string cacheName = view.Cache ?? string.Empty;
                            timelineCaches.TryGetValue(cacheName, out ExcelPartRef cache);
                            PivotXml.TimelineCachePivotTable? pivot = cache.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?
                                .TimelineCachePivotTables?.Elements<PivotXml.TimelineCachePivotTable>().FirstOrDefault();
                            interactions.Add(new ExcelPivotInteractionInfo(
                                ExcelPivotInteractionCacheKind.Timeline,
                                view.Name ?? string.Empty,
                                cacheName,
                                cache.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.SourceName ?? string.Empty,
                                pivot?.Name,
                                sheet.Name,
                                RequireRelationshipId(ExcelPartRef.Worksheet(sheet), part)));
                        }
                    }
                }
                return interactions
                    .OrderBy(item => item.WorksheetName, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(item => item.Name, StringComparer.OrdinalIgnoreCase)
                    .ToArray();
            });
        }

        /// <summary>Removes one native slicer or timeline view and optionally its unused cache.</summary>
        public bool RemovePivotInteraction(string name, bool removeUnusedCache = true) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentNullException(nameof(name));
            ExcelPivotInteractionInfo? interaction = GetPivotInteractions().FirstOrDefault(item =>
                string.Equals(item.Name, name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (interaction == null) return false;
            ExcelSheet sheet = this[interaction.WorksheetName];
            bool removed = false;
            sheet.ApplyTransactionalMutation(_ => {
                if (interaction.Kind == ExcelPivotInteractionCacheKind.Slicer) {
                    ExcelPartRef part = ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Slicers).FirstOrDefault(candidate =>
                        candidate.ReadPivotXml<PivotXml.Slicers>()?.Elements<PivotXml.Slicer>().Any(view =>
                            string.Equals(view.Name, interaction.Name, StringComparison.OrdinalIgnoreCase)) == true);
                    PivotXml.Slicer? view = part.ReadPivotXml<PivotXml.Slicers>()?.Elements<PivotXml.Slicer>().FirstOrDefault(candidate =>
                        string.Equals(candidate.Name, interaction.Name, StringComparison.OrdinalIgnoreCase));
                    if (view != null) {
                        view.Remove();
                        sheet.RemovePivotInteractionDrawing(interaction.Name, timeline: false);
                        CleanupSlicerViewPart(ExcelPartRef.Worksheet(sheet), part);
                        removed = true;
                    }
                } else {
                    ExcelPartRef part = ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Timeline).FirstOrDefault(candidate =>
                        candidate.ReadPivotXml<PivotXml.Timelines>()?.Elements<PivotXml.Timeline>().Any(view =>
                            string.Equals(view.Name, interaction.Name, StringComparison.OrdinalIgnoreCase)) == true);
                    PivotXml.Timeline? view = part.ReadPivotXml<PivotXml.Timelines>()?.Elements<PivotXml.Timeline>().FirstOrDefault(candidate =>
                        string.Equals(candidate.Name, interaction.Name, StringComparison.OrdinalIgnoreCase));
                    if (view != null) {
                        view.Remove();
                        sheet.RemovePivotInteractionDrawing(interaction.Name, timeline: true);
                        CleanupTimelineViewPart(ExcelPartRef.Worksheet(sheet), part);
                        removed = true;
                    }
                }

                if (removed
                    && removeUnusedCache
                    && !IsNativeInteractionCacheInUse(interaction.Kind, interaction.CacheName)) {
                    RemoveNativeInteractionCache(interaction.Kind, interaction.CacheName);
                }
                if (removed) MarkMetadataPartChanged();
                return removed ? 1 : 0;
            }, new ExcelMutationPlanOptions(), CancellationToken.None);
            return removed;
        }

        private bool IsNativeInteractionCacheInUse(
            ExcelPivotInteractionCacheKind kind,
            string cacheName) {
            if (kind == ExcelPivotInteractionCacheKind.Slicer) {
                return ExcelPartRef.WorksheetParts(this)
                    .SelectMany(part => part.PartsOfKind(ExcelPartKind.Slicers))
                    .SelectMany(part => part.ReadPivotXml<PivotXml.Slicers>()?.Elements<PivotXml.Slicer>() ?? Enumerable.Empty<PivotXml.Slicer>())
                    .Any(view => string.Equals(
                        view.Cache,
                        cacheName,
                        StringComparison.OrdinalIgnoreCase));
            }

            return ExcelPartRef.WorksheetParts(this)
                .SelectMany(part => part.PartsOfKind(ExcelPartKind.Timeline))
                .SelectMany(part => part.ReadPivotXml<PivotXml.Timelines>()?.Elements<PivotXml.Timeline>() ?? Enumerable.Empty<PivotXml.Timeline>())
                .Any(view => string.Equals(
                    view.Cache,
                    cacheName,
                    StringComparison.OrdinalIgnoreCase));
        }

        private ExcelSheet ResolvePivotInteractionWorksheet(string worksheetName) {
            if (string.IsNullOrWhiteSpace(worksheetName)) throw new ArgumentNullException(nameof(worksheetName));
            return Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, worksheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                ?? throw new ArgumentException($"Worksheet '{worksheetName}' was not found.", nameof(worksheetName));
        }

        private static void ValidatePivotInteractionPlacement(int row, int column, OfficeLength width, OfficeLength height) {
            if (row < 1 || row > 1_048_576) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1 || column > 16_384) throw new ArgumentOutOfRangeException(nameof(column));
            if (width < OfficeLength.Pixels(1)) throw new ArgumentOutOfRangeException(nameof(width));
            if (height < OfficeLength.Pixels(1)) throw new ArgumentOutOfRangeException(nameof(height));
        }

        // Earlier versions used names that Excel doesn't know.
        internal static string NormalizeTimelineStyle(string style) =>
            style != null && style.Trim().StartsWith("TimelineStyle", StringComparison.Ordinal) ? "TimeSlicerStyle" + style.Trim().Substring("TimelineStyle".Length) : style!;

        private static string ValidateBuiltInInteractionStyle(string style, string prefix, int maximum) {
            if (string.IsNullOrWhiteSpace(style)) return prefix + "Light2";
            string normalized = style.Trim();
            bool valid = Enumerable.Range(1, maximum).Any(index =>
                string.Equals(normalized, prefix + "Light" + index.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal)
                || string.Equals(normalized, prefix + "Dark" + index.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal));
            if (!valid && prefix == "SlicerStyle") {
                valid = normalized == "SlicerStyleOther1" || normalized == "SlicerStyleOther2";
            }
            return valid ? normalized : throw new ArgumentException($"'{style}' is not a supported built-in {prefix}.", nameof(style));
        }

        private static string ResolveNativeInteractionName(string? requested, string fallback, IEnumerable<string> existing) {
            var names = new HashSet<string>(existing, StringComparer.OrdinalIgnoreCase);
            string candidate = string.IsNullOrWhiteSpace(requested)
                ? CreatePivotInteractionCacheName(string.Empty, fallback).TrimStart('_')
                : requested!.Trim();
            if (candidate.Length == 0 || candidate.Length > 255) {
                throw new ArgumentException("Interaction names must contain 1 to 255 characters.", nameof(requested));
            }
            if (!names.Contains(candidate)) return candidate;
            if (!string.IsNullOrWhiteSpace(requested)) {
                throw new InvalidOperationException($"Pivot interaction '{candidate}' already exists.");
            }
            for (int suffix = 2; suffix <= names.Count + 1; suffix++) {
                string suffixText = "_" + suffix.ToString(CultureInfo.InvariantCulture);
                string generated = candidate.Substring(0, Math.Min(candidate.Length, 255 - suffixText.Length)) + suffixText;
                if (!names.Contains(generated)) return generated;
            }
            throw new InvalidOperationException("Unable to allocate a unique pivot interaction name.");
        }

        private IEnumerable<string> EnumeratePivotInteractionNames() {
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.Slicers)) {
                    foreach (PivotXml.Slicer view in part.ReadPivotXml<PivotXml.Slicers>()?.Elements<PivotXml.Slicer>() ?? Enumerable.Empty<PivotXml.Slicer>()) {
                        if (!string.IsNullOrWhiteSpace(view.Name)) yield return view.Name!;
                    }
                }
                foreach (ExcelPartRef part in worksheetPart.PartsOfKind(ExcelPartKind.Timeline)) {
                    foreach (PivotXml.Timeline view in part.ReadPivotXml<PivotXml.Timelines>()?.Elements<PivotXml.Timeline>() ?? Enumerable.Empty<PivotXml.Timeline>()) {
                        if (!string.IsNullOrWhiteSpace(view.Name)) yield return view.Name!;
                    }
                }
            }
        }

        private ExcelPartRef ResolveOrCreateSlicerCache(
            ExcelPivotTableInfo pivot,
            ExcelPartRef pivotPart,
            string sourceField,
            string? requestedCacheName) {
            ExcelPartRef existing = FindCompatibleSlicerCache(pivot, sourceField, requestedCacheName);
            if (existing.Exists) {
                PivotXml.SlicerCachePivotTables targets = existing.ReadPivotXml<PivotXml.SlicerCacheDefinition>()!.SlicerCachePivotTables
                    ?? existing.ReadPivotXml<PivotXml.SlicerCacheDefinition>()!.AppendChild(new PivotXml.SlicerCachePivotTables());
                if (!targets.Elements<PivotXml.SlicerCachePivotTable>().Any(item =>
                    string.Equals(item.Name, pivot.Name, StringComparison.OrdinalIgnoreCase))) {
                    targets.Append(new PivotXml.SlicerCachePivotTable { TabId = ResolvePivotInteractionSheetId(pivot), Name = pivot.Name });
                    existing.ReadPivotXml<PivotXml.SlicerCacheDefinition>()!.Save();
                }
                PreparePivotInteractionField(pivot, pivotPart, sourceField);
                return existing;
            }
            if (!string.IsNullOrWhiteSpace(requestedCacheName)) {
                throw new InvalidOperationException($"Native slicer cache '{requestedCacheName}' was not found with the requested PivotTable binding.");
            }

            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            string name = ResolveNativeInteractionName(null, "SlicerCache_" + ToDefinedNameText(sourceField), ExcelPartRef.Workbook(this)
                .PartsOfKind(ExcelPartKind.SlicerCache)
                .Select(part => part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name ?? string.Empty)
                .Concat(workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames")
                    .Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                    .Select(definedName => definedName.Attribute("name") ?? string.Empty)));
            uint pivotCacheId = PreparePivotInteractionField(pivot, pivotPart, sourceField);
            PivotXml.CacheField cacheField = GetPivotSourceCacheField(pivotPart, sourceField, out _);
            var items = new PivotXml.TabularSlicerCacheItems();
            int itemCount = ExcelSheet.PivotFieldItemCount(cacheField);
            if (itemCount == 0) throw new InvalidOperationException("Slicer source field contains no values.");
            SelectSlicerItems(items, itemCount);

            ExcelPartRef part = ExcelPartRef.Workbook(this).AddNewPart(ExcelPartKind.SlicerCache);
            part.WritePivotXml(new PivotXml.SlicerCacheDefinition(
                new PivotXml.SlicerCachePivotTables(
                    new PivotXml.SlicerCachePivotTable { TabId = ResolvePivotInteractionSheetId(pivot), Name = pivot.Name }),
                new PivotXml.SlicerCacheData(
                    new PivotXml.TabularSlicerCache(items) {
                        PivotCacheId = pivotCacheId,
                        SortOrder = PivotXml.TabularSlicerCacheSortOrderValues.Ascending,
                        CrossFilter = PivotXml.SlicerCacheCrossFilterValues.ShowItemsWithDataAtTop
                    })) {
                Name = name,
                SourceName = sourceField
            });
            // Excel gives every slicer cache a workbook name that evaluates to #N/A.
            AppendDefinedName(GetOrCreateDefinedNameList(workbook), name, SlicerCacheNameExpression, sheetIndex: null);
            InvalidateDefinedNameInputs();
            EnsureWorkbookSlicerReference(part);
            return part;
        }

        private static void SelectSlicerItems(PivotXml.TabularSlicerCacheItems items, int count) {
            for (int index = 0; index < count; index++) {
                items.Append(new PivotXml.TabularSlicerCacheItem { Atom = (uint)index, IsSelected = true });
            }
            items.Count = (uint)count;
        }

        private ExcelPartRef ResolveOrCreateTimelineCache(
            ExcelPivotTableInfo pivot,
            ExcelPartRef pivotPart,
            string sourceField,
            string? requestedCacheName,
            ExcelPartRef existing,
            (DateTime Minimum, DateTime Maximum)? sourceBounds) {
            if (existing.Exists) {
                PivotXml.TimelineCachePivotTables targets = existing.ReadPivotXml<PivotXml.TimelineCacheDefinition>()!.TimelineCachePivotTables
                    ?? existing.ReadPivotXml<PivotXml.TimelineCacheDefinition>()!.AppendChild(new PivotXml.TimelineCachePivotTables());
                if (!targets.Elements<PivotXml.TimelineCachePivotTable>().Any(item =>
                    string.Equals(item.Name, pivot.Name, StringComparison.OrdinalIgnoreCase))) {
                    targets.Append(new PivotXml.TimelineCachePivotTable { TabId = ResolvePivotInteractionSheetId(pivot), Name = pivot.Name });
                    existing.ReadPivotXml<PivotXml.TimelineCacheDefinition>()!.Save();
                }
                PreparePivotInteractionField(pivot, pivotPart, sourceField);
                return existing;
            }
            if (!string.IsNullOrWhiteSpace(requestedCacheName)) {
                throw new InvalidOperationException($"Native timeline cache '{requestedCacheName}' was not found with the requested PivotTable binding.");
            }

            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            string name = ResolveNativeInteractionName(null, "TimelineCache_" + ToDefinedNameText(sourceField), ExcelPartRef.Workbook(this)
                .PartsOfKind(ExcelPartKind.TimelineCache)
                .Select(part => part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.Name ?? string.Empty)
                .Concat(workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames")
                    .Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                    .Select(definedName => definedName.Attribute("name") ?? string.Empty)));
            if (!sourceBounds.HasValue) {
                throw new InvalidOperationException("Timeline source bounds were not resolved.");
            }
            (DateTime minimum, DateTime maximum) = sourceBounds.Value;
            uint pivotCacheId = PreparePivotInteractionField(pivot, pivotPart, sourceField);
            PivotXml.PivotTableDefinition table = pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()!;
            if (table.MinRefreshableVersion is not >= PivotTimelineMinimumVersion) {
                table.MinRefreshableVersion = PivotTimelineMinimumVersion;
                table.Save();
            }
            ExcelPartRef part = ExcelPartRef.Workbook(this).AddNewPart(ExcelPartKind.TimelineCache);
            part.WritePivotXml(new PivotXml.TimelineCacheDefinition(
                new PivotXml.TimelineCachePivotTables(
                    new PivotXml.TimelineCachePivotTable { TabId = ResolvePivotInteractionSheetId(pivot), Name = pivot.Name }),
                CreateUnfilteredTimelineState(minimum, maximum, pivotCacheId)) {
                Name = name,
                SourceName = sourceField
            });
            AppendDefinedName(GetOrCreateDefinedNameList(workbook), name, SlicerCacheNameExpression, sheetIndex: null);
            InvalidateDefinedNameInputs();
            EnsureWorkbookTimelineReference(part);
            return part;
        }

        // Whole years around the data and no selection: a timeline that filters nothing yet.
        private static PivotXml.TimelineState CreateUnfilteredTimelineState(DateTime minimum, DateTime maximum, uint pivotCacheId) =>
            new PivotXml.TimelineState(
                new PivotXml.BoundsTimelineRange {
                    StartDate = new DateTime(minimum.Year, 1, 1),
                    EndDate = maximum.Year == 9999 ? new DateTime(9999, 12, 31) : new DateTime(maximum.Year + 1, 1, 1)
                }) {
                MinimalRefreshVersion = 6U,
                LastRefreshVersion = 6U,
                PivotCacheId = pivotCacheId,
                FilterType = PivotXml.PivotFilterValues.Unknown
            };

        private ExcelPartRef FindCompatibleSlicerCache(ExcelPivotTableInfo pivot, string sourceField, string? requestedName) {
            return ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache).FirstOrDefault(part => {
                PivotXml.SlicerCacheDefinition? root = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>();
                if (root == null || !string.Equals(root.SourceName, sourceField, StringComparison.OrdinalIgnoreCase)) return false;
                if (!string.IsNullOrWhiteSpace(requestedName)
                    && !string.Equals(root.Name, requestedName!.Trim(), StringComparison.OrdinalIgnoreCase)) return false;
                return root.SlicerCachePivotTables?.Elements<PivotXml.SlicerCachePivotTable>().Any(item =>
                    PivotInteractionTargetUsesCache(item.Name, pivot.CacheId)) == true;
            });
        }

        private ExcelPartRef FindCompatibleTimelineCache(ExcelPivotTableInfo pivot, string sourceField, string? requestedName) {
            return ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.TimelineCache).FirstOrDefault(part => {
                PivotXml.TimelineCacheDefinition? root = part.ReadPivotXml<PivotXml.TimelineCacheDefinition>();
                if (root == null || !string.Equals(root.SourceName, sourceField, StringComparison.OrdinalIgnoreCase)) return false;
                if (!string.IsNullOrWhiteSpace(requestedName)
                    && !string.Equals(root.Name, requestedName!.Trim(), StringComparison.OrdinalIgnoreCase)) return false;
                return root.TimelineCachePivotTables?.Elements<PivotXml.TimelineCachePivotTable>().Any(item =>
                    PivotInteractionTargetUsesCache(item.Name, pivot.CacheId)) == true;
            });
        }

        private bool PivotInteractionTargetUsesCache(string? pivotName, uint cacheId) {
            if (string.IsNullOrWhiteSpace(pivotName)) return false;
            return ExcelPartRef.WorksheetParts(this)
                .SelectMany(part => part.PartsOfKind(ExcelPartKind.Pivot))
                .Any(part => part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.CacheId == cacheId
                    && string.Equals(part.ReadPivotXml<PivotXml.PivotTableDefinition>()?.Name, pivotName, StringComparison.OrdinalIgnoreCase));
        }

        private uint ResolvePivotInteractionSheetId(ExcelPivotTableInfo pivot) {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
            OfficeXmlNode sheets = workbook.Is(OfficeXmlNamespaces.SpreadsheetML, "workbook")
                ? workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "sheets")
                : default;
            OfficeXmlNode sheet = default;
            foreach (OfficeXmlNode item in sheets.Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) {
                if (string.Equals(item.Attribute("name"), pivot.SheetName, StringComparison.OrdinalIgnoreCase)) {
                    sheet = item;
                    break;
                }
            }
            return sheet.UInt32Attribute("sheetId")
                ?? throw new InvalidOperationException($"Pivot table worksheet '{pivot.SheetName}' has no stable sheet id.");
        }

        private static PivotXml.CacheField GetPivotSourceCacheField(ExcelPartRef pivotPart, string sourceField, out int index) {
            List<PivotXml.CacheField> fields = pivotPart.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition).ReadPivotXml<PivotXml.PivotCacheDefinition>()?
                .CacheFields?.Elements<PivotXml.CacheField>().ToList() ?? new List<PivotXml.CacheField>();
            index = fields.FindIndex(field => string.Equals(field.Name, sourceField, StringComparison.OrdinalIgnoreCase));
            if (index < 0) throw new InvalidOperationException($"Pivot cache field '{sourceField}' was not found.");
            return fields[index];
        }

        private (DateTime Minimum, DateTime Maximum) GetTimelineBounds(PivotXml.CacheField cacheField, ExcelPivotTableInfo pivot) {
            List<DateTime> values = cacheField.SharedItems?.Elements<PivotXml.DateTimeItem>()
                .Select(item => item.Val)
                .Where(value => value.HasValue)
                .Select(value => value!.Value)
                .ToList() ?? new List<DateTime>();
            if (values.Count == 0 && !string.IsNullOrWhiteSpace(pivot.SourceSheet)
                && !string.IsNullOrWhiteSpace(pivot.SourceRange)
                && ExcelA1.TryParseRange(pivot.SourceRange!.Replace("$", string.Empty), out int r1, out int c1, out int r2, out int c2)) {
                ExcelSheet? sheet = GetPivotInteractionSheetsForCurrentLock().FirstOrDefault(item =>
                    string.Equals(item.Name, pivot.SourceSheet, StringComparison.OrdinalIgnoreCase));
                List<PivotXml.CacheField> fields = FindPivotTablePartRef(pivot).FirstPartOfKind(ExcelPartKind.PivotCacheDefinition)
                    .ReadPivotXml<PivotXml.PivotCacheDefinition>()?
                    .CacheFields?.Elements<PivotXml.CacheField>().Where(field => field.DatabaseField != false).ToList() ?? new List<PivotXml.CacheField>();
                int fieldIndex = fields.FindIndex(field => string.Equals(field.Name, cacheField.Name, StringComparison.OrdinalIgnoreCase));
                if (sheet != null && fieldIndex >= 0 && c1 + fieldIndex <= c2) {
                    for (int row = r1 + 1; row <= r2; row++) {
                        if (sheet.TryGetCellValueSnapshot(row, c1 + fieldIndex, out ExcelNativeCellValueInfo? snapshot)
                            && snapshot!.DateTimeValue.HasValue) values.Add(snapshot.DateTimeValue.Value);
                    }
                }
            }
            if (values.Count == 0) throw new InvalidOperationException("Timeline source contains no date values.");
            return (values.Min().Date, values.Max().Date);
        }

        private void EnsureWorkbookSlicerReference(ExcelPartRef part) =>
            EnsureWorkbookPartReference(part, ExcelExtensionUris.WorkbookSlicerCaches, Excel2010PivotInteractionNamespace, "slicerCaches", "slicerCache", "x14");

        private void EnsureWorkbookTimelineReference(ExcelPartRef part) =>
            EnsureWorkbookPartReference(part, ExcelExtensionUris.WorkbookTimelineCaches, Excel2013PivotInteractionNamespace, "timelineCacheRefs", "timelineCacheRef", "x15");

        private void EnsureWorkbookPartReference(ExcelPartRef part, string extensionUri, string namespaceUri, string listName,
            string referenceName, string prefix, string? referenceNamespaceUri = null, string? referencePrefix = null) {
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            OfficeXmlNode workbook = workbookPart.Root;
            if (!workbook.Is(OfficeXmlNamespaces.SpreadsheetML, "workbook")) throw new InvalidDataException("Workbook root is missing.");
            OfficeXmlNode references = GetOrAppendExtensionChild(workbook, extensionUri, namespaceUri, listName, prefix);
            AppendRelationshipReferenceIfMissing(references, referenceNamespaceUri ?? namespaceUri, referenceName, referencePrefix ?? prefix,
                RequireRelationshipId(workbookPart, part));
            workbookPart.SaveRoot();
        }

        private static void EnsureWorksheetSlicerReference(ExcelPartRef worksheetPart, ExcelPartRef part) =>
            EnsureWorksheetPartReference(worksheetPart, part, ExcelExtensionUris.WorksheetSlicers, Excel2010PivotInteractionNamespace, "slicerList", "slicer", "x14");

        private static void EnsureWorksheetTimelineReference(ExcelPartRef worksheetPart, ExcelPartRef part) =>
            EnsureWorksheetPartReference(worksheetPart, part, ExcelExtensionUris.WorksheetTimelines, Excel2013PivotInteractionNamespace, "timelineRefs", "timelineRef", "x15");

        private static void EnsureWorksheetPartReference(ExcelPartRef worksheetPart, ExcelPartRef part, string extensionUri,
            string namespaceUri, string listName, string referenceName, string prefix, string? referenceNamespaceUri = null,
            string? referencePrefix = null) {
            OfficeXmlNode worksheet = worksheetPart.Root;
            if (!worksheet.Is(OfficeXmlNamespaces.SpreadsheetML, "worksheet")) throw new InvalidDataException("Worksheet root is missing.");
            OfficeXmlNode references = GetOrAppendExtensionChild(worksheet, extensionUri, namespaceUri, listName, prefix);
            AppendRelationshipReferenceIfMissing(references, referenceNamespaceUri ?? namespaceUri, referenceName, referencePrefix ?? prefix,
                RequireRelationshipId(worksheetPart, part));
        }

        /// <summary>The list element inside the <c>extLst/ext</c> with this uri, each level appended when it is missing.</summary>
        private static OfficeXmlNode GetOrAppendExtensionChild(OfficeXmlNode root, string extensionUri, string namespaceUri,
            string listName, string prefix) {
            OfficeXmlNode extensionList = root.Child(OfficeXmlNamespaces.SpreadsheetML, "extLst");
            if (extensionList.IsNone) extensionList = root.Append(root.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "extLst"));
            OfficeXmlNode extension = FindPivotInteractionExtension(extensionList, extensionUri);
            if (extension.IsNone) {
                extension = extensionList.Append(extensionList.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "ext"));
            }
            extension.SetAttribute("uri", extensionUri);
            OfficeXmlNode list = extension.Child(namespaceUri, listName);
            return list.IsNone ? extension.Append(extension.CreateElement(namespaceUri, listName, prefix)) : list;
        }

        private static OfficeXmlNode FindPivotInteractionExtension(OfficeXmlNode extensionList, string extensionUri) {
            foreach (OfficeXmlNode extension in extensionList.Children(OfficeXmlNamespaces.SpreadsheetML, "ext")) {
                if (string.Equals(extension.Attribute("uri"), extensionUri, StringComparison.OrdinalIgnoreCase)) return extension;
            }
            return default;
        }

        private static OfficeXmlNode FindRelationshipReference(OfficeXmlNode list, string namespaceUri, string referenceName, string id) {
            for (OfficeXmlNode item = list.FirstChild; !item.IsNone; item = item.NextSibling) {
                if (item.Is(namespaceUri, referenceName)
                    && string.Equals(item.Attribute(OfficeXmlNamespaces.Relationships, "id"), id, StringComparison.Ordinal)) return item;
            }
            return default;
        }

        private static void AppendRelationshipReferenceIfMissing(OfficeXmlNode list, string namespaceUri, string referenceName,
            string prefix, string id) {
            if (FindRelationshipReference(list, namespaceUri, referenceName, id).Exists) return;
            OfficeXmlNode reference = list.Append(list.CreateElement(namespaceUri, referenceName, prefix));
            reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
        }

        private static string RequireRelationshipId(ExcelPartRef parent, ExcelPartRef child) =>
            parent.GetIdOfPart(child) ?? throw new ArgumentOutOfRangeException(nameof(child), "The part is not related to its parent part.");

        private ExcelPartRef RequirePivotTablePart(ExcelPivotTableInfo pivot) {
            ExcelPartRef part = FindPivotTablePartRef(pivot);
            return part.Exists ? part : throw new InvalidOperationException($"Pivot table '{pivot.Name}' has no package part.");
        }

        /// <summary>
        /// Lists the values of the filtered field in the pivot table and its cache, and returns the id by which slicer and
        /// timeline caches refer to the pivot cache.
        /// </summary>
        private uint PreparePivotInteractionField(ExcelPivotTableInfo pivot, ExcelPartRef pivotPart, string sourceField) {
            ExcelPartRef cachePart = pivotPart.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition);
            GetPivotSourceCacheField(pivotPart, sourceField, out int fieldIndex);
            ExcelSheet? source = GetPivotInteractionSheetsForCurrentLock().FirstOrDefault(item =>
                string.Equals(item.Name, pivot.SourceSheet, StringComparison.OrdinalIgnoreCase));
            ExcelSheet.ListPivotFieldItems(source, pivot.SourceRange, pivotPart, cachePart, fieldIndex);

            PivotXml.PivotCacheDefinition definition = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()
                ?? throw new InvalidOperationException("Pivot cache definition is missing.");
            PivotXml.PivotCacheDefinitionExtensionList list = definition.PivotCacheDefinitionExtensionList
                ?? definition.AppendChild(new PivotXml.PivotCacheDefinitionExtensionList());
            list.Elements<PivotXml.PivotCacheDefinitionExtension>().FirstOrDefault(IsMisplacedTimelineMarker)?.Remove();
            PivotXml.PivotCacheDefinitionExtension extension = list.Elements<PivotXml.PivotCacheDefinitionExtension>()
                .FirstOrDefault(IsPivotCacheIdExtension)
                ?? list.AppendChild(new PivotXml.PivotCacheDefinitionExtension());
            extension.Uri = ExcelExtensionUris.PivotCacheId;
            PivotXml.PivotCacheDefinition2010 marker = extension.GetFirstChild<PivotXml.PivotCacheDefinition2010>()
                ?? extension.AppendChild(new PivotXml.PivotCacheDefinition2010());
            if (marker.PivotCacheId is not > 0U) {
                var used = new HashSet<uint>(ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.PivotCacheDefinition)
                    .SelectMany(part => ReadIfReadable<PivotXml.PivotCacheDefinition>(part)?.PivotCacheDefinitionExtensionList?
                        .Elements<PivotXml.PivotCacheDefinitionExtension>() ?? Enumerable.Empty<PivotXml.PivotCacheDefinitionExtension>())
                    .Select(item => item.GetFirstChild<PivotXml.PivotCacheDefinition2010>()?.PivotCacheId ?? 0U));
                uint id = Math.Max(1U, pivot.CacheId);
                while (used.Contains(id)) id++;
                marker.PivotCacheId = id;
            }
            definition.Save();
            return marker.PivotCacheId!.Value;
        }

        private static bool IsPivotCacheIdExtension(PivotXml.PivotCacheDefinitionExtension extension) =>
            string.Equals(extension.Uri, ExcelExtensionUris.PivotCacheId, StringComparison.OrdinalIgnoreCase);

        // Timelines came with Excel 2013.
        private const uint PivotTimelineMinimumVersion = 5U;

        // OfficeIMO 4.1 and earlier wrote a timeline marker under a uri Excel reserves for slicer caches.
        private const string MisplacedTimelineMarkerUri = "{03082B11-2C62-411C-B77F-237D8FCFBE4C}";

        private static bool IsMisplacedTimelineMarker(PivotXml.PivotCacheDefinitionExtension extension) =>
            string.Equals(extension.Uri, MisplacedTimelineMarkerUri, StringComparison.OrdinalIgnoreCase);

    }
}
