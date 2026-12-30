using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Rewrites the pivots with slicers or timelines that OfficeIMO 4.0 and 4.1 wrote, which Excel refuses to open. The
        /// misspelled id or the timeline marker in the pivot cache shows that they come from those versions; other pivots
        /// stay as they are.
        /// </summary>
        private void RepairEarlierPivots() {
            if (!_extensionIdsUnchecked) return;
            if (IsPackageDeferred) {
                bool found = false;
                TryEditOwnedPackage((package, _) => {
                    found = HasEarlierPivots(package);
                    return false;
                });
                if (!found) return;
            }

            Locking.ExecuteWrite(EnsureLock(), () => {
                if (_packageValue is { } open ? !HasEarlierPivots(open.Opc) : !IsPackageDeferred) return;
                var caches = new Dictionary<ExcelPartRef, PivotXml.PivotCacheDefinition>();
                foreach (ExcelPartRef part in AllWorkbookPartsOfKind(ExcelPartKind.PivotCacheDefinition)) {
                    if (ReadIfReadable<PivotXml.PivotCacheDefinition>(part) is { } cache && IsEarlierPivotCache(cache)) {
                        RepairEarlierPivotCache(part, cache);
                        caches[part] = cache;
                    }
                }
                if (caches.Count == 0) return;

                using (Locking.EnterNoLockScope()) {
                    foreach ((ExcelPartRef pivotPart, ExcelPivotTableInfo pivot) in ExcelSheet.ReadPivotTablesOf(this, Sheets, caches.Keys)) {
                        if (IsEmptyPivotOverWorkbookData(pivot)) {
                            caches[pivotPart.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition)].RefreshOnLoad = true;
                        }
                        ExcelSheet.RepairEarlierPivotTable(pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()!);
                        RepairEarlierSlicers(pivot, pivotPart);
                        RepairEarlierTimelines(pivot, pivotPart);
                        pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()!.Save();
                    }
                }

                foreach (PivotXml.PivotCacheDefinition cache in caches.Values) {
                    PivotXml.PivotCacheDefinitionExtensionList? list = cache.PivotCacheDefinitionExtensionList;
                    foreach (PivotXml.PivotCacheDefinitionExtension extension in
                        list?.Elements<PivotXml.PivotCacheDefinitionExtension>().ToArray() ?? Array.Empty<PivotXml.PivotCacheDefinitionExtension>()) {
                        if (IsMisplacedTimelineMarker(extension)) extension.Remove();
                        if (!IsPivotCacheIdExtension(extension)) continue;
                        extension.Uri = ExcelExtensionUris.PivotCacheId;
                        // Set for a cache that serves slicers only; Excel then drops the slicers of a worksheet pivot.
                        if (extension.GetFirstChild<PivotXml.PivotCacheDefinition2010>() is { } marker) marker.SlicerData = null;
                    }
                    if (list != null && !list.ChildElements.Any()) list.Remove();
                    cache.Save();
                }
                ExcelPartRef.Workbook(this).SaveRoot();
                MarkPackageDirty();
            });
        }

        /// <summary>
        /// Whether Excel would show this pivot empty until someone refreshes it, and can refresh it. Stored results always
        /// include the captions in the first rows.
        /// </summary>
        private bool IsEmptyPivotOverWorkbookData(ExcelPivotTableInfo pivot) {
            ExcelSheet? Sheet(string? name) => Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));
            if (Sheet(pivot.SourceSheet) == null || !ExcelA1.TryParseRange(pivot.SourceRange ?? string.Empty, out _, out _, out _, out _)
                || Sheet(pivot.SheetName) is not { } sheet
                || !ExcelA1.TryParseRange(pivot.Location ?? string.Empty, out int top, out int left, out int bottom, out int right)) return false;
            for (int row = top; row <= Math.Min(bottom, top + 1); row++) {
                for (int column = left; column <= right; column++) {
                    if (sheet.TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? cell)
                        && cell!.Text.Length > 0) return false;
                }
            }
            return true;
        }

        private static bool HasEarlierPivots(OfficeOpcEditablePackage package) {
            string pivotCaches = ExcelPackagePartTypes.Get(ExcelPartKind.PivotCacheDefinition).ContentType!;
            foreach (string name in package.PartNames.ToList()) {
                if (!string.Equals(package.GetContentType(name), pivotCaches, StringComparison.OrdinalIgnoreCase)) continue;
                try {
                    if (!NamesEarlierPivotCacheId(package, name)) continue;
                    OfficeXmlTree tree = package.GetXml(name);
                    foreach (OfficeXmlNode extension in new OfficeXmlNode(tree, tree.Root)
                        .Child(OfficeXmlNamespaces.SpreadsheetML, "extLst").Children(OfficeXmlNamespaces.SpreadsheetML, "ext")) {
                        if (IsEarlierPivotCacheId(extension.Attribute("uri"))) return true;
                    }
                } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                    // A part that cannot be read is saved as it is, or reported when the save needs it.
                }
            }
            return false;
        }

        // Looks at the stored text first, because a cache can be large and hardly any workbook needs the repair.
        private static bool NamesEarlierPivotCacheId(OfficeOpcEditablePackage package, string name) {
            // Without their braces, which a file may hold as character references.
            byte[][] ids = new[] { ExcelExtensionUris.PivotCacheId.ToUpperInvariant(), MisplacedTimelineMarkerUri }
                .Select(id => Encoding.ASCII.GetBytes(id.Trim('{', '}'))).ToArray();
            int kept = 0, longest = ids.Max(id => id.Length);
            var buffer = new byte[64 * 1024];
            using Stream part = package.OpenPartContentStream(name, CancellationToken.None);
            for (int read; (read = part.Read(buffer, kept, buffer.Length - kept)) > 0;) {
                int length = kept + read;
                // Text with two bytes for each character is read in full.
                if (length > 1 && (buffer[0] == 0 || buffer[1] == 0 || buffer[0] >= 0xfe)) return true;
                if (ids.Any(id => new ReadOnlySpan<byte>(buffer, 0, length).IndexOf(id) >= 0)) return true;
                // The end may hold the first part of an id.
                kept = Math.Min(length, longest - 1);
                Buffer.BlockCopy(buffer, length - kept, buffer, 0, kept);
            }
            return false;
        }

        // A broken part that the repair does not need must not stop the save.
        private static T? ReadIfReadable<T>(ExcelPartRef part) where T : PivotXml.Element, new() {
            try {
                return part.ReadPivotXml<T>();
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException) {
                return null;
            }
        }

        private static bool IsEarlierPivotCache(PivotXml.PivotCacheDefinition cache) =>
            cache.PivotCacheDefinitionExtensionList?.Elements<PivotXml.PivotCacheDefinitionExtension>()
                .Any(extension => IsEarlierPivotCacheId(extension.Uri)) == true;

        private static bool IsEarlierPivotCacheId(string? uri) =>
            uri == ExcelExtensionUris.PivotCacheId.ToUpperInvariant() || uri == MisplacedTimelineMarkerUri;

        private static void RepairEarlierPivotCache(ExcelPartRef part, PivotXml.PivotCacheDefinition cache) {
            cache.CreatedVersion ??= ExcelSheet.PivotAuthoringVersion;
            cache.RefreshedVersion ??= ExcelSheet.PivotAuthoringVersion;
            cache.MinRefreshableVersion ??= ExcelSheet.PivotMinimumRefreshableVersion;
            PivotXml.CacheField[] fields = cache.CacheFields?.Elements<PivotXml.CacheField>().ToArray() ?? Array.Empty<PivotXml.CacheField>();

            // Date groups share the source field as their base; only the source field names its outermost group.
            foreach (PivotXml.CacheField field in fields) {
                if (field.DatabaseField != false || field.FieldGroup is not { } group) continue;
                group.ParentId = null;
                field.SharedItems = null;
            }

            PivotXml.PivotCacheRecords? records = part.FirstPartOfKind(ExcelPartKind.PivotCacheRecords).ReadPivotXml<PivotXml.PivotCacheRecords>();
            ExcelSheet.DescribeEarlierPivotFields(fields, records);

            // Records hold the source columns only.
            int sourceFields = fields.Count(field => field.DatabaseField != false);
            if (records == null || sourceFields == fields.Length) return;
            foreach (PivotXml.PivotCacheRecord record in records.Elements<PivotXml.PivotCacheRecord>()) {
                foreach (PivotXml.Element item in record.ChildElements.Skip(sourceFields).ToArray()) item.Remove();
            }
            records.Save();
        }

        private void RepairEarlierSlicers(ExcelPivotTableInfo pivot, ExcelPartRef pivotPart) {
            foreach (ExcelPartRef part in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache).ToList()) {
                if (ReadIfReadable<PivotXml.SlicerCacheDefinition>(part) is not { } slicer
                    || slicer.SlicerCachePivotTables?.Elements<PivotXml.SlicerCachePivotTable>()
                        .Any(target => TargetsPivot(target.Name, target.TabId, pivot)) != true
                    || PrepareEarlierInteractionField(pivot, pivotPart, slicer.SourceName) is not uint pivotCacheId) continue;
                AddInteractionCacheName(slicer.Name);
                if (slicer.GetFirstChild<PivotXml.SlicerCacheData>()?.GetFirstChild<PivotXml.TabularSlicerCache>() is not { } tabular) continue;
                tabular.PivotCacheId = pivotCacheId;
                if (tabular.GetFirstChild<PivotXml.TabularSlicerCacheItems>() is { } items && !items.ChildElements.Any()) {
                    SelectSlicerItems(items, ExcelSheet.PivotFieldItemCount(GetPivotSourceCacheField(pivotPart, slicer.SourceName!, out _)));
                }
                slicer.Save();
            }
        }

        private void RepairEarlierTimelines(ExcelPivotTableInfo pivot, ExcelPartRef pivotPart) {
            foreach (ExcelPartRef part in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.TimelineCache).ToList()) {
                if (ReadIfReadable<PivotXml.TimelineCacheDefinition>(part) is not { } timeline
                    || timeline.TimelineCachePivotTables?.Elements<PivotXml.TimelineCachePivotTable>()
                        .Any(target => TargetsPivot(target.Name, target.TabId, pivot)) != true
                    || PrepareEarlierInteractionField(pivot, pivotPart, timeline.SourceName) is not uint pivotCacheId) continue;
                AddInteractionCacheName(timeline.Name);
                pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()!.MinRefreshableVersion = PivotTimelineMinimumVersion;
                if (timeline.GetFirstChild<PivotXml.TimelineState>() is { } state) {
                    PivotXml.SelectionTimelineRange? selection = state.GetFirstChild<PivotXml.SelectionTimelineRange>();
                    PivotXml.BoundsTimelineRange? bounds = state.GetFirstChild<PivotXml.BoundsTimelineRange>();
                    if (state.LastRefreshVersion == 0U && bounds is { StartDate: { } start, EndDate: { } end }
                        && selection?.StartDate == start && selection.EndDate == end) {
                        // Those versions selected all dates, as a filter the pivot table did not have.
                        timeline.InsertBefore(CreateUnfilteredTimelineState(start, end, pivotCacheId), state);
                        state.Remove();
                    } else {
                        state.PivotCacheId = pivotCacheId;
                    }
                }
                timeline.Save();
            }
        }

        private bool TargetsPivot(string? name, uint? sheetId, ExcelPivotTableInfo pivot) =>
            string.Equals(name, pivot.Name, StringComparison.OrdinalIgnoreCase) && sheetId == ResolvePivotInteractionSheetId(pivot);

        private uint? PrepareEarlierInteractionField(ExcelPivotTableInfo pivot, ExcelPartRef pivotPart, string? sourceField) =>
            pivotPart.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition).ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheFields?
                .Elements<PivotXml.CacheField>().Any(field => string.Equals(field.Name, sourceField, StringComparison.OrdinalIgnoreCase)) == true
                ? PreparePivotInteractionField(pivot, pivotPart, sourceField!) : null;

        private void AddInteractionCacheName(string? name) {
            OfficeXmlNode names = GetOrCreateDefinedNameList(ExcelPartRef.Workbook(this).Root);
            if (string.IsNullOrEmpty(name) || names.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName").ToList()
                .Any(item => string.Equals(item.Attribute("name"), name, StringComparison.OrdinalIgnoreCase))) return;
            AppendDefinedName(names, name!, SlicerCacheNameExpression, sheetIndex: null);
            InvalidateDefinedNameInputs();
        }
    }
}
