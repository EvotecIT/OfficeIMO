using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private void PreparePivotInteractionsForWorksheetRemoval(string worksheetName) {
            ExcelSheet? removedSheet = Sheets.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, worksheetName, StringComparison.OrdinalIgnoreCase));
            if (removedSheet == null) return;
            var removedPivotNames = new HashSet<string>(
                removedSheet.GetPivotTables().Select(pivot => pivot.Name),
                StringComparer.OrdinalIgnoreCase);
            ExcelPivotInteractionInfo[] interactions = GetPivotInteractions().ToArray();
            var interactionNamesToRemove = new HashSet<string>(
                interactions.Where(item => string.Equals(item.WorksheetName, removedSheet.Name, StringComparison.OrdinalIgnoreCase))
                    .Select(item => item.Name),
                StringComparer.OrdinalIgnoreCase);
            var emptyCaches = new List<(ExcelPivotInteractionCacheKind Kind, string Name)>();

            foreach (ExcelPartRef part in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache).ToList()) {
                PivotXml.SlicerCachePivotTables? targets = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.SlicerCachePivotTables;
                PivotXml.SlicerCachePivotTable[] removedTargets = targets?.Elements<PivotXml.SlicerCachePivotTable>()
                    .Where(item => removedPivotNames.Contains(item.Name ?? string.Empty)).ToArray()
                    ?? Array.Empty<PivotXml.SlicerCachePivotTable>();
                if (removedTargets.Length == 0) continue;
                string cacheName = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name ?? string.Empty;
                if (targets!.Elements<PivotXml.SlicerCachePivotTable>().Count() == removedTargets.Length) {
                    emptyCaches.Add((ExcelPivotInteractionCacheKind.Slicer, cacheName));
                    foreach (ExcelPivotInteractionInfo interaction in interactions.Where(item =>
                        item.Kind == ExcelPivotInteractionCacheKind.Slicer
                        && string.Equals(item.CacheName, cacheName, StringComparison.OrdinalIgnoreCase))) {
                        interactionNamesToRemove.Add(interaction.Name);
                    }
                } else {
                    foreach (PivotXml.SlicerCachePivotTable target in removedTargets) target.Remove();
                    part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()!.Save();
                }
            }

            var removedTableIds = new HashSet<uint>();
            foreach (ExcelPartRef tablePart in ExcelPartRef.Worksheet(removedSheet).PartsOfKind(ExcelPartKind.Table)) {
                if (tablePart.Root.UInt32Attribute("id") is uint tableId) removedTableIds.Add(tableId);
            }
            foreach (ExcelPartRef part in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache).ToList()) {
                PivotXml.SlicerCacheDefinition? definition = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>();
                if (ReadTableSlicerBinding(definition) is not { } binding || !removedTableIds.Contains(binding.TableId)) continue;
                string cacheName = definition!.Name ?? string.Empty;
                emptyCaches.Add((ExcelPivotInteractionCacheKind.Slicer, cacheName));
                foreach (ExcelPivotInteractionInfo interaction in interactions.Where(item =>
                    item.Kind == ExcelPivotInteractionCacheKind.Slicer
                    && string.Equals(item.CacheName, cacheName, StringComparison.OrdinalIgnoreCase))) {
                    interactionNamesToRemove.Add(interaction.Name);
                }
            }

            foreach (ExcelPartRef part in ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.TimelineCache).ToList()) {
                PivotXml.TimelineCachePivotTables? targets = part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.TimelineCachePivotTables;
                PivotXml.TimelineCachePivotTable[] removedTargets = targets?.Elements<PivotXml.TimelineCachePivotTable>()
                    .Where(item => removedPivotNames.Contains(item.Name ?? string.Empty)).ToArray()
                    ?? Array.Empty<PivotXml.TimelineCachePivotTable>();
                if (removedTargets.Length == 0) continue;
                string cacheName = part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.Name ?? string.Empty;
                if (targets!.Elements<PivotXml.TimelineCachePivotTable>().Count() == removedTargets.Length) {
                    emptyCaches.Add((ExcelPivotInteractionCacheKind.Timeline, cacheName));
                    foreach (ExcelPivotInteractionInfo interaction in interactions.Where(item =>
                        item.Kind == ExcelPivotInteractionCacheKind.Timeline
                        && string.Equals(item.CacheName, cacheName, StringComparison.OrdinalIgnoreCase))) {
                        interactionNamesToRemove.Add(interaction.Name);
                    }
                } else {
                    foreach (PivotXml.TimelineCachePivotTable target in removedTargets) target.Remove();
                    part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()!.Save();
                }
            }

            foreach (string interactionName in interactionNamesToRemove) RemovePivotInteraction(interactionName);
            foreach ((ExcelPivotInteractionCacheKind kind, string cacheName) in emptyCaches) {
                bool exists = kind == ExcelPivotInteractionCacheKind.Slicer
                    ? ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.SlicerCache).Any(part =>
                        string.Equals(part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name, cacheName, StringComparison.OrdinalIgnoreCase))
                    : ExcelPartRef.Workbook(this).PartsOfKind(ExcelPartKind.TimelineCache).Any(part =>
                        string.Equals(part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.Name, cacheName, StringComparison.OrdinalIgnoreCase));
                if (exists) RemoveNativeInteractionCache(kind, cacheName);
            }
        }

        private static void CleanupSlicerViewPart(ExcelPartRef worksheetPart, ExcelPartRef part) {
            if (part.ReadPivotXml<PivotXml.Slicers>()?.Elements<PivotXml.Slicer>().Any() == true) {
                part.ReadPivotXml<PivotXml.Slicers>()!.Save();
                return;
            }
            string id = RequireRelationshipId(worksheetPart, part);
            OfficeXmlNode worksheet = RequireWorksheetRoot(worksheetPart);
            RemovePartReference(worksheet, ExcelExtensionUris.WorksheetSlicers, Excel2010PivotInteractionNamespace, "slicerList", "slicer", id);
            RemovePartReference(worksheet, ExcelExtensionUris.WorksheetTableSlicers, Excel2010PivotInteractionNamespace, "slicerList", "slicer", id);
            worksheetPart.DeletePart(part);
        }

        private static void CleanupTimelineViewPart(ExcelPartRef worksheetPart, ExcelPartRef part) {
            if (part.ReadPivotXml<PivotXml.Timelines>()?.Elements<PivotXml.Timeline>().Any() == true) {
                part.ReadPivotXml<PivotXml.Timelines>()!.Save();
                return;
            }
            string id = RequireRelationshipId(worksheetPart, part);
            RemovePartReference(
                RequireWorksheetRoot(worksheetPart),
                ExcelExtensionUris.WorksheetTimelines,
                Excel2013PivotInteractionNamespace,
                "timelineRefs",
                "timelineRef",
                id);
            worksheetPart.DeletePart(part);
        }

        private static OfficeXmlNode RequireWorksheetRoot(ExcelPartRef worksheetPart) {
            OfficeXmlNode worksheet = worksheetPart.Root;
            return worksheet.Is(OfficeXmlNamespaces.SpreadsheetML, "worksheet")
                ? worksheet
                : throw new InvalidDataException("Worksheet root is missing.");
        }

        /// <summary>
        /// Removes the relationship reference from the list inside the <c>extLst/ext</c> with this uri, then removes the
        /// list, the extension and the extension list when they are left empty.
        /// </summary>
        private static void RemovePartReference(OfficeXmlNode root, string uri, string namespaceUri, string listName,
            string referenceName, string relationshipId, string? referenceNamespaceUri = null) {
            OfficeXmlNode extensionList = root.Child(OfficeXmlNamespaces.SpreadsheetML, "extLst");
            OfficeXmlNode extension = extensionList.IsNone ? default : FindPivotInteractionExtension(extensionList, uri);
            OfficeXmlNode list = extension.IsNone ? default : extension.Child(namespaceUri, listName);
            OfficeXmlNode reference = list.IsNone ? default
                : FindRelationshipReference(list, referenceNamespaceUri ?? namespaceUri, referenceName, relationshipId);
            if (reference.Exists) reference.Remove();
            if (list.Exists && list.FirstChild.IsNone) list.Remove();
            if (extension.Exists && extension.FirstChild.IsNone) extension.Remove();
            if (extensionList.Exists && extensionList.FirstChild.IsNone) extensionList.Remove();
        }

        private void RemoveNativeInteractionCache(ExcelPivotInteractionCacheKind kind, string cacheName) {
            string[] pivotNames;
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            if (kind == ExcelPivotInteractionCacheKind.Slicer) {
                ExcelPartRef part = workbookPart.PartsOfKind(ExcelPartKind.SlicerCache).FirstOrDefault(candidate =>
                    string.Equals(candidate.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.Name, cacheName, StringComparison.OrdinalIgnoreCase));
                if (part.IsNone) return;
                pivotNames = part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.SlicerCachePivotTables?
                    .Elements<PivotXml.SlicerCachePivotTable>()
                    .Select(item => item.Name ?? string.Empty)
                    .Where(name => name.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToArray() ?? Array.Empty<string>();
                string id = RequireRelationshipId(workbookPart, part);
                OfficeXmlNode workbook = RequireWorkbookRoot(workbookPart);
                RemovePartReference(workbook, ExcelExtensionUris.WorkbookSlicerCaches, Excel2010PivotInteractionNamespace,
                    "slicerCaches", "slicerCache", id);
                RemovePartReference(workbook, ExcelExtensionUris.WorkbookTableSlicerCaches, Excel2013PivotInteractionNamespace,
                    "slicerCaches", "slicerCache", id, Excel2010PivotInteractionNamespace);
                RemoveSlicerCacheName(workbook, cacheName);
                workbookPart.DeletePart(part);
            } else {
                ExcelPartRef part = workbookPart.PartsOfKind(ExcelPartKind.TimelineCache).FirstOrDefault(candidate =>
                    string.Equals(candidate.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.Name, cacheName, StringComparison.OrdinalIgnoreCase));
                if (part.IsNone) return;
                pivotNames = part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.TimelineCachePivotTables?
                    .Elements<PivotXml.TimelineCachePivotTable>()
                    .Select(item => item.Name ?? string.Empty)
                    .Where(name => name.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToArray() ?? Array.Empty<string>();
                string id = RequireRelationshipId(workbookPart, part);
                OfficeXmlNode workbook = RequireWorkbookRoot(workbookPart);
                RemovePartReference(workbook, ExcelExtensionUris.WorkbookTimelineCaches, Excel2013PivotInteractionNamespace,
                    "timelineCacheRefs", "timelineCacheRef", id);
                RemoveSlicerCacheName(workbook, cacheName);
                workbookPart.DeletePart(part);
            }
            uint[] pivotCacheIds = GetPivotTables()
                .Where(pivot => pivotNames.Contains(pivot.Name, StringComparer.OrdinalIgnoreCase))
                .Select(pivot => pivot.CacheId)
                .Distinct()
                .ToArray();
            foreach (uint pivotCacheId in pivotCacheIds) CleanupPivotInteractionExtension(pivotCacheId);
            ExcelPartRef workbookAfterCleanup = ExcelPartRef.Workbook(this);
            RequireWorkbookRoot(workbookAfterCleanup);
            workbookAfterCleanup.SaveRoot();
        }

        private static OfficeXmlNode RequireWorkbookRoot(ExcelPartRef workbookPart) {
            OfficeXmlNode workbook = workbookPart.Root;
            return workbook.Is(OfficeXmlNamespaces.SpreadsheetML, "workbook")
                ? workbook
                : throw new InvalidDataException("Workbook root is missing.");
        }

        private void CleanupPivotInteractionExtension(uint pivotCacheId) {
            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            // Slicers and timelines refer to the pivot cache through the same extension.
            bool stillUsed = workbookPart.PartsOfKind(ExcelPartKind.SlicerCache).Any(part => part.ReadPivotXml<PivotXml.SlicerCacheDefinition>()?.SlicerCachePivotTables?
                    .Elements<PivotXml.SlicerCachePivotTable>().Any(item =>
                        PivotInteractionTargetUsesCache(item.Name, pivotCacheId)) == true)
                || workbookPart.PartsOfKind(ExcelPartKind.TimelineCache).Any(part => part.ReadPivotXml<PivotXml.TimelineCacheDefinition>()?.TimelineCachePivotTables?
                    .Elements<PivotXml.TimelineCachePivotTable>().Any(item =>
                        PivotInteractionTargetUsesCache(item.Name, pivotCacheId)) == true);
            if (stillUsed) return;
            ExcelPivotTableInfo? pivot = GetPivotTables().FirstOrDefault(item =>
                item.CacheId == pivotCacheId);
            PivotXml.PivotCacheDefinition? definition = pivot == null
                ? null
                : FindPivotTablePartRef(pivot).FirstPartOfKind(ExcelPartKind.PivotCacheDefinition).ReadPivotXml<PivotXml.PivotCacheDefinition>();
            PivotXml.PivotCacheDefinitionExtensionList? list = definition?.PivotCacheDefinitionExtensionList;
            foreach (PivotXml.PivotCacheDefinitionExtension extension in list?.Elements<PivotXml.PivotCacheDefinitionExtension>()
                .Where(item => IsPivotCacheIdExtension(item) || IsMisplacedTimelineMarker(item)).ToArray()
                ?? Array.Empty<PivotXml.PivotCacheDefinitionExtension>()) extension.Remove();
            if (list != null && !list.ChildElements.Any()) list.Remove();
            definition?.Save();
        }
    }
}
