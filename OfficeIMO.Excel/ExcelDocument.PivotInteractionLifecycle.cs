using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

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

            foreach (SlicerCachePart part in WorkbookPartRoot.SlicerCacheParts.ToList()) {
                PivotXml.SlicerCachePivotTables? targets = part.ReadSlicerCacheDefinitionXml()?.SlicerCachePivotTables;
                PivotXml.SlicerCachePivotTable[] removedTargets = targets?.Elements<PivotXml.SlicerCachePivotTable>()
                    .Where(item => removedPivotNames.Contains(item.Name ?? string.Empty)).ToArray()
                    ?? Array.Empty<PivotXml.SlicerCachePivotTable>();
                if (removedTargets.Length == 0) continue;
                string cacheName = part.ReadSlicerCacheDefinitionXml()?.Name ?? string.Empty;
                if (targets!.Elements<PivotXml.SlicerCachePivotTable>().Count() == removedTargets.Length) {
                    emptyCaches.Add((ExcelPivotInteractionCacheKind.Slicer, cacheName));
                    foreach (ExcelPivotInteractionInfo interaction in interactions.Where(item =>
                        item.Kind == ExcelPivotInteractionCacheKind.Slicer
                        && string.Equals(item.CacheName, cacheName, StringComparison.OrdinalIgnoreCase))) {
                        interactionNamesToRemove.Add(interaction.Name);
                    }
                } else {
                    foreach (PivotXml.SlicerCachePivotTable target in removedTargets) target.Remove();
                    part.ReadSlicerCacheDefinitionXml()!.Save();
                }
            }

            foreach (TimeLineCachePart part in WorkbookPartRoot.TimeLineCacheParts.ToList()) {
                PivotXml.TimelineCachePivotTables? targets = part.ReadTimelineCacheDefinitionXml()?.TimelineCachePivotTables;
                PivotXml.TimelineCachePivotTable[] removedTargets = targets?.Elements<PivotXml.TimelineCachePivotTable>()
                    .Where(item => removedPivotNames.Contains(item.Name ?? string.Empty)).ToArray()
                    ?? Array.Empty<PivotXml.TimelineCachePivotTable>();
                if (removedTargets.Length == 0) continue;
                string cacheName = part.ReadTimelineCacheDefinitionXml()?.Name ?? string.Empty;
                if (targets!.Elements<PivotXml.TimelineCachePivotTable>().Count() == removedTargets.Length) {
                    emptyCaches.Add((ExcelPivotInteractionCacheKind.Timeline, cacheName));
                    foreach (ExcelPivotInteractionInfo interaction in interactions.Where(item =>
                        item.Kind == ExcelPivotInteractionCacheKind.Timeline
                        && string.Equals(item.CacheName, cacheName, StringComparison.OrdinalIgnoreCase))) {
                        interactionNamesToRemove.Add(interaction.Name);
                    }
                } else {
                    foreach (PivotXml.TimelineCachePivotTable target in removedTargets) target.Remove();
                    part.ReadTimelineCacheDefinitionXml()!.Save();
                }
            }

            foreach (string interactionName in interactionNamesToRemove) RemovePivotInteraction(interactionName);
            foreach ((ExcelPivotInteractionCacheKind kind, string cacheName) in emptyCaches) {
                bool exists = kind == ExcelPivotInteractionCacheKind.Slicer
                    ? WorkbookPartRoot.SlicerCacheParts.Any(part =>
                        string.Equals(part.ReadSlicerCacheDefinitionXml()?.Name, cacheName, StringComparison.OrdinalIgnoreCase))
                    : WorkbookPartRoot.TimeLineCacheParts.Any(part =>
                        string.Equals(part.ReadTimelineCacheDefinitionXml()?.Name, cacheName, StringComparison.OrdinalIgnoreCase));
                if (exists) RemoveNativeInteractionCache(kind, cacheName);
            }
        }

        private static void CleanupSlicerViewPart(WorksheetPart worksheetPart, SlicersPart part) {
            if (part.ReadSlicersXml()?.Elements<PivotXml.Slicer>().Any() == true) {
                part.ReadSlicersXml()!.Save();
                return;
            }
            string id = worksheetPart.GetIdOfPart(part);
            RemoveWorksheetPartReference<X14.SlicerList, X14.SlicerRef>(
                worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet root is missing."),
                SlicerListExtensionUri,
                id);
            worksheetPart.DeletePart(part);
        }

        private static void CleanupTimelineViewPart(WorksheetPart worksheetPart, TimeLinePart part) {
            if (part.ReadTimelinesXml()?.Elements<PivotXml.Timeline>().Any() == true) {
                part.ReadTimelinesXml()!.Save();
                return;
            }
            string id = worksheetPart.GetIdOfPart(part);
            RemoveWorksheetPartReference<X15.TimelineReferences, X15.TimelineReference>(
                worksheetPart.Worksheet ?? throw new InvalidDataException("Worksheet root is missing."),
                TimelineListExtensionUri,
                id);
            worksheetPart.DeletePart(part);
        }

        private static void RemoveWorksheetPartReference<TList, TReference>(Worksheet worksheet, string uri, string relationshipId)
            where TList : OpenXmlCompositeElement
            where TReference : OpenXmlElement {
            WorksheetExtensionList? extensionList = worksheet.GetFirstChild<WorksheetExtensionList>();
            WorksheetExtension? extension = extensionList?.Elements<WorksheetExtension>()
                .FirstOrDefault(item => item.Uri?.Value == uri);
            TList? list = extension?.GetFirstChild<TList>();
            TReference? reference = list?.Elements<TReference>().FirstOrDefault(item =>
                item.GetAttribute("id", OfficeDocumentRelationshipsNamespace).Value == relationshipId);
            reference?.Remove();
            if (list != null && !list.ChildElements.Any()) list.Remove();
            if (extension != null && !extension.ChildElements.Any()) extension.Remove();
            if (extensionList != null && !extensionList.ChildElements.Any()) extensionList.Remove();
        }

        private void RemoveNativeInteractionCache(ExcelPivotInteractionCacheKind kind, string cacheName) {
            string[] pivotNames;
            if (kind == ExcelPivotInteractionCacheKind.Slicer) {
                SlicerCachePart? part = WorkbookPartRoot.SlicerCacheParts.FirstOrDefault(candidate =>
                    string.Equals(candidate.ReadSlicerCacheDefinitionXml()?.Name, cacheName, StringComparison.OrdinalIgnoreCase));
                if (part == null) return;
                pivotNames = part.ReadSlicerCacheDefinitionXml()?.SlicerCachePivotTables?
                    .Elements<PivotXml.SlicerCachePivotTable>()
                    .Select(item => item.Name ?? string.Empty)
                    .Where(name => name.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToArray() ?? Array.Empty<string>();
                string id = WorkbookPartRoot.GetIdOfPart(part);
                RemoveWorkbookPartReference<X14.SlicerCaches, X14.SlicerCache>(SlicerCachesExtensionUri, id);
                WorkbookPartRoot.DeletePart(part);
            } else {
                TimeLineCachePart? part = WorkbookPartRoot.TimeLineCacheParts.FirstOrDefault(candidate =>
                    string.Equals(candidate.ReadTimelineCacheDefinitionXml()?.Name, cacheName, StringComparison.OrdinalIgnoreCase));
                if (part == null) return;
                pivotNames = part.ReadTimelineCacheDefinitionXml()?.TimelineCachePivotTables?
                    .Elements<PivotXml.TimelineCachePivotTable>()
                    .Select(item => item.Name ?? string.Empty)
                    .Where(name => name.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToArray() ?? Array.Empty<string>();
                string id = WorkbookPartRoot.GetIdOfPart(part);
                RemoveWorkbookPartReference<X15.TimelineCacheReferences, X15.TimelineCacheReference>(TimelineCachesExtensionUri, id);
                WorkbookPartRoot.DeletePart(part);
            }
            uint[] pivotCacheIds = GetPivotTables()
                .Where(pivot => pivotNames.Contains(pivot.Name, StringComparer.OrdinalIgnoreCase))
                .Select(pivot => pivot.CacheId)
                .Distinct()
                .ToArray();
            foreach (uint pivotCacheId in pivotCacheIds) CleanupPivotInteractionExtension(pivotCacheId, kind);
            (WorkbookPartRoot.Workbook ?? throw new InvalidDataException("Workbook root is missing.")).Save();
        }

        private void CleanupPivotInteractionExtension(uint pivotCacheId, ExcelPivotInteractionCacheKind kind) {
            bool stillUsed = kind == ExcelPivotInteractionCacheKind.Slicer
                ? WorkbookPartRoot.SlicerCacheParts.Any(part => part.ReadSlicerCacheDefinitionXml()?.SlicerCachePivotTables?
                    .Elements<PivotXml.SlicerCachePivotTable>().Any(item =>
                        PivotInteractionTargetUsesCache(item.Name, pivotCacheId)) == true)
                : WorkbookPartRoot.TimeLineCacheParts.Any(part => part.ReadTimelineCacheDefinitionXml()?.TimelineCachePivotTables?
                    .Elements<PivotXml.TimelineCachePivotTable>().Any(item =>
                        PivotInteractionTargetUsesCache(item.Name, pivotCacheId)) == true);
            if (stillUsed) return;
            ExcelPivotTableInfo? pivot = GetPivotTables().FirstOrDefault(item =>
                item.CacheId == pivotCacheId);
            PivotXml.PivotCacheDefinition? definition = pivot == null
                ? null
                : FindPivotTablePart(pivot)?.PivotTableCacheDefinitionPart?.ReadPivotCacheDefinitionXml();
            PivotXml.PivotCacheDefinitionExtensionList? list = definition?.PivotCacheDefinitionExtensionList;
            string uri = kind == ExcelPivotInteractionCacheKind.Slicer
                ? PivotSlicerExtensionUri
                : PivotTimelineExtensionUri;
            list?.Elements<PivotXml.PivotCacheDefinitionExtension>()
                .FirstOrDefault(item => item.Uri == uri)?
                .Remove();
            if (list != null && !list.ChildElements.Any()) list.Remove();
            definition?.Save();
        }

        private void RemoveWorkbookPartReference<TList, TReference>(string uri, string relationshipId)
            where TList : OpenXmlCompositeElement
            where TReference : OpenXmlElement {
            Workbook workbook = WorkbookPartRoot.Workbook
                ?? throw new InvalidDataException("Workbook root is missing.");
            WorkbookExtensionList? extensionList = workbook.GetFirstChild<WorkbookExtensionList>();
            WorkbookExtension? extension = extensionList?.Elements<WorkbookExtension>()
                .FirstOrDefault(item => item.Uri?.Value == uri);
            TList? list = extension?.GetFirstChild<TList>();
            TReference? reference = list?.Elements<TReference>().FirstOrDefault(item =>
                item.GetAttribute("id", OfficeDocumentRelationshipsNamespace).Value == relationshipId);
            reference?.Remove();
            if (list != null && !list.ChildElements.Any()) list.Remove();
            if (extension != null && !extension.ChildElements.Any()) extension.Remove();
            if (extensionList != null && !extensionList.ChildElements.Any()) extensionList.Remove();
        }
    }
}
