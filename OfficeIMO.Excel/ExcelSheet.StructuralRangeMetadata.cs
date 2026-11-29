using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string IgnoredErrors2010Extension = "{01252117-D84E-4E92-8308-4BE1C098FCBB}";

        private void RemapShiftedProtectedRanges(int firstAffectedRow, int rowDelta, int? lastDeletedRow) =>
            RemapShiftedMetadataReferenceGroup(
                WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "protectedRanges"),
                "protectedRange", extended: false, firstAffectedRow, rowDelta, lastDeletedRow);

        private void RemapShiftedIgnoredErrors(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            RemapShiftedMetadataReferenceGroup(
                WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "ignoredErrors"),
                "ignoredError", extended: false, firstAffectedRow, rowDelta, lastDeletedRow);
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(IgnoredErrors2010Extension, "ignoredErrors")) {
                RemapShiftedMetadataReferenceGroup(group, "ignoredError", extended: true, firstAffectedRow, rowDelta, lastDeletedRow);
            }
        }

        private static void RemapShiftedMetadataReferenceGroup(OfficeXmlNode group, string entryName, bool extended,
            int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            string namespaceUri = group.NamespaceUri;
            OfficeXmlNode entry = group.Child(namespaceUri, entryName);
            while (entry.Exists) {
                OfficeXmlNode next = entry.NextSibling;
                if (entry.Is(namespaceUri, entryName)) {
                    OfficeXmlNode target = extended ? entry.Child(ExcelFormulaNamespace, "sqref") : default;
                    string? references = extended ? target.InnerText : entry.Attribute("sqref");
                    if (references != null && TryRemapShiftedReferenceListRows(
                        references, firstAffectedRow, rowDelta, lastDeletedRow, out List<string> remapped)) {
                        if (remapped.Count == 0) entry.Remove();
                        else if (extended) target.SetInnerText(string.Join(" ", remapped));
                        else entry.SetAttribute("sqref", string.Join(" ", remapped));
                    }
                }
                entry = next;
            }

            if (group.Exists && group.FirstChild.IsNone) group.Remove();
        }

        private void RemapShiftedScenarios(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode scenarios = WorksheetMetadataRoot.Child(spreadsheet, "scenarios");
            if (scenarios.IsNone) return;

            if (scenarios.Attribute("sqref") is string references
                && TryRemapShiftedReferenceListRows(
                    references, firstAffectedRow, rowDelta, lastDeletedRow, out var remappedResults)) {
                if (remappedResults.Count == 0) {
                    scenarios.Remove();
                    return;
                }
                scenarios.SetAttribute("sqref", string.Join(" ", remappedResults));
            }

            List<OfficeXmlNode> originalScenarios = scenarios.Children(spreadsheet, "scenario").ToList();
            var removedScenarioIndices = new HashSet<int>();
            for (int index = 0; index < originalScenarios.Count; index++) {
                OfficeXmlNode scenario = originalScenarios[index];
                bool inputsChanged = false;
                foreach (OfficeXmlNode input in scenario.Children(spreadsheet, "inputCells").ToList()) {
                    inputsChanged |= RemapShiftedMetadataReference(input, "r", firstAffectedRow, rowDelta, lastDeletedRow);
                }

                int inputCount = scenario.Children(spreadsheet, "inputCells").Count;
                if (inputCount == 0) {
                    scenario.Remove();
                    removedScenarioIndices.Add(index);
                } else if (inputsChanged) {
                    scenario.SetUInt32Attribute("count", (uint)inputCount);
                }
            }

            if (originalScenarios.Count == removedScenarioIndices.Count) {
                scenarios.Remove();
            } else if (removedScenarioIndices.Count > 0) {
                if (scenarios.UInt32Attribute("current") is uint current) {
                    scenarios.SetUInt32Attribute("current", RemapScenarioIndex(current, originalScenarios.Count, removedScenarioIndices));
                }
                if (scenarios.UInt32Attribute("show") is uint shown) {
                    scenarios.SetUInt32Attribute("show", RemapScenarioIndex(shown, originalScenarios.Count, removedScenarioIndices));
                }
            }
        }

        private static uint RemapScenarioIndex(
            uint index,
            int originalCount,
            ISet<int> removedIndices) {
            int oldIndex = index >= (uint)originalCount
                ? originalCount - 1
                : (int)index;
            int newIndex = 0;
            int lastSurvivingNewIndex = 0;
            for (int candidate = 0; candidate < originalCount; candidate++) {
                if (removedIndices.Contains(candidate)) {
                    continue;
                }

                lastSurvivingNewIndex = newIndex;
                if (candidate >= oldIndex) {
                    return (uint)newIndex;
                }
                newIndex++;
            }

            return (uint)lastSurvivingNewIndex;
        }

        private void RemapShiftedCellWatches(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode watches = WorksheetMetadataRoot.Child(spreadsheet, "cellWatches");
            if (watches.IsNone) return;

            foreach (OfficeXmlNode watch in watches.Children(spreadsheet, "cellWatch").ToList()) {
                RemapShiftedMetadataReference(watch, "r", firstAffectedRow, rowDelta, lastDeletedRow);
            }
            if (watches.FirstChild.IsNone) watches.Remove();
        }

        private void RemapShiftedDataConsolidationReferences(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetParts(_excelDocument)) {
                OfficeXmlNode consolidation = part.Root.Child(spreadsheet, "dataConsolidate");
                OfficeXmlNode sources = consolidation.Child(spreadsheet, "dataRefs");
                if (sources.IsNone) continue;

                bool changed = false;
                foreach (OfficeXmlNode source in sources.Children(spreadsheet, "dataRef").ToList()) {
                    if (string.IsNullOrWhiteSpace(source.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                        && string.Equals(source.Attribute("sheet"), Name, StringComparison.OrdinalIgnoreCase)) {
                        changed |= RemapShiftedMetadataReference(source, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                    }
                }
                if (!changed) continue;

                UpdateRangeMetadataCount(sources, spreadsheet, "dataRef");
                part.SaveRoot();
            }
        }

        private void RemapShiftedWebPublishItems(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef part = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode items = part.Root.Child(spreadsheet, "webPublishItems");
            if (items.IsNone) return;

            bool changed = false;
            foreach (OfficeXmlNode item in items.Children(spreadsheet, "webPublishItem").ToList()) {
                if (item.Attribute("sourceType") == "range"
                    && string.Equals(item.Attribute("sourceObject"), Name, StringComparison.OrdinalIgnoreCase)) {
                    changed |= RemapShiftedMetadataReference(item, "sourceRef", firstAffectedRow, rowDelta, lastDeletedRow);
                }
            }

            if (!changed) return;
            UpdateRangeMetadataCount(items, spreadsheet, "webPublishItem");
            part.SaveRoot();
        }

        private void RemapShiftedCellSmartTags(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            RemapTagGroup(worksheet.Child(spreadsheet, "cellSmartTags"), updateCount: true);
            RemapTagGroup(worksheet.Child(spreadsheet, "smartTags"), updateCount: false);

            void RemapTagGroup(OfficeXmlNode tags, bool updateCount) {
                bool changed = false;
                foreach (OfficeXmlNode tag in tags.Children(spreadsheet, "cellSmartTag").ToList()) {
                    changed |= RemapShiftedMetadataReference(tag, "r", firstAffectedRow, rowDelta, lastDeletedRow);
                }
                if (changed && updateCount) UpdateRangeMetadataCount(tags, spreadsheet, "cellSmartTag");
            }
        }

        private static void UpdateRangeMetadataCount(OfficeXmlNode group, int namespaceId, string childName) {
            if (group.FirstChild.IsNone) {
                group.Remove();
            } else {
                group.SetUInt32Attribute("count", (uint)group.Children(namespaceId, childName).Count);
            }
        }

        private static bool RemapShiftedMetadataReference(
            OfficeXmlNode element, string attribute, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            if (element.Attribute(attribute) is not string reference
                || !TryRemapShiftedReferenceListRows(
                    reference, firstAffectedRow, rowDelta, lastDeletedRow, out var remapped)) {
                return false;
            }

            if (remapped.Count == 0) {
                element.Remove();
            } else {
                element.SetAttribute(attribute, remapped[0]);
            }
            return true;
        }

        private static bool RemapShiftedSortStates(
            OfficeXmlNode owner, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            bool changed = false;
            foreach (OfficeXmlNode state in ReadCompatibleMetadataChildren(owner, allChoices: true)) {
                if (!state.Is(spreadsheet, "sortState") && !state.Is(Spreadsheet2010Namespace, "sortState")) continue;
                changed |= RemapShiftedMetadataReference(state, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                if (state.Parent.IsNone) continue;
                foreach (OfficeXmlNode condition in SortConditions(state, allChoices: true)) {
                    changed |= RemapShiftedMetadataReference(condition, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                }
            }
            return changed;
        }

        private static IEnumerable<OfficeXmlNode> WorksheetAutoFilters(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode child in ReadCompatibleMetadataChildren(worksheet, allChoices: true)) {
                if (child.Is(spreadsheet, "autoFilter")) {
                    yield return child;
                } else if (child.Is(spreadsheet, "customSheetViews")) {
                    foreach (OfficeXmlNode view in ReadCompatibleMetadataChildren(child, allChoices: true)) {
                        if (!view.Is(spreadsheet, "customSheetView")) continue;
                        foreach (OfficeXmlNode filter in ReadCompatibleMetadataChildren(view, allChoices: true)) {
                            if (filter.Is(spreadsheet, "autoFilter")) yield return filter;
                        }
                    }
                }
            }
        }

        private void RemapShiftedQueryTableSortStates(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            var seen = new HashSet<Uri>();
            IEnumerable<ExcelPartRef> queryParts = QueryParts(worksheet)
                .Concat(worksheet.PartsOfKind(ExcelPartKind.Table).SelectMany(QueryParts));
            foreach (ExcelPartRef part in queryParts) {
                if (part.Uri is not Uri uri || !seen.Add(uri)) continue;
                bool changed = false;
                foreach (OfficeXmlNode refresh in ReadCompatibleMetadataChildren(part.Root, allChoices: true)) {
                    if (refresh.Is(spreadsheet, "queryTableRefresh")) {
                        changed |= RemapShiftedSortStates(refresh, firstAffectedRow, rowDelta, lastDeletedRow);
                    }
                }
                if (changed) part.SaveRoot();
            }
        }

        private void RemapShiftedSelections(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            foreach (OfficeXmlNode views in worksheet.Children(spreadsheet, "sheetViews")) {
                RemapViews(views, "sheetView");
            }
            foreach (OfficeXmlNode views in worksheet.Children(spreadsheet, "customSheetViews")) {
                RemapViews(views, "customSheetView");
            }

            void RemapViews(OfficeXmlNode views, string viewName) {
                foreach (OfficeXmlNode view in views.Children(spreadsheet, viewName)) {
                    RemapShiftedViewTopLeftCell(view, firstAffectedRow, rowDelta, lastDeletedRow);
                    RemapShiftedViewTopLeftCell(view.Child(spreadsheet, "pane"), firstAffectedRow, rowDelta, lastDeletedRow);
                    foreach (OfficeXmlNode selection in view.Children(spreadsheet, "selection")) {
                        RemapShiftedSelection(selection, firstAffectedRow, rowDelta, lastDeletedRow);
                    }
                }
            }
        }

        private static void RemapShiftedSelection(
            OfficeXmlNode selection, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            string? activeCell = selection.Attribute("activeCell");
            if (!string.IsNullOrWhiteSpace(activeCell)
                && TryRemapShiftedReferenceListRows(
                    activeCell!,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    out List<string> remappedActiveCell)) {
                selection.SetAttribute("activeCell", remappedActiveCell.Count > 0
                    ? remappedActiveCell[0]
                    : lastDeletedRow.HasValue
                        ? ClampDeletedSelectionReference(activeCell!, firstAffectedRow)
                        : activeCell);
            }

            string? references = selection.Attribute("sqref");
            if (string.IsNullOrWhiteSpace(references)
                || !TryRemapShiftedReferenceListRows(
                    references!,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    out List<string> remappedReferences)) {
                return;
            }

            string fallback = selection.Attribute("activeCell") ?? "A1";
            List<string> finalReferences = remappedReferences.Count > 0
                ? remappedReferences
                : new List<string> { fallback };
            selection.SetAttribute("sqref", string.Join(" ", finalReferences));
            RemapSelectionActiveCellId(selection, finalReferences);
        }

        private static void RemapSelectionActiveCellId(
            OfficeXmlNode selection,
            IReadOnlyList<string> references) {
            if (!selection.HasAttribute("activeCellId") || references.Count == 0) {
                return;
            }

            string? activeCell = selection.Attribute("activeCell");
            if (!string.IsNullOrWhiteSpace(activeCell)
                && TryParseCellOrRange(
                    activeCell!.Replace("$", string.Empty),
                    out int activeRow,
                    out int activeColumn,
                    out _,
                    out _)) {
                for (int index = 0; index < references.Count; index++) {
                    if (TryParseCellOrRange(
                            references[index].Replace("$", string.Empty),
                            out int firstRow,
                            out int firstColumn,
                            out int lastRow,
                            out int lastColumn)
                        && activeRow >= firstRow
                        && activeRow <= lastRow
                        && activeColumn >= firstColumn
                        && activeColumn <= lastColumn) {
                        selection.SetUInt32Attribute("activeCellId", (uint)index);
                        return;
                    }
                }
            }

            selection.SetUInt32Attribute("activeCellId", 0U);
        }

        private static bool TryParseCellOrRange(
            string reference,
            out int firstRow,
            out int firstColumn,
            out int lastRow,
            out int lastColumn) {
            if (ExcelA1.TryParseRange(
                    reference,
                    out firstRow,
                    out firstColumn,
                    out lastRow,
                    out lastColumn)) {
                return true;
            }

            if (ExcelA1.TryParseCellReferenceFast(reference, out firstRow, out firstColumn)) {
                lastRow = firstRow;
                lastColumn = firstColumn;
                return true;
            }

            firstRow = firstColumn = lastRow = lastColumn = 0;
            return false;
        }

        private void RemapShiftedNamedSheetViewFilters(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const string relationship = "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView";
            const string namedViews = "http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews";
            foreach ((_, ExcelPartRef part) in ExcelPartRef.WorksheetForMetadata(this).Parts) {
                if (part.RelationshipType != relationship) continue;

                bool changed = false;
                foreach (OfficeXmlNode view in part.Root.Children()) {
                    if (!view.Is(namedViews, "namedSheetView")) continue;
                    foreach (OfficeXmlNode filter in view.Children().ToList()) {
                        if (filter.Is(namedViews, "nsvFilter")) {
                            changed |= RemapShiftedMetadataReference(filter, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                        }
                    }
                }
                if (changed) part.SaveRoot();
            }
        }

        private static void RemapShiftedViewTopLeftCell(
            OfficeXmlNode view, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            string? current = view.Attribute("topLeftCell");
            string? remapped = RemapShiftedViewTopLeftCell(current, firstAffectedRow, rowDelta, lastDeletedRow);
            if (!string.Equals(current, remapped, StringComparison.OrdinalIgnoreCase)) {
                view.SetAttribute("topLeftCell", remapped);
            }
        }

        private static string? RemapShiftedViewTopLeftCell(
            string? reference,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            if (string.IsNullOrWhiteSpace(reference)
                || !TryRemapShiftedReferenceListRows(
                    reference!,
                    firstAffectedRow,
                    rowDelta,
                    lastDeletedRow,
                    out List<string> remapped)) {
                return reference;
            }

            return remapped.Count > 0
                ? remapped[0]
                : lastDeletedRow.HasValue
                    ? ClampDeletedSelectionReference(reference!, firstAffectedRow)
                    : reference;
        }

        private static string ClampDeletedSelectionReference(
            string reference,
            int firstDeletedRow) {
            return TryParseReference(reference, out var bounds)
                ? ExcelA1.CellReference(firstDeletedRow, bounds.c1)
                : "A1";
        }
    }
}
