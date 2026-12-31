using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        private void RemapShiftedProtectedRanges(int firstAffectedRow, int rowDelta, int? lastDeletedRow) =>
            RemapShiftedMetadataReferenceGroup(
                WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "protectedRanges"),
                "protectedRange", extended: false, firstAffectedRow, rowDelta, lastDeletedRow);

        private void RemapShiftedIgnoredErrors(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            RemapShiftedMetadataReferenceGroup(
                WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "ignoredErrors"),
                "ignoredError", extended: false, firstAffectedRow, rowDelta, lastDeletedRow);
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(ExcelExtensionUris.IgnoredErrors, "ignoredErrors")) {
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

        internal static uint RemapScenarioIndex(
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
                bool changed = false;
                foreach (OfficeXmlNode sources in DataConsolidationCollections(part.Root).ToList()) {
                    bool sourcesChanged = false;
                    foreach (OfficeXmlNode source in LocalDataConsolidationSources(sources).ToList()) {
                        sourcesChanged |= RemapShiftedMetadataReference(source, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                    }
                    if (!sourcesChanged) continue;

                    if (sources.FirstChild.IsNone) {
                        sources.Remove();
                    } else if (sources.Child(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent").Exists) {
                        // Different versions can select different numbers of sources.
                        sources.RemoveAttribute("count");
                    } else {
                        sources.SetUInt32Attribute("count", (uint)sources.Children(spreadsheet, "dataRef").Count);
                    }
                    changed = true;
                }
                if (changed) part.SaveRoot();
            }
        }

        internal static IEnumerable<OfficeXmlNode> DataConsolidationCollections(OfficeXmlNode worksheet) =>
            CompatibleRangeChildren(worksheet, "dataConsolidate")
                .SelectMany(consolidation => CompatibleRangeChildren(consolidation, "dataRefs"));

        private IEnumerable<OfficeXmlNode> LocalDataConsolidationSources(OfficeXmlNode sources) {
            string sheetName = Name;
            return CompatibleRangeChildren(sources, "dataRef").Where(source => IsDataConsolidationSource(source, sheetName));
        }

        /// <summary>Whether a consolidation source is on the worksheet of this workbook with the given name. One with a relationship is in another workbook.</summary>
        internal static bool IsDataConsolidationSource(OfficeXmlNode source, string sheetName) =>
            string.IsNullOrWhiteSpace(source.Attribute(OfficeXmlNamespaces.Relationships, "id"))
            && source.Attribute("sheet") is string name
            && string.Equals(Utilities.ExcelSanitizer.DecodeXString(name), sheetName, StringComparison.OrdinalIgnoreCase);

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
            foreach (OfficeXmlNode group in SmartTagGroups(WorksheetMetadataRoot).ToList()) {
                bool changed = false;
                foreach (OfficeXmlNode entry in SmartTagEntries(group).ToList()) {
                    changed |= RemapShiftedMetadataReference(entry, "r", firstAffectedRow, rowDelta, lastDeletedRow);
                }
                if (!changed) continue;
                if (group.FirstChild.IsNone) group.Remove();
                else if (group.LocalName == "cellSmartTags") group.SetUInt32Attribute("count", (uint)SmartTagEntries(group).Count());
            }
        }

        internal static IEnumerable<OfficeXmlNode> SmartTagGroups(OfficeXmlNode worksheet) =>
            ReadCompatibleMetadataChildren(worksheet, allChoices: true)
                .Where(group => group.NamespaceId == OfficeXmlNamespaces.SpreadsheetML
                    && group.LocalName is "smartTags" or "cellSmartTags");

        private static IEnumerable<OfficeXmlNode> SmartTagEntries(OfficeXmlNode group) =>
            group.LocalName == "cellSmartTags"
                ? group.Children(OfficeXmlNamespaces.SpreadsheetML, "cellSmartTag").ToList()
                : ReadCompatibleMetadataChildren(group, allChoices: true)
                    .Where(entry => entry.NamespaceId == OfficeXmlNamespaces.SpreadsheetML
                        && entry.LocalName is "cellSmartTag" or "cellSmartTags");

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
            bool changed = false;
            foreach (OfficeXmlNode state in OwnedSortStates(owner).ToList()) {
                changed |= RemapShiftedMetadataReference(state, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                if (state.Parent.IsNone) continue;
                foreach (OfficeXmlNode condition in SortConditions(state, allChoices: true)) {
                    changed |= RemapShiftedMetadataReference(condition, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
                }
            }
            return changed;
        }

        internal static IEnumerable<OfficeXmlNode> CompatibleRangeChildren(OfficeXmlNode owner, string name) =>
            ReadCompatibleMetadataChildren(owner, allChoices: true)
                .Where(child => child.Is(OfficeXmlNamespaces.SpreadsheetML, name));

        private static IEnumerable<OfficeXmlNode> OwnedSortStates(OfficeXmlNode owner) =>
            ReadCompatibleMetadataChildren(owner, allChoices: true)
                .Where(child => child.Is(OfficeXmlNamespaces.SpreadsheetML, "sortState")
                    || child.Is(Spreadsheet2010Namespace, "sortState"));

        private static IEnumerable<OfficeXmlNode> QueryTableSortStates(OfficeXmlNode queryTable) =>
            CompatibleRangeChildren(queryTable, "queryTableRefresh").SelectMany(OwnedSortStates);

        private static IEnumerable<string?> SortStateReferences(OfficeXmlNode state) =>
            SortConditions(state, allChoices: true).Select(condition => condition.Attribute("ref")).Prepend(state.Attribute("ref"));

        private static IEnumerable<string?> TableRangeReferences(OfficeXmlNode table) {
            yield return table.Attribute("ref");
            foreach (string? reference in OwnedSortStates(table).SelectMany(SortStateReferences)) yield return reference;
            foreach (OfficeXmlNode filter in CompatibleRangeChildren(table, "autoFilter")) {
                yield return filter.Attribute("ref");
                foreach (string? reference in OwnedSortStates(filter).SelectMany(SortStateReferences)) yield return reference;
            }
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
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelPartRef part in ExcelPackageQueryTableParts.Enumerate(worksheet)) {
                bool changed = false;
                OfficeXmlNode queryTable = part.Root;
                foreach (OfficeXmlNode refresh in CompatibleRangeChildren(queryTable, "queryTableRefresh")) {
                    changed |= RemapShiftedSortStates(refresh, firstAffectedRow, rowDelta, lastDeletedRow);
                }
                if (changed) part.SaveRoot();
            }
        }

        private void RemapShiftedSelections(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            foreach (OfficeXmlNode node in WorksheetViewReferenceNodes(WorksheetMetadataRoot)) {
                if (node.LocalName == "selection") {
                    RemapShiftedSelection(node, firstAffectedRow, rowDelta, lastDeletedRow);
                } else {
                    RemapShiftedViewTopLeftCell(node, firstAffectedRow, rowDelta, lastDeletedRow);
                }
            }
        }

        internal static IEnumerable<OfficeXmlNode> WorksheetViewReferenceNodes(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode views in ReadCompatibleMetadataChildren(worksheet, allChoices: true)) {
                if (views.NamespaceId != OfficeXmlNamespaces.SpreadsheetML) continue;
                string? name = views.LocalName switch {
                    "sheetViews" => "sheetView",
                    "customSheetViews" => "customSheetView",
                    _ => null
                };
                if (name == null) continue;

                foreach (OfficeXmlNode view in CompatibleRangeChildren(views, name)) {
                    yield return view;
                    foreach (OfficeXmlNode pane in CompatibleRangeChildren(view, "pane")) yield return pane;
                    foreach (OfficeXmlNode selection in CompatibleRangeChildren(view, "selection")) yield return selection;
                }
            }
        }

        private static IEnumerable<string?> WorksheetViewReferences(OfficeXmlNode node) {
            if (node.LocalName == "selection") {
                yield return node.Attribute("activeCell");
                yield return node.Attribute("sqref");
            } else {
                yield return node.Attribute("topLeftCell");
            }
        }

        private static IEnumerable<OfficeXmlNode> WorksheetSortStates(OfficeXmlNode worksheet) =>
            OwnedSortStates(worksheet).Concat(WorksheetAutoFilters(worksheet).SelectMany(OwnedSortStates));

        private static void RemapShiftedSelection(
            OfficeXmlNode selection, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            if (rowDelta > 0 && WorksheetViewReferences(selection).Any(reference => FindOverflowingReference(reference, firstAffectedRow, rowDelta) != null)) return;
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

        private IEnumerable<ExcelPartRef> NamedSheetViewParts() {
            const string relationship = "http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView";
            foreach ((_, ExcelPartRef part) in ExcelPartRef.WorksheetForMetadata(this).Parts) {
                if (part.RelationshipType == relationship) yield return part;
            }
        }

        private static IEnumerable<OfficeXmlNode> NamedSheetViewFilters(OfficeXmlNode views, Action? inspect = null) {
            const string namedViews = "http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews";
            foreach (OfficeXmlNode view in ReadCompatibleMetadataChildren(views, allChoices: true, inspect: inspect)) {
                if (!view.Is(namedViews, "namedSheetView")) continue;
                foreach (OfficeXmlNode filter in ReadCompatibleMetadataChildren(view, allChoices: true, inspect: inspect)) {
                    if (filter.Is(namedViews, "nsvFilter")) yield return filter;
                }
            }
        }

        private void RemapShiftedNamedSheetViewFilters(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            foreach (ExcelPartRef part in NamedSheetViewParts()) {
                bool changed = false;
                foreach (OfficeXmlNode filter in NamedSheetViewFilters(part.Root).ToList()) {
                    changed |= RemapShiftedMetadataReference(filter, "ref", firstAffectedRow, rowDelta, lastDeletedRow);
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
