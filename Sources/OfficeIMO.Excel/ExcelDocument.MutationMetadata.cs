using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static void RewriteMutationViewReferences(OfficeXmlNode worksheet, Func<ExcelReference, ExcelReference?> transform, ExcelReference? moved) {
            foreach (OfficeXmlNode node in ExcelSheet.WorksheetViewReferenceNodes(worksheet)) {
                if (node.LocalName != "selection") {
                    if (node.Attribute("topLeftCell") is string firstCell)
                        node.SetAttribute("topLeftCell", RewriteMutationSingleReference(firstCell, transform));
                    continue;
                }
                string? originalReferences = node.Attribute("sqref");
                string? originalActiveCell = node.Attribute("activeCell");
                // A selection follows only cells that move all together. Otherwise it stays, with its active cell.
                if (StaysInPlace(moved == null ? originalReferences + " " + originalActiveCell : originalReferences ?? string.Empty, moved, transform)) continue;
                string rewrittenReferences = string.IsNullOrWhiteSpace(originalReferences)
                    ? string.Empty : RewriteReferenceList(originalReferences!, transform);
                string? activeCell = RewriteMutationSingleReference(originalActiveCell, transform);
                if (!string.IsNullOrWhiteSpace(originalReferences)) {
                    if (rewrittenReferences.Length == 0) rewrittenReferences = activeCell ?? "A1";
                    node.SetAttribute("sqref", rewrittenReferences);
                }
                string[] references = rewrittenReferences.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
                if (!string.IsNullOrWhiteSpace(originalActiveCell)) {
                    activeCell ??= references.FirstOrDefault() ?? "A1";
                    node.SetAttribute("activeCell", activeCell);
                }
                if (node.UInt32Attribute("activeCellId") is uint activeId && references.Length > 0) {
                    uint? matchingIndex = FindContainingReferenceIndex(activeCell, references);
                    if (matchingIndex.HasValue) node.SetUInt32Attribute("activeCellId", matchingIndex.Value);
                    else if (activeId >= (uint)references.Length) node.SetUInt32Attribute("activeCellId", (uint)references.Length - 1U);
                }
            }
        }

        /// <summary>Whether a selection stays, because its cells do not all move together or would leave the sheet.</summary>
        /// <param name="selection">The selected areas.</param>
        /// <param name="moved">The cells that move, or null for whole rows or columns, where a selection can grow or shrink.</param>
        /// <param name="transform">Gives the new place of moved cells.</param>
        private static bool StaysInPlace(string selection, ExcelReference? moved, Func<ExcelReference, ExcelReference?> transform) {
            int r1 = 0, c1 = 0, r2 = 0, c2 = 0;
            moved?.GetBounds(out r1, out c1, out r2, out c2);
            foreach (string area in selection.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                if (!ExcelReference.TryParse(area, out ExcelReference? reference)) continue;
                if (moved != null && IsUnsafePartialMutationReference(reference!, r1, c1, r2, c2, cellShiftDirection: null)) return true;
                try {
                    ExcelReference? after = transform(reference!);
                    if (moved == null) continue;
                    if (after == null) return true;
                    reference!.GetBounds(out int top, out int left, out int bottom, out int right);
                    after.GetBounds(out int newTop, out int newLeft, out int newBottom, out int newRight);
                    // A transposed move turns the selection.
                    if ((long)(bottom - top + 1) * (right - left + 1) != (long)(newBottom - newTop + 1) * (newRight - newLeft + 1)) return true;
                } catch (Exception exception) when (exception is ArgumentOutOfRangeException || exception is OverflowException) {
                    return true;
                }
            }
            return false;
        }

        private static uint? FindContainingReferenceIndex(string? activeCell, IReadOnlyList<string> references) {
            if (!ExcelReference.TryParse(activeCell, out ExcelReference? active)) return null;
            active!.GetBounds(out int row, out int column, out _, out _);
            for (int index = 0; index < references.Count; index++) {
                if (ExcelReference.TryParse(references[index], out ExcelReference? reference)
                    && reference!.Contains(row, column)) return (uint)index;
            }
            return null;
        }

        private static void RewriteMutationDataConsolidationReferences(OfficeXmlNode worksheet, string editedSheetName,
            Func<ExcelReference, ExcelReference?> transform) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode references in ExcelSheet.DataConsolidationCollections(worksheet).ToList()) {
                bool changed = false;
                foreach (OfficeXmlNode source in ExcelSheet.CompatibleRangeChildren(references, "dataRef").ToList()) {
                    if (!string.IsNullOrWhiteSpace(source.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                        || !string.Equals(source.Attribute("sheet"), editedSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                    changed |= RemapMutationMetadataReference(source, "ref", transform);
                }
                if (changed) UpdateMutationMetadataCount(references, spreadsheet, "dataRef");
            }
        }

        private static void RewriteMutationScenarioInputs(OfficeXmlNode worksheet, Func<ExcelReference, ExcelReference?> transform) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode scenarios in ExcelSheet.CompatibleRangeChildren(worksheet, "scenarios").ToList()) {
                List<OfficeXmlNode> original = scenarios.Children(spreadsheet, "scenario").ToList();
                var removed = new HashSet<int>();
                for (int index = 0; index < original.Count; index++) {
                    OfficeXmlNode scenario = original[index];
                    bool changed = false;
                    foreach (OfficeXmlNode input in scenario.Children(spreadsheet, "inputCells").ToList())
                        changed |= RemapMutationMetadataReference(input, "r", transform);
                    int remaining = scenario.Children(spreadsheet, "inputCells").Count;
                    if (remaining == 0) {
                        scenario.Remove();
                        removed.Add(index);
                    } else if (changed) {
                        scenario.SetUInt32Attribute("count", (uint)remaining);
                    }
                }
                if (original.Count == removed.Count) {
                    scenarios.Remove();
                } else if (removed.Count > 0) {
                    if (scenarios.UInt32Attribute("current") is uint current)
                        scenarios.SetUInt32Attribute("current", ExcelSheet.RemapScenarioIndex(current, original.Count, removed));
                    if (scenarios.UInt32Attribute("show") is uint shown)
                        scenarios.SetUInt32Attribute("show", ExcelSheet.RemapScenarioIndex(shown, original.Count, removed));
                }
            }
        }

        private static void RewriteMutationCellWatchesAndSmartTags(OfficeXmlNode worksheet, Func<ExcelReference, ExcelReference?> transform) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode watches = worksheet.Child(spreadsheet, "cellWatches");
            if (watches.Exists) {
                foreach (OfficeXmlNode watch in watches.Children(spreadsheet, "cellWatch").ToList())
                    RemapMutationMetadataReference(watch, "r", transform);
                if (watches.FirstChild.IsNone && !HasMiscellaneousPartChildren(watches)) watches.Remove();
            }

            foreach (OfficeXmlNode group in ExcelSheet.SmartTagGroups(worksheet).ToList()) {
                foreach (OfficeXmlNode container in group.Children(spreadsheet, "cellSmartTags").ToList().Prepend(group)) {
                    foreach (OfficeXmlNode tag in container.Children(spreadsheet, "cellSmartTag").ToList())
                        RemapMutationMetadataReference(tag, "r", transform);
                    if (!container.Is(spreadsheet, "cellSmartTags")) continue;
                    if (container.FirstChild.IsNone && !HasMiscellaneousPartChildren(container)) container.Remove();
                    else if (container.HasAttribute("count"))
                        container.SetUInt32Attribute("count", (uint)container.Children(spreadsheet, "cellSmartTag").Count);
                }
            }
        }

        private static void RewriteMutationWebPublishItems(OfficeXmlNode workbook, string editedSheetName,
            Func<ExcelReference, ExcelReference?> transform) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode items = workbook.Child(spreadsheet, "webPublishItems");
            bool changed = false;
            foreach (OfficeXmlNode item in items.Children(spreadsheet, "webPublishItem").ToList()) {
                if (item.Attribute("sourceType") == "range"
                    && string.Equals(item.Attribute("sourceObject"), editedSheetName, StringComparison.OrdinalIgnoreCase)) {
                    changed |= RemapMutationMetadataReference(item, "sourceRef", transform);
                }
            }
            if (changed) UpdateMutationMetadataCount(items, spreadsheet, "webPublishItem");
        }

        private static void UpdateMutationMetadataCount(OfficeXmlNode owner, int namespaceId, string childName) {
            int count = owner.Children(namespaceId, childName).Count;
            if (owner.FirstChild.IsNone && !HasMiscellaneousPartChildren(owner)) owner.Remove();
            else owner.SetUInt32Attribute("count", (uint)count);
        }

        private static bool RemapMutationMetadataReference(OfficeXmlNode node, string attribute, Func<ExcelReference, ExcelReference?> transform) {
            string? original = node.Attribute(attribute);
            string? rewritten = RewriteMutationSingleReference(original, transform);
            if (string.Equals(original, rewritten, StringComparison.OrdinalIgnoreCase)) return false;
            if (rewritten == null) node.Remove();
            else node.SetAttribute(attribute, rewritten);
            return true;
        }

        private static string? RewriteMutationSingleReference(
            string? value,
            Func<ExcelReference, ExcelReference?> transform) {
            if (string.IsNullOrWhiteSpace(value)
                || !ExcelReference.TryParse(value, out ExcelReference? reference)) return value;
            return transform(reference!)?.ToString();
        }
    }
}
