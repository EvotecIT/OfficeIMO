using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void RemapShiftedConditionalFormatting(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode formatting = WorksheetMetadataRoot.Child(spreadsheet, "conditionalFormatting");
            while (formatting.Exists) {
                OfficeXmlNode next = formatting.NextSiblingNamed(spreadsheet, "conditionalFormatting");
                RemapShiftedStandardConditionalFormatting(formatting, firstAffectedRow, rowDelta, lastDeletedRow);
                formatting = next;
            }

            RemapShiftedOffice2010ConditionalFormatting(firstAffectedRow, rowDelta, lastDeletedRow);
        }

        private void RemapShiftedStandardConditionalFormatting(
            OfficeXmlNode formatting, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            if (formatting.Attribute("sqref") is not string references || !TryGetReferenceListAnchorRow(references, out int oldRow)) return;

            string updated = references;
            if (TryRemapShiftedReferenceListRows(references, firstAffectedRow, rowDelta, lastDeletedRow, out List<string> remapped)) {
                if (remapped.Count == 0) {
                    formatting.Remove();
                    return;
                }
                updated = string.Join(" ", remapped);
                formatting.SetAttribute("sqref", updated);
            }
            if (!TryGetReferenceListAnchorRow(updated, out int newRow)) return;

            int anchorDelta = newRow - oldRow;
            int sourceDelta = GetRelativeFormulaSourceRowDelta(oldRow, newRow, firstAffectedRow, rowDelta, lastDeletedRow);
            foreach (OfficeXmlNode formula in ReadConditionalFormattingFormulas(formatting)) {
                RewriteAnchoredFormulaText(formula, firstAffectedRow, rowDelta, lastDeletedRow, anchorDelta,
                    relativeFormulaSourceRowDelta: sourceDelta);
            }
            foreach (OfficeXmlNode threshold in ReadConditionalFormattingFormulaThresholds(formatting)) {
                if (threshold.Attribute("val") is not { Length: > 0 } value) continue;
                string rewritten = RewriteAnchoredFormulaReferences(value, firstAffectedRow, rowDelta, lastDeletedRow,
                    Name, anchorDelta, relativeReferencesFollowAnchor: false, relativeFormulaSourceRowDelta: sourceDelta);
                if (!string.Equals(value, rewritten, StringComparison.Ordinal)) threshold.SetAttribute("val", rewritten);
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadConditionalFormattingFormulas(OfficeXmlNode formatting) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode rule in formatting.Children(spreadsheet, "cfRule")) {
                foreach (OfficeXmlNode formula in rule.Children(spreadsheet, "formula")) yield return formula;
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadConditionalFormattingFormulaThresholds(OfficeXmlNode formatting) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode rule in formatting.Children(spreadsheet, "cfRule")) {
                foreach (OfficeXmlNode applied in rule.Children()) {
                    if (!applied.Is(spreadsheet, "colorScale") && !applied.Is(spreadsheet, "dataBar")
                        && !applied.Is(spreadsheet, "iconSet")) continue;
                    foreach (OfficeXmlNode threshold in applied.Children(spreadsheet, "cfvo")) {
                        if (threshold.Attribute("type") == "formula") yield return threshold;
                    }
                }
            }
        }

        private static IEnumerable<OfficeXmlNode> ReadOffice2010ConditionalFormattingFormulas(OfficeXmlNode formatting) {
            for (OfficeXmlNode rule = formatting.FirstChild; rule.Exists; rule = rule.NextSibling) {
                if (!rule.Is(Spreadsheet2010Namespace, "cfRule")) continue;
                for (OfficeXmlNode child = rule.FirstChild; child.Exists; child = child.NextSibling) {
                    if (child.Is(ExcelFormulaNamespace, "f")) {
                        yield return child;
                    } else if (child.Is(Spreadsheet2010Namespace, "dataBar") || child.Is(Spreadsheet2010Namespace, "colorScale")
                        || child.Is(Spreadsheet2010Namespace, "iconSet")) {
                        for (OfficeXmlNode threshold = child.FirstChild; threshold.Exists; threshold = threshold.NextSibling) {
                            if (!threshold.Is(Spreadsheet2010Namespace, "cfvo")) continue;
                            OfficeXmlNode formula = threshold.Child(ExcelFormulaNamespace, "f");
                            if (formula.Exists) yield return formula;
                        }
                    }
                }
            }
        }

        private void RemapShiftedOffice2010ConditionalFormatting(
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(Office2010ConditionalFormattingExtensionUri, "conditionalFormattings")) {
                OfficeXmlNode formatting = group.FirstChild;
                while (formatting.Exists) {
                    OfficeXmlNode next = formatting.NextSibling;
                    if (formatting.Is(Spreadsheet2010Namespace, "conditionalFormatting")) {
                        RemapShiftedOffice2010ConditionalFormattingGroup(formatting, firstAffectedRow, rowDelta, lastDeletedRow);
                    }
                    formatting = next;
                }
                if (group.FirstChild.IsNone) group.Remove();
            }
        }

        private void RemapShiftedOffice2010ConditionalFormattingGroup(
            OfficeXmlNode formatting,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow) {
            OfficeXmlNode target = formatting.Child(ExcelFormulaNamespace, "sqref");
            string references = target.InnerText;
            if (!TryGetReferenceListAnchorRow(references, out int oldAnchorRow)) return;

            string updatedReferences = references;
            if (TryRemapShiftedReferenceListRows(references, firstAffectedRow, rowDelta, lastDeletedRow, out List<string> remapped)) {
                if (remapped.Count == 0) {
                    formatting.Remove();
                    return;
                }
                updatedReferences = string.Join(" ", remapped);
                target.SetInnerText(updatedReferences);
            }
            if (!TryGetReferenceListAnchorRow(updatedReferences, out int newAnchorRow)) return;

            int anchorRowDelta = newAnchorRow - oldAnchorRow;
            int sourceRowDelta = GetRelativeFormulaSourceRowDelta(oldAnchorRow, newAnchorRow, firstAffectedRow, rowDelta, lastDeletedRow);
            foreach (OfficeXmlNode formula in ReadOffice2010ConditionalFormattingFormulas(formatting)) {
                RewriteAnchoredFormulaText(formula, firstAffectedRow, rowDelta, lastDeletedRow, anchorRowDelta,
                    relativeFormulaSourceRowDelta: sourceRowDelta);
            }
        }
    }
}
