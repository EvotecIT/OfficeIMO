using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void RemoveRangeTransferDestinationMetadata(
            ExcelReference source,
            int destinationFirstRow,
            int destinationFirstColumn,
            int destinationLastRow,
            int destinationLastColumn) {
            source.GetBounds(out int sourceFirstRow, out int sourceFirstColumn, out int sourceLastRow, out int sourceLastColumn);
            var destinationOnly = new List<string>(4);
            AppendRangeDifference(
                destinationOnly,
                (destinationFirstRow, destinationFirstColumn, destinationLastRow, destinationLastColumn),
                (sourceFirstRow, sourceFirstColumn, sourceLastRow, sourceLastColumn));
            foreach (string range in destinationOnly) {
                RemoveDataValidationsCore(range);
                ClearConditionalFormattingCore(range);
                (int r1, int c1, int r2, int c2) bounds = ParseReferenceArgument(range);
                RemoveProtectedRangeOverlap(bounds);
                RemoveIgnoredErrorOverlap(bounds);
                RemoveOffice2010ValidationOverlap(bounds);
                RemoveOffice2010ConditionalFormattingOverlap(bounds);
            }
            CleanupEmptyMetadataExtensions();
        }

        private void RemoveProtectedRangeOverlap((int r1, int c1, int r2, int c2) bounds) =>
            RemoveMetadataReferenceOverlap(
                WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "protectedRanges"),
                "protectedRange", extended: false, bounds);

        private void RemoveIgnoredErrorOverlap((int r1, int c1, int r2, int c2) bounds) {
            RemoveMetadataReferenceOverlap(
                WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "ignoredErrors"),
                "ignoredError", extended: false, bounds);
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(ExcelExtensionUris.IgnoredErrors, "ignoredErrors")) {
                RemoveMetadataReferenceOverlap(group, "ignoredError", extended: true, bounds);
            }
        }

        private void RemoveOffice2010ValidationOverlap((int r1, int c1, int r2, int c2) bounds) {
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(ExcelExtensionUris.DataValidation, "dataValidations")) {
                RemoveMetadataReferenceOverlap(group, "dataValidation", extended: true, bounds);
            }
        }

        private void RemoveMetadataReferenceOverlap(
            OfficeXmlNode group, string entryName, bool extended, (int r1, int c1, int r2, int c2) bounds) {
            string namespaceUri = group.NamespaceUri;
            uint count = 0U;
            OfficeXmlNode entry = group.Child(namespaceUri, entryName);
            while (entry.Exists) {
                OfficeXmlNode next = entry.NextSibling;
                if (entry.Is(namespaceUri, entryName)) {
                    OfficeXmlNode target = extended ? entry.Child(ExcelFormulaNamespace, "sqref") : default;
                    string references = extended ? target.InnerText : entry.Attribute("sqref") ?? string.Empty;
                    if (TryRemoveReferenceOverlap(references, bounds, out List<string> remaining)) {
                        if (remaining.Count == 0) {
                            entry.Remove();
                            entry = next;
                            continue;
                        }
                        if (extended) target.SetInnerText(string.Join(" ", remaining));
                        else entry.SetAttribute("sqref", string.Join(" ", remaining));
                    }
                    count++;
                }
                entry = next;
            }

            if (group.IsNone) return;
            if (entryName == "dataValidation") group.SetUInt32Attribute("count", count);
            if (count == 0U && group.FirstChild.IsNone) group.Remove();
        }

        private void RemoveOffice2010ConditionalFormattingOverlap(
            (int r1, int c1, int r2, int c2) bounds) {
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(ExcelExtensionUris.ConditionalFormatting, "conditionalFormattings")) {
                foreach (OfficeXmlNode formatting in group.Children().ToList()) {
                    if (!formatting.Is(Spreadsheet2010Namespace, "conditionalFormatting")) continue;
                    OfficeXmlNode target = formatting.Child(ExcelFormulaNamespace, "sqref");
                    string references = target.InnerText;
                    if (!TryRemoveReferenceOverlap(references, bounds, out List<string> remaining)) continue;
                    if (remaining.Count == 0) {
                        formatting.Remove();
                    } else {
                        string replacement = string.Join(" ", remaining);
                        target.SetInnerText(replacement);
                        RemapConditionalFormattingAnchorFormulas(formatting, references, replacement);
                    }
                }
            }
        }

        private void RemapConditionalFormattingAnchorFormulas(
            OfficeXmlNode owner,
            string oldReferences,
            string newReferences) {
            if (!TryGetConditionalFormattingAnchor(oldReferences, out int oldRow, out int oldColumn) ||
                !TryGetConditionalFormattingAnchor(newReferences, out int newRow, out int newColumn) ||
                oldRow == newRow && oldColumn == newColumn) return;

            const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            string ruleNamespace = owner.NamespaceUri;
            foreach (OfficeXmlNode rule in owner.Children()) {
                if (!rule.Is(ruleNamespace, "cfRule")) continue;
                foreach (OfficeXmlNode child in rule.Children()) {
                    if (child.Is(spreadsheet, "formula") || child.Is(ExcelFormulaNamespace, "f")) {
                        Rewrite(child);
                        continue;
                    }
                    if (child.NamespaceUri != ruleNamespace || child.LocalName is not ("colorScale" or "dataBar" or "iconSet")) continue;
                    foreach (OfficeXmlNode threshold in child.Children()) {
                        if (!threshold.Is(ruleNamespace, "cfvo")) continue;
                        if (ruleNamespace == Spreadsheet2010Namespace) {
                            Rewrite(threshold.Child(ExcelFormulaNamespace, "f"));
                        } else if (string.Equals(threshold.Attribute("type"), "formula", StringComparison.OrdinalIgnoreCase)) {
                            string? formula = threshold.Attribute("val");
                            if (!string.IsNullOrEmpty(formula)) threshold.SetAttribute("val", Translate(formula!));
                        }
                    }
                }
            }

            string Translate(string formula) =>
                TranslateCopiedFormula(formula, oldRow, oldColumn, newRow, newColumn, transpose: false);

            void Rewrite(OfficeXmlNode formula) {
                if (!formula.IsNone && formula.InnerText is { Length: > 0 } text) {
                    formula.SetInnerText(Translate(text));
                }
            }
        }

        private static bool TryGetConditionalFormattingAnchor(
            string references,
            out int row,
            out int column) {
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (TryParseReference(part, out var bounds)) {
                    row = bounds.r1;
                    column = bounds.c1;
                    return true;
                }
            }
            row = 0;
            column = 0;
            return false;
        }

        private void CleanupEmptyMetadataExtensions() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode extensions in WorksheetMetadataRoot.Children(spreadsheet, "extLst").ToList()) {
                bool removed = false;
                foreach (OfficeXmlNode extension in extensions.Children(spreadsheet, "ext").ToList()) {
                    string? uri = extension.Attribute("uri");
                    string? groupName = string.Equals(uri, ExcelExtensionUris.ConditionalFormatting, StringComparison.OrdinalIgnoreCase)
                        ? "conditionalFormattings"
                        : string.Equals(uri, ExcelExtensionUris.DataValidation, StringComparison.OrdinalIgnoreCase) ? "dataValidations"
                        : string.Equals(uri, ExcelExtensionUris.IgnoredErrors, StringComparison.OrdinalIgnoreCase) ? "ignoredErrors"
                        : null;
                    if (groupName == null) continue;

                    foreach (OfficeXmlNode group in extension.Children().ToList()) {
                        if (group.Is(Spreadsheet2010Namespace, groupName) && group.FirstChild.IsNone) group.Remove();
                    }
                    if (extension.FirstChild.IsNone) {
                        extension.Remove();
                        removed = true;
                    }
                }
                if (removed && extensions.FirstChild.IsNone) extensions.Remove();
            }
        }
    }
}
