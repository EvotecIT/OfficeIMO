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
            List<string> destinationOnly = ReadOverwrittenRanges(source, destinationFirstRow, destinationFirstColumn, destinationLastRow, destinationLastColumn);
            Dictionary<OfficeXmlNode, string> before = ReadRuleRanges().ToDictionary(static rule => rule.Owner, static rule => rule.References);
            foreach (string range in destinationOnly) {
                RemoveDataValidationsCore(range, rebaseFormulas: false);
                ClearConditionalFormattingCore(range, rebaseFormulas: false);
                (int r1, int c1, int r2, int c2) bounds = ParseReferenceArgument(range);
                RemoveProtectedRangeOverlap(bounds);
                RemoveIgnoredErrorOverlap(bounds);
            }
            // Once for all parts: a cell that is the first one only in between can be too close to the edge for a reference.
            foreach ((OfficeXmlNode owner, string references) in ReadRuleRanges()) {
                if (before.TryGetValue(owner, out string? old) && old != references) RebaseRuleFormulas(owner, old, references);
            }
            CleanupEmptyMetadataExtensions();
        }

        /// <summary>The cells of the destination that are not part of the source.</summary>
        private static List<string> ReadOverwrittenRanges(ExcelReference source, int firstRow, int firstColumn, int lastRow, int lastColumn) {
            source.GetBounds(out int sourceFirstRow, out int sourceFirstColumn, out int sourceLastRow, out int sourceLastColumn);
            var ranges = new List<string>(4);
            AppendRangeDifference(ranges, (firstRow, firstColumn, lastRow, lastColumn), (sourceFirstRow, sourceFirstColumn, sourceLastRow, sourceLastColumn));
            return ranges;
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
            if (count == 0U && group.FirstChild.IsNone) group.Remove();
        }

        private void RemoveOffice2010ConditionalFormattingOverlap(
            (int r1, int c1, int r2, int c2) bounds, bool rebaseFormulas) {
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
                        if (rebaseFormulas) RebaseRuleFormulas(formatting, references, replacement);
                    }
                }
            }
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
