using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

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
                WorksheetGridRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "protectedRanges"),
                "protectedRange", extended: false, bounds);

        private void RemoveIgnoredErrorOverlap((int r1, int c1, int r2, int c2) bounds) {
            RemoveMetadataReferenceOverlap(
                WorksheetGridRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "ignoredErrors"),
                "ignoredError", extended: false, bounds);
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(IgnoredErrors2010Extension, "ignoredErrors")) {
                RemoveMetadataReferenceOverlap(group, "ignoredError", extended: true, bounds);
            }
        }

        private void RemoveOffice2010ValidationOverlap((int r1, int c1, int r2, int c2) bounds) {
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(Validation2010Extension, "dataValidations")) {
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
            foreach (X14.ConditionalFormattings formattings in
                WorksheetRoot.Descendants<X14.ConditionalFormattings>().ToList()) {
                foreach (X14.ConditionalFormatting formatting in
                    formattings.Elements<X14.ConditionalFormatting>().ToList()) {
                    Xm.ReferenceSequence? target = formatting.GetFirstChild<Xm.ReferenceSequence>();
                    string references = target?.Text ?? string.Empty;
                    if (!TryRemoveReferenceOverlap(references, bounds, out List<string> remaining)) continue;
                    if (remaining.Count == 0) formatting.Remove();
                    else {
                        string replacement = string.Join(" ", remaining);
                        target!.Text = replacement;
                        RemapConditionalFormattingAnchorFormulas(formatting, references, replacement);
                    }
                }
                if (!formattings.Elements<X14.ConditionalFormatting>().Any()) formattings.Remove();
            }
        }

        private void RemapConditionalFormattingAnchorFormulas(
            OpenXmlElement owner,
            string oldReferences,
            string newReferences) {
            if (!TryGetConditionalFormattingAnchor(oldReferences, out int oldRow, out int oldColumn) ||
                !TryGetConditionalFormattingAnchor(newReferences, out int newRow, out int newColumn) ||
                oldRow == newRow && oldColumn == newColumn) return;

            foreach (Formula formula in owner.Descendants<Formula>()) {
                if (!string.IsNullOrEmpty(formula.Text)) {
                    formula.Text = TranslateCopiedFormula(
                        formula.Text!,
                        oldRow,
                        oldColumn,
                        newRow,
                        newColumn,
                        transpose: false);
                }
            }
            foreach (Xm.Formula formula in owner.Descendants<Xm.Formula>()) {
                if (!string.IsNullOrEmpty(formula.Text)) {
                    formula.Text = TranslateCopiedFormula(
                        formula.Text!,
                        oldRow,
                        oldColumn,
                        newRow,
                        newColumn,
                        transpose: false);
                }
            }
            foreach (ConditionalFormatValueObject threshold in owner
                .Descendants<ConditionalFormatValueObject>()
                .Where(item => string.Equals(item.Type?.InnerText, "formula", StringComparison.OrdinalIgnoreCase))) {
                if (threshold.Val?.Value is string formula && formula.Length > 0) {
                    threshold.Val = TranslateCopiedFormula(
                        formula,
                        oldRow,
                        oldColumn,
                        newRow,
                        newColumn,
                        transpose: false);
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
            foreach (Extension extension in WorksheetRoot.Descendants<Extension>().ToList()) {
                if (!extension.ChildElements.Any()) extension.Remove();
            }
            foreach (ExtensionList extensions in WorksheetRoot.Elements<ExtensionList>().ToList()) {
                if (!extensions.Elements<Extension>().Any()) extensions.Remove();
            }
            foreach (WorksheetExtension extension in WorksheetRoot.Descendants<WorksheetExtension>()
                .Where(extension => string.Equals(
                    extension.Uri?.Value,
                    Office2010ConditionalFormattingExtensionUri,
                    StringComparison.OrdinalIgnoreCase))
                .ToList()) {
                if (!extension.ChildElements.Any()) extension.Remove();
            }
            foreach (WorksheetExtensionList extensions in WorksheetRoot.Elements<WorksheetExtensionList>().ToList()) {
                if (!extensions.Elements<WorksheetExtension>().Any()) extensions.Remove();
            }
        }
    }
}
