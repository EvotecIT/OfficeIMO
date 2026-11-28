using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string Validation2010Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string ValidationFormulaNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
        private const string Validation2010Extension = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}";

        private void RemapShiftedDataValidations(int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetGridRoot;
            OfficeXmlNode standard = worksheet.Child(spreadsheet, "dataValidations");
            if (standard.Exists) RemapValidationGroup(standard, extended: false, firstAffectedRow, rowDelta, lastDeletedRow);

            // Office 2010 stores its active validation records in a known worksheet extension.
            // Other extensions and compatibility branches can carry unrelated payloads with the same element names.
            foreach (OfficeXmlNode extensions in worksheet.Children(spreadsheet, "extLst")) {
                foreach (OfficeXmlNode extension in extensions.Children(spreadsheet, "ext")) {
                    if (!string.Equals(extension.Attribute("uri"), Validation2010Extension, StringComparison.OrdinalIgnoreCase)) continue;
                    OfficeXmlNode group = extension.Child(Validation2010Namespace, "dataValidations");
                    if (group.Exists) RemapValidationGroup(group, extended: true, firstAffectedRow, rowDelta, lastDeletedRow);
                }
            }
        }

        private void RemapValidationGroup(
            OfficeXmlNode validations, bool extended, int firstAffectedRow, int rowDelta, int? lastDeletedRow) {
            string validationNamespace = validations.NamespaceUri;
            uint count = 0U;
            bool removed = false;
            OfficeXmlNode validation = validations.FirstChild;
            while (validation.Exists) {
                OfficeXmlNode next = validation.NextSibling;
                if (validation.Is(validationNamespace, "dataValidation")) {
                    OfficeXmlNode target = extended ? validation.Child(ValidationFormulaNamespace, "sqref") : default;
                    string? references = extended ? target.InnerText : validation.Attribute("sqref");
                    if (references == null || !TryGetReferenceListAnchorRow(references, out int oldAnchorRow)) {
                        count++;
                    } else {
                        string updated = references;
                        if (TryRemapShiftedReferenceListRows(references, firstAffectedRow, rowDelta, lastDeletedRow, out List<string> remapped)) {
                            if (remapped.Count == 0) {
                                validation.Remove();
                                removed = true;
                                validation = next;
                                continue;
                            }
                            updated = string.Join(" ", remapped);
                            if (extended) target.SetInnerText(updated);
                            else validation.SetAttribute("sqref", updated);
                        }
                        if (TryGetReferenceListAnchorRow(updated, out int newAnchorRow)) {
                            int anchorRowDelta = newAnchorRow - oldAnchorRow;
                            int sourceRowDelta = GetRelativeFormulaSourceRowDelta(oldAnchorRow, newAnchorRow, firstAffectedRow, rowDelta, lastDeletedRow);
                            OfficeXmlNode first = validation.Child(validationNamespace, "formula1");
                            OfficeXmlNode second = validation.Child(validationNamespace, "formula2");
                            if (extended) {
                                first = first.Child(ValidationFormulaNamespace, "f");
                                second = second.Child(ValidationFormulaNamespace, "f");
                            }
                            RemapValidationFormula(first, firstAffectedRow, rowDelta, lastDeletedRow, anchorRowDelta, sourceRowDelta);
                            RemapValidationFormula(second, firstAffectedRow, rowDelta, lastDeletedRow, anchorRowDelta, sourceRowDelta);
                        }
                        count++;
                    }
                }
                validation = next;
            }

            if (!removed) return;
            if (count == 0U && validations.FirstChild.IsNone) {
                if (extended) validations.SetUInt32Attribute("count", count);
                validations.Remove();
            } else {
                validations.SetUInt32Attribute("count", count);
            }
        }

        private void RemapValidationFormula(
            OfficeXmlNode formula, int firstAffectedRow, int rowDelta, int? lastDeletedRow, int anchorRowDelta, int sourceRowDelta) {
            if (formula.IsNone) return;
            string text = formula.InnerText;
            if (text.Length == 0) return;
            string updated = RewriteAnchoredFormulaReferences(text, firstAffectedRow, rowDelta, lastDeletedRow, Name, anchorRowDelta,
                relativeReferencesFollowAnchor: false, relativeFormulaSourceRowDelta: sourceRowDelta);
            if (!string.Equals(text, updated, StringComparison.Ordinal)) formula.SetInnerText(updated);
        }
    }
}
