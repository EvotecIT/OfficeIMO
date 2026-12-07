using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private void UpdateFormulaReferencesAfterWorksheetRemoval(ExcelPartRef workbook, ExcelPartRef removedWorksheet,
            List<OfficeXmlNode> originalTabs, int removedIndex, bool invalidateDirectReferences) {
            var indexes = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < originalTabs.Count; index++) {
                string? name = originalTabs[index].Attribute("name");
                if (name != null && !indexes.ContainsKey(name)) indexes.Add(name, index);
            }

            bool membershipChanged = false;
            string? removedName = originalTabs[removedIndex].Attribute("name");
            // Native XLSB removal remaps these reference tokens when writing the binary workbook.
            bool rewriteDirectReferences = invalidateDirectReferences && SourceFormat != ExcelFileFormat.Xlsb;
            string Rewrite(ExcelFormulaReferenceCandidate candidate) {
                string? originalQualifier = candidate.Reference.Qualifier;
                if (string.IsNullOrEmpty(originalQualifier)) return candidate.Text;
                if (rewriteDirectReferences
                    && string.Equals(ExcelReference.NormalizeQualifierForComparison(originalQualifier), removedName,
                        StringComparison.OrdinalIgnoreCase)) {
                    membershipChanged = true;
                    return "#REF!";
                }
                if (candidate.HasSpill || !ExcelReference.TryGetThreeDimensionalSheetRange(originalQualifier,
                    out string firstSheet, out string lastSheet)
                    || !indexes.TryGetValue(firstSheet, out int first) || !indexes.TryGetValue(lastSheet, out int last))
                    return candidate.Text;

                int start = Math.Min(first, last), end = Math.Max(first, last);
                if (removedIndex < start || removedIndex > end) return candidate.Text;
                membershipChanged = true;
                if (removedIndex > start && removedIndex < end) return candidate.Text;
                if (start == end) return "#REF!";
                if (removedIndex == start) start++;
                else end--;

                string startName = originalTabs[start].Attribute("name")!;
                string endName = originalTabs[end].Attribute("name")!;
                string qualifier = start == end
                    ? QuoteSheetNameReference(startName) : QuoteSheetRangeReference(startName, endName);
                if (ExcelFormulaReferenceRewriter.TrySplitRepeatedQualifiedEndpoints(candidate.Text,
                    out string firstQualifier, out string firstAddress, out string secondQualifier, out string secondAddress)) {
                    string unquoted = start == end ? startName : startName + ":" + endName;
                    bool canLeaveUnquoted = unquoted.All(character => char.IsLetterOrDigit(character) || character is '_' or '.' or ':');
                    string firstReplacement = canLeaveUnquoted && firstQualifier[0] != '\'' ? unquoted : qualifier;
                    string secondReplacement = canLeaveUnquoted && secondQualifier[0] != '\'' ? unquoted : qualifier;
                    return firstReplacement + "!" + firstAddress + ":" + secondReplacement + "!" + secondAddress;
                }
                string reference = candidate.Reference.ToString(ExcelReferenceStyle.A1);
                return qualifier + "!" + reference.Substring(reference.LastIndexOf('!') + 1);
            }

            string RewriteFormula(string text) => text.IndexOf('!') >= 0
                ? ExcelFormulaReferenceRewriter.RewriteReferences(text, Rewrite) : text;

            OfficeXmlNode definedNames = workbook.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
            foreach (OfficeXmlNode name in definedNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName")) {
                uint? localSheetId = name.UInt32Attribute("localSheetId");
                if (localSheetId == (uint)removedIndex) continue;
                // The chart-data cleanup still needs the old marker to release its sheet and row cache.
                if (localSheetId == null && name.BooleanAttribute("hidden") == true
                    && string.Equals(name.Attribute("name"), ChartDataOwnerDefinedName, StringComparison.OrdinalIgnoreCase)) continue;
                string text = name.InnerText;
                string rewritten = RewriteFormula(text);
                if (text != rewritten) name.SetInnerText(rewritten);
            }

            foreach (ExcelPartRef part in ExcelPartRef.WorksheetParts(this)) {
                if (part == removedWorksheet) continue;
                ExcelSheet sheet = GetWorksheetForPart(part);
                bool changed = false;
                foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(sheet.GetOrCreateSheetData())) {
                    if (formula.Text is not string text) continue;
                    string rewritten = RewriteFormula(text);
                    if (text == rewritten) continue;
                    formula.Text = rewritten;
                    formula.CalculateCell = true;
                    changed = true;
                }
                if (changed) sheet.SaveWorksheetMetadata();
            }

            if (membershipChanged) MarkFormulaInputMutation();
        }
    }
}
