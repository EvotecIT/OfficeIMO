using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private void UpdateSheetSpansAfterWorksheetRemoval(ExcelPartRef workbook, ExcelPartRef removedWorksheet,
            List<OfficeXmlNode> originalTabs, int removedIndex) {
            var indexes = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < originalTabs.Count; index++) {
                string? name = originalTabs[index].Attribute("name");
                if (name != null && !indexes.ContainsKey(name)) indexes.Add(name, index);
            }

            bool membershipChanged = false;
            string Rewrite(ExcelFormulaReferenceCandidate candidate) {
                if (candidate.HasSpill || !ExcelReference.TryGetThreeDimensionalSheetRange(candidate.Reference.Qualifier,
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
                int addressStart = candidate.Text.LastIndexOf('!') + 1;
                return qualifier + "!" + candidate.Text.Substring(addressStart);
            }

            string RewriteFormula(string text) => text.IndexOf('!') >= 0 && text.IndexOf(':') >= 0
                ? ExcelFormulaReferenceRewriter.RewriteReferences(text, Rewrite) : text;

            OfficeXmlNode definedNames = workbook.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
            foreach (OfficeXmlNode name in definedNames.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName")) {
                if (name.UInt32Attribute("localSheetId") == (uint)removedIndex) continue;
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
