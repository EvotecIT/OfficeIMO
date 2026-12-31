using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private void UpdateSheetNameReferences(string oldSheetName, string newSheetName) {
            if (string.IsNullOrWhiteSpace(oldSheetName) || string.IsNullOrWhiteSpace(newSheetName)
                || string.Equals(oldSheetName, newSheetName, StringComparison.Ordinal)) return;

            var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
                [oldSheetName] = newSheetName
            };
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            OfficeXmlNode definedNames = workbook.Root.Child(spreadsheet, "definedNames");
            if (ExcelPackageReferenceNormalizer.RewriteFormulas(definedNames, names)) workbook.SaveRoot();

            ExcelPartRef[] worksheets = ExcelPartRef.WorksheetParts(this).ToArray();
            foreach (ExcelPartRef part in worksheets) {
                ExcelSheet sheet = GetWorksheetForPart(part);
                UpdateWorksheetReferences(sheet, oldSheetName, newSheetName, names);
            }
            foreach (ExcelPartRef part in worksheets) {
                foreach (ExcelPartRef table in part.PartsOfKind(ExcelPartKind.Table)) {
                    if (ExcelPackageReferenceNormalizer.RewriteFormulas(table.Root, names)) table.SaveRoot();
                }
            }

            var drawings = worksheets.Concat(ExcelPartRef.ChartsheetParts(this))
                .Select(part => part.Drawings).Where(part => part.Exists).Distinct();
            foreach (ExcelPartRef drawing in drawings) {
                foreach (ExcelPartRef chart in drawing.PartsOfKind(ExcelPartKind.Chart)) {
                    bool changed = ExcelPackageReferenceNormalizer.RewriteFormulas(chart.Root, names);
                    changed |= RenamePivotSourceSheet(chart.Root, oldSheetName, newSheetName);
                    if (changed) chart.SaveRoot();
                }
                foreach (ExcelPartRef chart in drawing.PartsOfKind(ExcelPartKind.ExtendedChart)) {
                    if (ExcelPackageReferenceNormalizer.RewriteFormulas(chart.Root, names)) chart.SaveRoot();
                }
            }

            foreach (PivotXml.PivotCacheDefinition pivot in ReadBoundPivotCacheDefinitions()) {
                var source = pivot.CacheSource?.WorksheetSource;
                if (source == null || !string.Equals(source.Sheet, oldSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                source.Sheet = newSheetName;
                pivot.Save();
            }
        }

        private static bool RenamePivotSourceSheet(OfficeXmlNode chartSpace, string oldSheetName, string newSheetName) {
            OfficeXmlNode name = chartSpace.Child(OfficeXmlNamespaces.Chart, "pivotSource").Child(OfficeXmlNamespaces.Chart, "name");
            string source = name.Exists ? name.InnerText : string.Empty;
            int workbookEnd = source.StartsWith("[", StringComparison.Ordinal) ? source.IndexOf(']') : -1;
            int sheetEnd = source.LastIndexOf('!');
            if (workbookEnd < 0 || sheetEnd <= workbookEnd
                || !string.Equals(source.Substring(workbookEnd + 1, sheetEnd - workbookEnd - 1), oldSheetName, StringComparison.OrdinalIgnoreCase)) return false;
            name.SetInnerText(source.Substring(0, workbookEnd + 1) + newSheetName + source.Substring(sheetEnd));
            return true;
        }

        private void UpdateWorksheetReferences(ExcelSheet sheet, string oldSheetName, string newSheetName,
            IReadOnlyDictionary<string, string> names) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            bool changed = false;
            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(sheet.GetOrCreateSheetData())) {
                string? text = formula.Text;
                if (string.IsNullOrEmpty(text)) continue;
                string updated = ReplaceSheetNameReferences(text!, names);
                if (updated == text) continue;
                formula.Text = updated;
                changed = true;
            }

            changed |= ExcelPackageReferenceNormalizer.RewriteFormulas(worksheet, names);
            OfficeXmlNode hyperlinks = worksheet.Child(spreadsheet, "hyperlinks");
            foreach (OfficeXmlNode hyperlink in hyperlinks.Children(spreadsheet, "hyperlink")) {
                string? location = hyperlink.Attribute("location");
                if (string.IsNullOrEmpty(location)) continue;
                string updated = ReplaceSheetNameReferences(location!, names);
                if (updated == location) continue;
                hyperlink.SetAttribute("location", updated);
                UpdateInternalHyperlinkDisplayText(sheet, hyperlink.Attribute("ref"), oldSheetName, newSheetName);
                changed = true;
            }

            foreach (OfficeXmlNode source in ExcelSheet.DataConsolidationCollections(worksheet).SelectMany(static sources => ExcelSheet.CompatibleRangeChildren(sources, "dataRef"))) {
                // One with a relationship names a sheet of another workbook.
                if (!string.IsNullOrWhiteSpace(source.Attribute(OfficeXmlNamespaces.Relationships, "id"))
                    || !string.Equals(source.Attribute("sheet"), oldSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                source.SetAttribute("sheet", newSheetName);
                changed = true;
            }

            if (changed) sheet.SaveWorksheetMetadata();
        }

        private void UpdateInternalHyperlinkDisplayText(ExcelSheet sheet, string? cellReference,
            string oldSheetName, string newSheetName) {
            if (string.IsNullOrEmpty(cellReference)
                || !ExcelA1.TryParseCellReferenceFast(cellReference!, out int row, out int column)) return;
            ExcelGridCell? cell = sheet.TryGetExistingCell(row, column);
            if (cell == null) return;

            string currentText = sheet.GetCellText(cell);
            string? replacement = null;
            if (string.Equals(currentText, oldSheetName, StringComparison.OrdinalIgnoreCase)) {
                replacement = newSheetName;
            } else if (string.Equals(currentText, $"← {oldSheetName}", StringComparison.OrdinalIgnoreCase)) {
                replacement = $"← {newSheetName}";
            }

            if (replacement != null && !string.Equals(currentText, replacement, StringComparison.Ordinal)) {
                SetCellText(cell, replacement);
            }
        }

        internal static string ReplaceSheetNameReferences(string text, string oldSheetName, string newSheetName) {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(oldSheetName) || string.IsNullOrEmpty(newSheetName)) {
                return text;
            }

            return ReplaceSheetNameReferences(text, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
                [oldSheetName] = newSheetName
            });
        }

        internal static string ReplaceSheetNameReferences(string text, IReadOnlyDictionary<string, string> sheetNameMap,
            bool normalizeMappedNames = false) {
            if (string.IsNullOrEmpty(text) || sheetNameMap.Count == 0) {
                return text;
            }

            var builder = new StringBuilder(text.Length + 16);
            bool changed = false;
            bool inStringLiteral = false;

            for (int i = 0; i < text.Length;) {
                char ch = text[i];

                if (ch == '"') {
                    builder.Append(ch);
                    if (inStringLiteral && i + 1 < text.Length && text[i + 1] == '"') {
                        builder.Append('"');
                        i += 2;
                        continue;
                    }

                    inStringLiteral = !inStringLiteral;
                    i++;
                    continue;
                }

                if (!inStringLiteral && TryRewriteSheetReferenceAt(text, i, sheetNameMap, normalizeMappedNames, out string? replacement, out int consumed)) {
                    builder.Append(replacement);
                    i += consumed;
                    changed = true;
                    continue;
                }

                if (!inStringLiteral && ch == '\'') {
                    int end = FindQuotedTokenEnd(text, i);
                    if (end > i && end + 1 < text.Length && text[end + 1] is '!' or ':') {
                        // A double quote in an unchanged sheet qualifier is part of its name.
                        builder.Append(text, i, end - i + 1);
                        i = end + 1;
                        continue;
                    }
                }

                builder.Append(ch);
                i++;
            }

            return changed ? builder.ToString() : text;
        }

        private static bool TryRewriteSheetReferenceAt(
            string text,
            int startIndex,
            IReadOnlyDictionary<string, string> sheetNameMap,
            bool normalizeMappedNames,
            out string? replacement,
            out int consumed) {
            replacement = null;
            consumed = 0;

            if (!TryReadSheetToken(text, startIndex, out string? firstSheetName, out int afterFirstToken, out bool firstExternal)) {
                return false;
            }

            if (afterFirstToken < text.Length && text[afterFirstToken] == ':'
                && TryReadSheetToken(text, afterFirstToken + 1, out string? secondSheetName, out int afterSecondToken, out bool secondExternal)
                && afterSecondToken < text.Length
                && text[afterSecondToken] == '!'
                && (!firstExternal || sheetNameMap.ContainsKey(firstSheetName!))
                && (!secondExternal || sheetNameMap.ContainsKey(secondSheetName!))) {
                string rewrittenFirst = ResolveMappedSheetName(firstSheetName!, sheetNameMap, normalizeMappedNames, out bool firstChanged);
                string rewrittenSecond = ResolveMappedSheetName(secondSheetName!, sheetNameMap, normalizeMappedNames, out bool secondChanged);
                if (!firstChanged && !secondChanged) {
                    return false;
                }

                replacement = QuoteSheetRangeReference(rewrittenFirst, rewrittenSecond) + "!";
                consumed = afterSecondToken - startIndex + 1;
                return true;
            }

            if (afterFirstToken >= text.Length || text[afterFirstToken] != '!' ||
                (firstExternal && !sheetNameMap.ContainsKey(firstSheetName!))) {
                return false;
            }

            // Imported formats may allow ':' or ']' inside an internal sheet
            // name. An explicit whole-token map resolves that ambiguity.
            if (!sheetNameMap.ContainsKey(firstSheetName!) &&
                TrySplitQuotedThreeDimensionalSheetRange(firstSheetName!, out string? firstRangeSheet, out string? secondRangeSheet)) {
                string rewrittenFirst = ResolveMappedSheetName(firstRangeSheet!, sheetNameMap, normalizeMappedNames, out bool firstChanged);
                string rewrittenSecond = ResolveMappedSheetName(secondRangeSheet!, sheetNameMap, normalizeMappedNames, out bool secondChanged);
                if (!firstChanged && !secondChanged) {
                    return false;
                }

                replacement = QuoteSheetRangeReference(rewrittenFirst, rewrittenSecond) + "!";
                consumed = afterFirstToken - startIndex + 1;
                return true;
            }

            string rewritten = ResolveMappedSheetName(firstSheetName!, sheetNameMap, normalizeMappedNames, out bool changed);
            if (!changed) {
                return false;
            }

            replacement = QuoteSheetNameReference(rewritten) + "!";
            consumed = afterFirstToken - startIndex + 1;
            return true;
        }

        private static bool TrySplitQuotedThreeDimensionalSheetRange(string sheetToken, out string? firstSheetName, out string? secondSheetName) {
            firstSheetName = null;
            secondSheetName = null;
            int separator = sheetToken.IndexOf(':');
            if (separator <= 0 || separator >= sheetToken.Length - 1) {
                return false;
            }

            firstSheetName = sheetToken.Substring(0, separator);
            secondSheetName = sheetToken.Substring(separator + 1);
            return !IsExternalSheetToken(firstSheetName) && !IsExternalSheetToken(secondSheetName);
        }

        private static bool TryReadSheetToken(
            string text,
            int startIndex,
            out string? sheetName,
            out int afterToken,
            out bool isExternal) {
            sheetName = null;
            afterToken = startIndex;
            isExternal = false;

            if (startIndex < 0 || startIndex >= text.Length) {
                return false;
            }

            if (text[startIndex] == '\'') {
                int closingQuote = FindQuotedTokenEnd(text, startIndex);
                if (closingQuote <= startIndex) {
                    return false;
                }

                string quotedName = text.Substring(startIndex + 1, closingQuote - startIndex - 1).Replace("''", "'");
                sheetName = quotedName;
                afterToken = closingQuote + 1;
                isExternal = IsExternalSheetToken(quotedName);
                return true;
            }

            if (!IsBareSheetReferenceBoundary(text, startIndex)) {
                return false;
            }

            int index = startIndex;
            while (index < text.Length && IsBareSheetNameCharacter(text[index])) {
                index++;
            }

            if (index == startIndex) {
                return false;
            }

            sheetName = text.Substring(startIndex, index - startIndex);
            afterToken = index;
            isExternal = IsExternalSheetToken(sheetName);
            return true;
        }

        private static string ResolveMappedSheetName(string sheetName, IReadOnlyDictionary<string, string> sheetNameMap,
            bool normalizeMappedNames, out bool changed) {
            if (sheetNameMap.TryGetValue(sheetName, out string? mapped) && !string.IsNullOrEmpty(mapped)) {
                changed = normalizeMappedNames || !string.Equals(sheetName, mapped, StringComparison.Ordinal);
                return mapped!;
            }

            changed = false;
            return sheetName;
        }

        private static string QuoteSheetNameReference(string sheetName) {
            return $"'{EscapeSheetName(sheetName)}'";
        }

        private static string QuoteSheetRangeReference(string firstSheetName, string secondSheetName) {
            return $"'{EscapeSheetName(firstSheetName)}:{EscapeSheetName(secondSheetName)}'";
        }

        private static bool IsExternalSheetToken(string sheetToken) {
            return !string.IsNullOrEmpty(sheetToken) && sheetToken.IndexOf(']') >= 0;
        }

        private void SetCellText(ExcelGridCell cell, string text) {
            CoerceValueHelper.ValidateSharedStringLength(text, nameof(text));
            int index = GetSharedStringIndex(text);
            cell.InlineString = default;
            cell.ValueText = SharedStringIndexText.Get(index);
            cell.ValueType = ExcelCellValueType.SharedString;
        }

        private static int FindQuotedTokenEnd(string text, int startIndex) {
            for (int i = startIndex + 1; i < text.Length; i++) {
                if (text[i] != '\'') {
                    continue;
                }

                if (i + 1 < text.Length && text[i + 1] == '\'') {
                    i++;
                    continue;
                }

                return i;
            }

            return -1;
        }

        private static bool IsBareSheetReferenceBoundary(string text, int startIndex) {
            if (startIndex == 0) {
                return true;
            }

            char previous = text[startIndex - 1];
            if (char.IsLetterOrDigit(previous) || previous == '_' || previous == '.' || previous == '\'' || previous == ']') {
                return false;
            }

            return true;
        }

        private static bool IsBareSheetNameCharacter(char value) {
            return char.IsLetterOrDigit(value) || value == '_' || value == '.';
        }
    }
}
