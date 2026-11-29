using DocumentFormat.OpenXml.Spreadsheet;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // -------- Find/Replace --------

        /// <summary>
        /// Finds the first cell text that contains the specified value. Returns the A1 address or null.
        /// Searches values rendered as text (shared strings, inline strings, numbers as invariant strings).
        /// </summary>
        public string? FindFirst(string text) {
            if (string.IsNullOrEmpty(text)) return null;
            MaterializeDeferredDataSetImportIfNeeded();
            // Text-mutating paths must clear this cache before rendered cell text changes.
            bool canUseCache = !_hasWorksheetMutations;
            if (canUseCache && TryGetFindFirstCache(text, out string? cachedAddress)) {
                return cachedAddress;
            }

            var ws = WorksheetRoot;
            var sd = ws.GetFirstChild<SheetData>();
            if (sd == null) {
                SetFindFirstCacheIfAllowed(null);
                return null;
            }

            var sharedStringCache = BuildCellTextSharedStringSnapshot();
            var sharedStringMatches = sharedStringCache.FindIndexesContaining(text, StringComparison.OrdinalIgnoreCase);
            foreach (var row in sd.Elements<Row>()) {
                foreach (var cell in row.Elements<Cell>()) {
                    if (TryGetSharedStringCellIndex(cell, out int sharedStringIndex)) {
                        if (sharedStringMatches != null && sharedStringMatches.Contains(sharedStringIndex)) {
                            string? address = cell.CellReference?.Value;
                            SetFindFirstCacheIfAllowed(address);
                            return address;
                        }

                        continue;
                    }

                    var t = GetCellText(cell);
                    if (!string.IsNullOrEmpty(t) && t.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0) {
                        string? address = cell.CellReference?.Value;
                        SetFindFirstCacheIfAllowed(address);
                        return address;
                    }
                }
            }

            SetFindFirstCacheIfAllowed(null);
            return null;

            void SetFindFirstCacheIfAllowed(string? address) {
                if (canUseCache) {
                    SetFindFirstCache(text, address);
                }
            }
        }

        /// <summary>
        /// Replaces all occurrences of <paramref name="oldText"/> with <paramref name="newText"/> in string cells.
        /// Returns the number of replacements performed.
        /// </summary>
        public int ReplaceAll(string oldText, string newText) {
            if (string.IsNullOrEmpty(oldText)) return 0;
            int count = 0;
            WriteLock(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                var ws = WorksheetRoot;
                var sd = ws.GetFirstChild<SheetData>();
                if (sd == null) return;

                var sharedStringCache = BuildCellTextSharedStringSnapshot();
                var sharedStringMatches = sharedStringCache.FindIndexesContaining(oldText, StringComparison.OrdinalIgnoreCase);
                int replacementCapacity = sharedStringMatches?.Count ?? 0;
                var replacements = replacementCapacity > 0
                    ? new List<(Cell Cell, int TextIndex)>(replacementCapacity)
                    : new List<(Cell Cell, int TextIndex)>();
                var distinctReplacementTexts = replacementCapacity > 0
                    ? new List<string>(replacementCapacity)
                    : new List<string>();
                var distinctReplacementLookup = replacementCapacity > 0
                    ? new Dictionary<string, int>(replacementCapacity, StringComparer.Ordinal)
                    : new Dictionary<string, int>(StringComparer.Ordinal);
                Dictionary<int, int>? sharedStringReplacementIndexes = null;
                if (sharedStringMatches != null) {
                    sharedStringReplacementIndexes = new Dictionary<int, int>(sharedStringMatches.Count);
                    foreach (int sharedStringIndex in sharedStringMatches) {
                        string? current = sharedStringCache.Get(sharedStringIndex);
                        if (string.IsNullOrEmpty(current)) {
                            continue;
                        }

                        string replaced = ReplaceIgnoreCase(current!, oldText, newText);
                        int replacementTextIndex = GetOrAddReplacementTextIndex(
                            replaced,
                            distinctReplacementTexts,
                            distinctReplacementLookup,
                            nameof(newText));
                        sharedStringReplacementIndexes.Add(sharedStringIndex, replacementTextIndex);
                    }
                }

                foreach (var row in sd.Elements<Row>()) {
                    foreach (var cell in row.Elements<Cell>()) {
                        string? current;
                        bool currentContainsOldText;
                        if (TryGetSharedStringCellIndex(cell, out int sharedStringIndex)) {
                            if (sharedStringReplacementIndexes == null
                                || !sharedStringReplacementIndexes.TryGetValue(sharedStringIndex, out int replacementTextIndex)) {
                                continue;
                            }

                            replacements.Add((cell, replacementTextIndex));
                            continue;
                        } else {
                            if (!TryGetReplaceableCellText(cell, out current)) {
                                continue;
                            }

                            currentContainsOldText = !string.IsNullOrEmpty(current)
                                && current!.IndexOf(oldText, StringComparison.OrdinalIgnoreCase) >= 0;
                        }

                        if (string.IsNullOrEmpty(current)) continue;
                        string currentText = current!;
                        if (currentContainsOldText) {
                            var replaced = ReplaceIgnoreCase(currentText, oldText, newText);
                            int replacementTextIndex = GetOrAddReplacementTextIndex(
                                replaced,
                                distinctReplacementTexts,
                                distinctReplacementLookup,
                                nameof(newText));

                            replacements.Add((cell, replacementTextIndex));
                        }
                    }
                }
                if (replacements.Count > 0) {
                    var replacementIndexes = _excelDocument.GetSharedStringIndexArray(distinctReplacementTexts, assumeDistinct: true);
                    foreach (var replacement in replacements) {
                        string replacementText = distinctReplacementTexts[replacement.TextIndex];
                        SetExistingCellSharedStringValue(replacement.Cell, replacementText, replacementIndexes[replacement.TextIndex]);
                    }

                    count = replacements.Count;
                    ClearHeaderCache();
                }
            });
            return count;
        }

        private static int GetOrAddReplacementTextIndex(
            string replaced,
            List<string> distinctReplacementTexts,
            Dictionary<string, int> distinctReplacementLookup,
            string paramName) {
            if (!distinctReplacementLookup.TryGetValue(replaced, out int replacementTextIndex)) {
                CoerceValueHelper.ValidateSharedStringLength(replaced, paramName);
                replacementTextIndex = distinctReplacementTexts.Count;
                distinctReplacementTexts.Add(replaced);
                distinctReplacementLookup.Add(replaced, replacementTextIndex);
            }

            return replacementTextIndex;
        }

        private static bool TryGetSharedStringCellIndex(Cell cell, out int index) {
            index = 0;
            return cell.DataType?.Value == DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString
                && TryParseCellTextSharedStringIndex(cell.CellValue?.InnerText ?? cell.InnerText, out index);
        }

        private static bool TryGetReplaceableCellText(Cell cell, out string? text) {
            var dataType = cell.DataType?.Value;
            if (dataType == DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString
                || dataType == DocumentFormat.OpenXml.Spreadsheet.CellValues.String) {
                text = cell.DataType?.Value == DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString
                    ? ExtractReplaceableInlineString(cell)
                    : Utilities.ExcelSanitizer.DecodeXString(cell.CellValue?.InnerText ?? string.Empty);
                return true;
            }

            if (cell.InlineString != null) {
                text = ExtractReplaceableInlineString(cell);
                return true;
            }

            text = null;
            return false;
        }

        private static string ExtractReplaceableInlineString(Cell cell) {
            var inline = cell.InlineString;
            if (inline == null) {
                return string.Empty;
            }

            if (inline.Text != null) {
                return Utilities.ExcelSanitizer.DecodeXString(inline.Text.Text ?? string.Empty);
            }

            string? first = null;
            StringBuilder? builder = null;
            foreach (var run in inline.Elements<Run>()) {
                string value = Utilities.ExcelSanitizer.DecodeXString(run.Text?.Text ?? string.Empty);
                if (builder != null) {
                    builder.Append(value);
                } else if (first == null) {
                    first = value;
                } else {
                    builder = new StringBuilder(first.Length + value.Length);
                    builder.Append(first);
                    builder.Append(value);
                }
            }

            return builder?.ToString() ?? first ?? string.Empty;
        }

        private static string ReplaceIgnoreCase(string input, string oldValue, string newValue) {
            if (string.IsNullOrEmpty(input) || string.IsNullOrEmpty(oldValue)) return input;
            int prev = 0;
            var sb = new StringBuilder(input.Length);
            while (true) {
                int idx = input.IndexOf(oldValue, prev, StringComparison.OrdinalIgnoreCase);
                if (idx < 0) break;
                sb.Append(input, prev, idx - prev);
                sb.Append(newValue);
                prev = idx + oldValue.Length;
            }
            sb.Append(input, prev, input.Length - prev);
            return sb.ToString();
        }
    }
}
