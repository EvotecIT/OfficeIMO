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
            // Held across the cache check too: a write clears the cache, so no result from before it can be stored after it.
            using Locking.ReadScope read = EnterCellReadLock();
            // Text-mutating paths must clear this cache before rendered cell text changes.
            bool canUseCache = !_hasWorksheetMutations;
            if (canUseCache && TryGetFindFirstCache(text, out string? cachedAddress)) {
                return cachedAddress;
            }

            var grid = GetOrCreateSheetData();
            var sharedStringCache = BuildCellTextSharedStringSnapshot();
            var sharedStringMatches = sharedStringCache.FindIndexesContaining(text, StringComparison.OrdinalIgnoreCase);
            foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(grid)) {
                if (cell.ValueType == ExcelCellValueType.SharedString
                    && TryParseCellTextSharedStringIndex(cell.ValueText ?? cell.Cell?.Markup.InnerText, out int sharedStringIndex)) {
                    if (sharedStringMatches == null || !sharedStringMatches.Contains(sharedStringIndex)) continue;
                } else if (GetCellText(cell, sharedStringCache).IndexOf(text, StringComparison.OrdinalIgnoreCase) < 0) {
                    continue;
                }

                string? address = cell.Reference;
                SetFindFirstCacheIfAllowed(address);
                return address;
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
        /// Replaces every match of <paramref name="text"/> with <paramref name="replacement"/> in the sheet's text cells.
        /// Numbers, dates, Booleans and formulas are not changed.
        /// </summary>
        /// <param name="text">Text to find.</param>
        /// <param name="replacement">Replacement text; in regular-expression mode it may refer to captured groups.</param>
        /// <param name="options">Matching settings. The default matches ordinally, ignoring case, anywhere in a word.</param>
        /// <returns>The number of matches replaced.</returns>
        public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
            OfficeTextSearch.ValidateSearchText(text, nameof(text));
            ArgumentNullException.ThrowIfNull(replacement);
            bool regularExpression = OfficeTextSearch.IsRegularExpression(options);
            int count = 0;
            WriteLock(() => {
                MaterializeDeferredDataSetImportIfNeeded();
                var sd = GetOrCreateSheetData();
                if (sd == null) return;

                var sharedStringCache = BuildCellTextSharedStringSnapshot();
                IEnumerable<int>? sharedStringCandidates = regularExpression
                    ? Enumerable.Range(0, sharedStringCache.Count)
                    : sharedStringCache.FindIndexesContaining(text, StringComparison.OrdinalIgnoreCase);
                var replacements = new List<(ExcelGridCell Cell, int TextIndex, int Matches)>();
                var distinctReplacementTexts = new List<string>();
                var distinctReplacementLookup = new Dictionary<string, int>(StringComparer.Ordinal);
                Dictionary<int, (int TextIndex, int Matches)>? sharedStringReplacements = null;
                if (sharedStringCandidates != null) {
                    sharedStringReplacements = new Dictionary<int, (int TextIndex, int Matches)>();
                    foreach (int sharedStringIndex in sharedStringCandidates) {
                        string? current = sharedStringCache.Get(sharedStringIndex);
                        if (string.IsNullOrEmpty(current)) {
                            continue;
                        }

                        int matches = 0;
                        string replaced = OfficeTextSearch.Replace(current!, text, replacement, options, ref matches);
                        if (matches == 0) continue;
                        int replacementTextIndex = GetOrAddReplacementTextIndex(
                            replaced,
                            distinctReplacementTexts,
                            distinctReplacementLookup,
                            nameof(replacement));
                        sharedStringReplacements[sharedStringIndex] = (replacementTextIndex, matches);
                    }
                }

                foreach (var row in sd.Rows) {
                    foreach (var cell in row.Cells()) {
                        if (TryGetSharedStringCellIndex(cell, out int sharedStringIndex)) {
                            if (sharedStringReplacements != null
                                && sharedStringReplacements.TryGetValue(sharedStringIndex, out var shared)) {
                                replacements.Add((cell, shared.TextIndex, shared.Matches));
                            }
                            continue;
                        }

                        if (!TryGetReplaceableCellText(cell, out string? current) || string.IsNullOrEmpty(current)) continue;
                        int matches = 0;
                        string replaced = OfficeTextSearch.Replace(current!, text, replacement, options, ref matches);
                        if (matches == 0) continue;
                        int replacementTextIndex = GetOrAddReplacementTextIndex(
                            replaced,
                            distinctReplacementTexts,
                            distinctReplacementLookup,
                            nameof(replacement));
                        replacements.Add((cell, replacementTextIndex, matches));
                    }
                }
                if (replacements.Count > 0) {
                    var replacementIndexes = _excelDocument.GetSharedStringIndexArray(distinctReplacementTexts, assumeDistinct: true);
                    foreach (var item in replacements) {
                        string replacementText = distinctReplacementTexts[item.TextIndex];
                        SetExistingCellSharedStringValue(item.Cell, replacementText, replacementIndexes[item.TextIndex]);
                        count += item.Matches;
                    }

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

        private static bool TryGetSharedStringCellIndex(ExcelGridCell cell, out int index) {
            index = 0;
            return cell.ValueType == ExcelCellValueType.SharedString
                && TryParseCellTextSharedStringIndex(cell.ValueText ?? cell.Markup.InnerText, out index);
        }

        private static bool TryGetReplaceableCellText(ExcelGridCell cell, out string? text) {
            var dataType = cell.ValueType;
            if (dataType == ExcelCellValueType.InlineString
                || dataType == ExcelCellValueType.String) {
                text = cell.ValueType == ExcelCellValueType.InlineString
                    ? ExtractReplaceableInlineString(cell)
                    : Utilities.ExcelSanitizer.DecodeXString(cell.ValueText ?? string.Empty);
                return true;
            }

            if (cell.InlineString.Exists) {
                text = ExtractReplaceableInlineString(cell);
                return true;
            }

            text = null;
            return false;
        }

        private static string ExtractReplaceableInlineString(ExcelGridCell cell) => ReadInlineCellText(cell.InlineString);
    }
}

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Replaces every match of <paramref name="text"/> with <paramref name="replacement"/> in the text cells of every worksheet.
        /// </summary>
        /// <param name="text">Text to find.</param>
        /// <param name="replacement">Replacement text; in regular-expression mode it may refer to captured groups.</param>
        /// <param name="options">Matching settings. The default matches ordinally, ignoring case, anywhere in a word.</param>
        /// <returns>The number of matches replaced across the workbook.</returns>
        public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
            OfficeTextSearch.ValidateSearchText(text, nameof(text));
            ArgumentNullException.ThrowIfNull(replacement);
            int count = 0;
            foreach (ExcelSheet sheet in Sheets) count += sheet.ReplaceAll(text, replacement, options);
            return count;
        }
    }
}
