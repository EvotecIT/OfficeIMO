namespace OfficeIMO.Excel {
    /// <summary>
    /// Planner for SharedStrings to avoid DOM mutations during parallel compute.
    /// Collects distinct strings concurrently, applies them under document lock,
    /// and fixes up prepared cell values to reference shared string indices.
    /// </summary>
    internal sealed class SharedStringPlanner {
        private Dictionary<string, int>? _finalIndex;

        public static string Note(string? s) {
            // Clamp and strip illegal XML control characters defensively
            return Utilities.ExcelSanitizer.SanitizeString(s);
        }

        /// <summary>
        /// Apply collected strings to the document's SharedStringTable and build final index mapping.
        /// Must be called inside a serialized apply stage (under document write lock).
        /// </summary>
        public void ApplyTo(
            (int Row, int Col, string Val, ExcelCellValueType Type)[] prepared,
            ExcelDocument doc) {
            HashSet<string>? distinct = null;
            for (int i = 0; i < prepared.Length; i++) {
                if (prepared[i].Type != ExcelCellValueType.SharedString) {
                    continue;
                }

                distinct ??= new HashSet<string>(StringComparer.Ordinal);
                distinct.Add(prepared[i].Val);
            }

            if (distinct == null || distinct.Count == 0) {
                _finalIndex = new Dictionary<string, int>(0);
                return;
            }

            _finalIndex = doc.GetSharedStringIndices(distinct, assumeDistinct: true);
        }

        /// <summary>
        /// Fixes a prepared cell tuple in-place, replacing SharedString text with its index.
        /// </summary>
        public void Fixup(ref (int Row, int Col, string Val, ExcelCellValueType Type) prepared) {
            if (_finalIndex is null) return;
            if (prepared.Type != ExcelCellValueType.SharedString) return;

            // prepared.Val.Text currently holds the raw string; replace with index text
            var text = prepared.Val;
            if (_finalIndex.TryGetValue(text, out int idx)) {
                prepared.Val = SharedStringIndexText.Get(idx);
            } else {
                // Fallback: if not found (shouldn't happen), keep as string cell
                var sanitized = Utilities.ExcelSanitizer.SanitizeString(text);
                prepared.Val = Utilities.ExcelSanitizer.EncodeXString(sanitized);
                prepared.Type = ExcelCellValueType.String;
            }
        }

        /// <summary>
        /// Applies planner to document and fixes all prepared cells.
        /// Must be called inside serialized apply stage.
        /// </summary>
        public void ApplyAndFixup((int Row, int Col, string Val, ExcelCellValueType Type)[] prepared, ExcelDocument doc) {
            ApplyTo(prepared, doc);
            for (int i = 0; i < prepared.Length; i++) {
                Fixup(ref prepared[i]);
            }
        }
    }
}
