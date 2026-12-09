using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Reads a cell's value as Excel caches it for a link: its value text and type, shared and inline strings resolved
        /// to text, and a formula cell's cached result. Both are null for an empty cell.
        /// </summary>
        internal void TryReadCachedCellValue(int row, int column, out string? text, out ExcelCellValueType? type) {
            text = null;
            type = null;
            MaterializeDeferredDataSetImportForReading();
            using Locking.ReadScope read = EnterCellReadLock();
            ExcelGridCell? cell = FindSnapshotCell(row, column, out ExcelStoredCell? compact);
            if (compact is { } stored) {
                if (stored.Value == null) return;
                if (stored.Type is ExcelStoredCellType.SharedString or ExcelStoredCellType.String) {
                    if (TryReadStoredCellText(stored, null, out string storedText)) {
                        text = storedText;
                        type = ExcelCellValueType.String;
                    }
                    return;
                }
                text = stored.Value;
                type = stored.ValueType;
                return;
            }
            if (cell == null) return;
            ExcelCellValueType? cellType = cell.ValueType;
            if (cellType is ExcelCellValueType.SharedString or ExcelCellValueType.InlineString) {
                text = GetCellText(cell);
                type = ExcelCellValueType.String;
                return;
            }
            text = cell.ValueText;
            type = text == null ? null : cellType;
        }

        /// <summary>
        /// Gives formulas that read one cell of external link <paramref name="index"/> the new cached value of that cell.
        /// Returns whether other formulas use the link, so their results need a recalculation.
        /// </summary>
        internal bool RefreshExternalLinkResults(int index, IReadOnlyDictionary<(string Sheet, string Reference), (string? Text, ExcelCellValueType? Type)> values) {
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            Dictionary<uint, string> sharedMasters = SharedFormulaMasters(grid);
            bool other = false;
            bool changed = false;
            foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(grid).ToList()) {
                ExcelGridFormula formula = cell.CellFormula!;
                string text = formula.Text;
                if (text.Length == 0 && formula.SharedIndex is uint shared && sharedMasters.TryGetValue(shared, out string? master)) {
                    // A shared formula member reads a shifted cell; Excel recalculates it.
                    if (ExcelDocument.FormulaReferencesExternalLink(master, index)) other = true;
                    continue;
                }
                if (ExcelDocument.TryParseSingleExternalCellReference(text, out int linked, out string sheetName, out string reference)
                    && linked == index && formula.SharedIndex == null
                    && values.TryGetValue((sheetName, reference), out (string? Text, ExcelCellValueType? Type) value)) {
                    if (cell.InlineString.Exists) cell.InlineString = default;
                    cell.ValueText = value.Text;
                    cell.ValueType = value.Text == null ? null : value.Type switch {
                        ExcelCellValueType.Boolean => ExcelCellValueType.Boolean,
                        ExcelCellValueType.Error => ExcelCellValueType.Error,
                        ExcelCellValueType.String or ExcelCellValueType.SharedString or ExcelCellValueType.InlineString => ExcelCellValueType.String,
                        _ => null
                    };
                    changed = true;
                } else if (ExcelDocument.FormulaReferencesExternalLink(text, index)) {
                    other = true;
                }
            }
            if (changed) CompleteExternalLinkCellEdits();
            return other;
        }

        /// <summary>
        /// Replaces formulas that use external link <paramref name="index"/> by their cached results, and renumbers the
        /// links other formulas use. Returns whether any formula was replaced.
        /// </summary>
        internal bool ConvertExternalLinkFormulasToValues(int index, IReadOnlyDictionary<int, int> renumber) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            Dictionary<uint, string> sharedMasters = SharedFormulaMasters(grid);
            var convertedShared = new HashSet<uint>();
            foreach (KeyValuePair<uint, string> master in sharedMasters) {
                if (ExcelDocument.FormulaReferencesExternalLink(master.Value, index)) convertedShared.Add(master.Key);
            }

            bool converted = false;
            bool changed = false;
            foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(grid).ToList()) {
                ExcelGridFormula formula = cell.CellFormula!;
                string text = formula.Text;
                bool uses = formula.SharedIndex is uint shared && convertedShared.Contains(shared)
                    || ExcelDocument.FormulaReferencesExternalLink(text, index);
                if (uses) {
                    cell.CellFormula = null;
                    if (cell.ValueType == ExcelCellValueType.String) {
                        string value = cell.ValueText ?? string.Empty;
                        cell.ValueText = null;
                        OfficeXmlNode inline = cell.GetOrCreateInlineString();
                        OfficeXmlNode textElement = inline.CreateElement(ns, "t");
                        textElement.SetInnerText(value);
                        if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]))) {
                            textElement.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                        }
                        inline.Append(textElement);
                        cell.ValueType = ExcelCellValueType.InlineString;
                    }
                    converted = true;
                    changed = true;
                } else if (renumber.Count > 0 && text.Length > 0) {
                    string rewritten = ExcelDocument.RenumberExternalLinks(text, renumber);
                    if (!string.Equals(rewritten, text, StringComparison.Ordinal)) {
                        formula.Text = rewritten;
                        changed = true;
                    }
                }
            }
            if (changed) CompleteExternalLinkCellEdits();
            return converted;
        }

        private static Dictionary<uint, string> SharedFormulaMasters(ExcelWorksheetGrid grid) {
            var masters = new Dictionary<uint, string>();
            foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(grid)) {
                ExcelGridFormula formula = cell.CellFormula!;
                if (formula.FormulaType == ExcelFormulaKind.Shared && formula.SharedIndex is uint shared && formula.Text.Length > 0
                    && !masters.ContainsKey(shared)) {
                    masters.Add(shared, formula.Text);
                }
            }
            return masters;
        }

        private void CompleteExternalLinkCellEdits() {
            _hasWorksheetMutations = true;
            MarkRequiresSavePreparation();
            ClearCellTextSharedStringCache();
            _excelDocument.MarkFormulaInputMutation();
        }
    }
}
