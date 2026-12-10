using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Worksheet formulas and cached results stored in the owned grid.</summary>
    public partial class ExcelSheet {
        private GridFormulaSheetModel? _gridFormulaModel;

        internal ExcelFormulaSheetModel GridFormulaModel => _gridFormulaModel ??= new GridFormulaSheetModel(this);

        /// <summary>A handle to an owned cell of this sheet.</summary>
        internal ExcelFormulaCell WrapFormulaCell(ExcelGridCell cell) => new(new GridFormulaCellRecord(this, cell));

        /// <summary>Gets the owned cell behind a handle, attaching the worksheet if needed.</summary>
        private ExcelGridCell GridCell(ExcelFormulaCell handle) {
            if (handle.Record is GridFormulaCellRecord record) return record.Cell;
            if (!handle.Record!.TryGetPosition(out int row, out int column)) throw new InvalidOperationException("The formula cell has no position.");
            _excelDocument.OpenDeferredPackage("Rich formula error on worksheet '" + Name + "'");
            ExcelSheet sheet = _excelDocument.FindSheetForFormulas(Name) ?? this;
            return sheet.GetCell(row, column);
        }

        private bool TryWriteRichFormulaError(ExcelFormulaCell handle, string? error, DynamicArrayPlan? spillPlan = null) =>
            (error == "#CALC!" || error == "#SPILL!") && TryWriteRichFormulaError(GridCell(handle), error, spillPlan);

        /// <summary>The effective coordinates of the given rows' cells, for a structural edit's bounded element list.</summary>
        internal IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> BuildEffectiveCellCoordinates(IEnumerable<ExcelGridRow>? rows, IEnumerable<ExcelGridCell>? cells) {
            var coordinates = new Dictionary<ExcelFormulaCell, (int Row, int Column)>();
            uint previousRow = 0U;
            rows ??= GetOrCreateSheetData()?.Rows ?? Enumerable.Empty<ExcelGridRow>();
            ILookup<ExcelGridRow?, ExcelGridCell>? cellsByRow = cells?.ToLookup(cell => cell.Row);
            foreach (ExcelGridRow row in rows) {
                uint effectiveRow = GetEffectiveRowIndex(row, previousRow);
                int previousColumn = 0;
                foreach (ExcelGridCell cell in cellsByRow == null ? row.Cells() : cellsByRow[row]) {
                    int effectiveColumn = previousColumn + 1;
                    if (ExcelA1.TryParseCellReferenceFast(cell.Reference, out int explicitRow, out int explicitColumn)) {
                        coordinates[WrapFormulaCell(cell)] = (explicitRow, explicitColumn);
                        effectiveColumn = explicitColumn;
                    } else if (effectiveRow <= (uint)ExcelA1.MaxRows && effectiveColumn <= ExcelA1.MaxColumns) {
                        coordinates[WrapFormulaCell(cell)] = (checked((int)effectiveRow), effectiveColumn);
                    }
                    previousColumn = effectiveColumn;
                }
                previousRow = effectiveRow;
            }
            return coordinates;
        }

        private sealed class GridFormulaCellRecord : ExcelFormulaCellRecord {
            private readonly ExcelSheet _sheet;
            internal readonly ExcelGridCell Cell;

            internal GridFormulaCellRecord(ExcelSheet sheet, ExcelGridCell cell) {
                _sheet = sheet;
                Cell = cell;
            }

            private ExcelGridFormula? Formula => ExcelWorksheetScan.FindFormula(Cell);

            internal override object Identity => Cell;
            // Reads go to the f node directly; only edits need the wrapper.
            private OfficeXmlNode FormulaMarkup => Cell.Markup.Child(OfficeXmlNamespaces.SpreadsheetML, "f");

            internal override bool HasFormula => FormulaMarkup.Exists;
            internal override string? FormulaText => FormulaMarkup is { Exists: true } formula ? formula.InnerText : null;

            internal override ExcelFormulaKind FormulaKind =>
                FormulaMarkup is { Exists: true } formula ? ExcelGridFormula.ReadFormulaType(formula) ?? ExcelFormulaKind.Normal : ExcelFormulaKind.Normal;

            internal override uint? SharedIndex => FormulaMarkup is { Exists: true } formula ? ExcelGridFormula.ReadSharedIndex(formula) : null;
            internal override string? FormulaReference => FormulaMarkup is { Exists: true } formula ? formula.Attribute("ref") : null;
            internal override bool? CalculateCell => FormulaMarkup is { Exists: true } formula ? ExcelGridFormula.ReadBoolean(formula, "ca") : null;
            internal override string? Reference => Cell.Reference;
            internal override string? ValueText => Cell.ValueText;

            internal override ExcelCellValueType? ValueType => Cell.ValueType;

            internal override uint? ValueMetaIndex => Cell.ValueMetadataIndex;
            internal override uint? CellMetaIndex => Cell.CellMetadataIndex;
            internal override bool HasCellMetaIndex => Cell.CellMetadataIndex != null;
            internal override uint? StyleIndex => Cell.StyleIndex;
            internal override bool HasInlineString => Cell.InlineString.Exists;
            internal override bool HasChildren => Cell.Markup.FirstChild.Exists;

            internal override string InlineText => ReadInlineCellText(Cell.InlineString);

            internal override bool TryGetPosition(out int row, out int column) => _sheet.TryGetEffectiveCellCoordinates(Cell, out row, out column);

            internal override string? ResolveRichValueError(string? fallback) => _sheet.ResolveRichValueError(Cell, fallback);

            /// <summary>
            /// Adds the markup a recalculation writes into this cell when it has none yet: the value element and its
            /// text, the value type and the formula's calculate flag.
            /// </summary>
            internal void CountCachedResultMarkup(OfficeXmlTree tree, ref int nodes, ref int attributes) {
                OfficeXmlNode cell = Cell.Markup;
                if (cell.Tree != tree) return;
                if (cell.Child(OfficeXmlNamespaces.SpreadsheetML, "v").IsNone) nodes += 2;
                if (!cell.HasAttribute("t")) attributes += tree.AttributeSlotsForAppend(cell.Node);
                OfficeXmlNode formula = FormulaMarkup;
                if (formula.Exists && !formula.HasAttribute("ca")) attributes += tree.AttributeSlotsForAppend(formula.Node);
            }

            internal override void SetCalculateCell(bool? calculate) {
                // The flag lives on the f element, which is edited in place rather than through a formula wrapper.
                OfficeXmlNode formula = FormulaMarkup;
                if (formula.IsNone) return;
                bool? current = ExcelGridFormula.ReadBoolean(formula, "ca");
                if (current == calculate && (calculate.HasValue || current == null)) return;
                formula.SetBooleanAttribute("ca", calculate);
            }

            internal override void SetValue(string? text, ExcelCellValueType? type) {
                if (Cell.ValueText != text) Cell.ValueText = text;
                if (Cell.ValueType != type) Cell.ValueType = type;
            }

            internal override void ClearInlineString() {
                if (Cell.InlineString.Exists) Cell.InlineString = default;
            }

            internal override void ClearValueMetaIndex() {
                if (Cell.ValueMetadataIndex != null) ClearCellValueMetadataAttribute(Cell);
            }

            internal override void SetFormulaReference(string reference) => Formula!.Reference = reference;

            internal override void SetOwnFormula(string text) {
                ExcelGridFormula formula = Formula!;
                formula.Text = text;
                formula.FormulaType = null;
                formula.SharedIndex = null;
                formula.Reference = null;
                formula.CalculateCell = true;
            }
        }

        private sealed class GridFormulaSheetModel : ExcelFormulaSheetModel {
            private readonly ExcelSheet _sheet;

            internal GridFormulaSheetModel(ExcelSheet sheet) => _sheet = sheet;

            private ExcelFormulaCellRecord? Wrap(ExcelGridCell? cell) => cell == null ? null : new GridFormulaCellRecord(_sheet, cell);

            internal override Uri PartUri => _sheet.BoundWorksheetMetadataPart.Uri;

            // A stored cell never holds a formula, so the lookup leaves it where it is.
            internal override ExcelFormulaCellRecord? Find(int row, int column) => Wrap(_sheet.TryGetDomCell(row, column));

            internal override ExcelFormulaCellRecord GetOrCreate(int row, int column) => new GridFormulaCellRecord(_sheet, _sheet.GetCell(row, column));

            internal override void RemoveIfEmpty(ExcelFormulaCellRecord cell) {
                ExcelGridCell element = ((GridFormulaCellRecord)cell).Cell;
                if (element.StyleIndex == null && !element.Markup.FirstChild.Exists) element.Remove();
            }

            internal override IEnumerable<ExcelFormulaCellRecord> FormulaCells() {
                foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(_sheet.GetOrCreateSheetData())) yield return new GridFormulaCellRecord(_sheet, cell);
            }

            // A stored formula is a plain <f>text</f>, so only markup cells can hold an array, data-table or shared one.
            internal override IEnumerable<ExcelFormulaCellRecord> TypedFormulaCandidates() {
                foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCellsBesideStoredFormulas(_sheet.GetOrCreateSheetData())) {
                    yield return new GridFormulaCellRecord(_sheet, cell);
                }
            }

            internal override IEnumerable<ExcelFormulaCellRecord> Cells() {
                foreach (ExcelGridCell cell in ExcelWorksheetScan.Cells(_sheet.GetOrCreateSheetData())) yield return new GridFormulaCellRecord(_sheet, cell);
            }

            internal override IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> EffectiveCoordinates() =>
                _sheet.BuildEffectiveCellCoordinates(null, null);

            internal override IEnumerable<string> MergedRanges() => _sheet.ReadFormulaMergedRanges();

            internal override IReadOnlyList<ExcelFormulaTable> Tables() => _sheet.ReadAttachedFormulaTables();

            internal override bool HasTableHeaders => _sheet.HasTableDefinitions;

            internal override bool IsTableHeader(int top, int left, int bottom, int right) => _sheet.RangeContainsTableHeader(top, left, bottom, right);

            internal override bool HasPivotTables => _sheet.HasFormulaPivotTables;

            internal override ExcelCellData ReadValue(int row, int column) => _sheet.GetCellValueSnapshot(row, column);

            internal override bool TryReadPlainValue(int row, int column, out double? number, out string? text) {
                number = null;
                text = null;
                ExcelGridCell? cell = _sheet.ProbeCell(row, column, out ExcelGridRow? storedRow, out int storedIndex);
                if (storedRow != null) {
                    if (!_sheet.TryResolveStoredPlainNumberCell(storedRow.CompactCellAt(storedIndex), out FormulaArgumentValue stored)) return false;
                    number = stored.Number;
                    text = stored.Text;
                    return true;
                }
                if (cell == null) return false;
                string? value = cell.ValueText;
                if (cell.ValueType == null || cell.ValueType.Value == ExcelCellValueType.Number) {
                    if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)) return false;
                    number = parsed;
                    text = value;
                    return true;
                }
                if (cell.ValueType.Value != ExcelCellValueType.SharedString
                    || string.IsNullOrEmpty(value) || !TryParseCellTextSharedStringIndex(value!, out int index)) return false;
                text = _sheet.BuildCellTextSharedStringSnapshot().Get(index) ?? string.Empty;
                return true;
            }
        }

    }
}
