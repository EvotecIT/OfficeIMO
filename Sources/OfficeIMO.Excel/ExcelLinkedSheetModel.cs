using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A sheet of a linked workbook as formulas read it: the cells and values the link stores. It holds no formulas and
    /// takes no changes.
    /// </summary>
    internal sealed class ExcelLinkedSheetModel : ExcelFormulaSheetModel {
        private readonly Dictionary<(int Row, int Column), (string? Text, ExcelCellValueType? Type)> _cells = new();
        private readonly List<(int Row, int Column)> _unread = new();
        private int _rows, _columns;

        internal ExcelLinkedSheetModel(int link, int position, string name) {
            Name = "[" + link.ToString(CultureInfo.InvariantCulture) + "]" + name;
            PartUri = new Uri("/linked/" + link.ToString(CultureInfo.InvariantCulture) + "/" + position.ToString(CultureInfo.InvariantCulture), UriKind.Relative);
        }

        /// <summary>The name formulas use, such as <c>[1]Sheet1</c>.</summary>
        internal string Name { get; }

        internal override Uri PartUri { get; }

        internal void Add(int row, int column, string? text, string? type) {
            _cells[(row, column)] = (text, type switch {
                "b" => ExcelCellValueType.Boolean,
                "e" => ExcelCellValueType.Error,
                "str" or "s" or "inlineStr" => ExcelCellValueType.String,
                _ => null
            });
            if (text == null) _unread.Add((row, column));
            if (row > _rows) _rows = row;
            if (column > _columns) _columns = column;
        }

        /// <summary>
        /// Whether the link stores what a reference reads. Like Excel, a sheet the link has read has an empty cell wherever the
        /// link stores none. Links written here leave out the cells of ranges above
        /// <see cref="ExcelDocument.MaximumListedExternalCells"/>, so those are not read as empty. Nor is a cell the link lists
        /// without a value: a formula written here added it after the last refresh. Excel doesn't list empty cells.
        /// </summary>
        internal bool Covers(int top, int left, int bottom, int right) {
            long area = (long)(bottom - top + 1) * (right - left + 1);
            if (!WasRead || area > ExcelDocument.MaximumListedExternalCells) return false;
            if (_unread.Count <= area) {
                foreach ((int row, int column) in _unread)
                    if (row >= top && row <= bottom && column >= left && column <= right) return false;
                return true;
            }
            for (int row = top; row <= bottom; row++)
                for (int column = left; column <= right; column++)
                    if (_cells.TryGetValue((row, column), out var cell) && cell.Text == null) return false;
            return true;
        }

        /// <summary>
        /// Whether the link has read this sheet. It hasn't when it keeps no data for the sheet, when its last refresh could not
        /// find the sheet, or when it only lists cells without values, as a new link does.
        /// </summary>
        internal bool WasRead { get; set; }

        internal ExcelSheet.FormulaArgumentValue Read(int row, int column) {
            if (!_cells.TryGetValue((row, column), out var cell) || cell.Text == null) return new(null, null, sourceCellKind: ExcelCellDataKind.Blank);
            string? text = cell.Text;
            switch (cell.Type) {
                case ExcelCellValueType.Boolean:
                    bool value = IsTrue(text);
                    return new(value ? 1 : 0, value ? "1" : "0", isBoolean: true, sourceCellKind: ExcelCellDataKind.Boolean);
                case ExcelCellValueType.Error:
                    return ExcelSheet.FormulaArgumentValue.Error(text ?? "#VALUE!");
                case null when OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number):
                    return ExcelSheet.FormulaArgumentValue.FromNumber(number, sourceCellKind: ExcelCellDataKind.Number);
                default:
                    return new(null, Utilities.ExcelSanitizer.DecodeXString(text ?? string.Empty), sourceCellKind: ExcelCellDataKind.Text);
            }
        }

        private static bool IsTrue(string? text) => text == "1" || string.Equals(text, "true", StringComparison.OrdinalIgnoreCase);

        internal override ExcelCellData ReadValue(int row, int column) {
            ExcelSheet.FormulaArgumentValue value = Read(row, column);
            return value.IsError ? new ExcelCellData(ExcelCellDataKind.Error, value.Text, cachedText: value.Text)
                : value.IsBoolean ? new ExcelCellData(ExcelCellDataKind.Boolean, value.Number != 0D, cachedText: value.Text)
                : value.Number is double number ? new ExcelCellData(ExcelCellDataKind.Number, number, cachedText: value.Text)
                : value.Text != null ? new ExcelCellData(ExcelCellDataKind.Text, value.Text, cachedText: value.Text)
                : new ExcelCellData(ExcelCellDataKind.Blank, null);
        }

        internal override bool TryReadPlainValue(int row, int column, out ExcelSheet.FormulaArgumentValue value) {
            value = Read(row, column);
            return true;
        }

        internal override (int Rows, int Columns) MeasureContent() => (_rows, _columns);

        internal override ExcelFormulaCellRecord? Find(int row, int column) => null;

        internal override ExcelFormulaCellRecord GetOrCreate(int row, int column) =>
            throw new InvalidOperationException("The stored values of a linked workbook cannot be changed by a formula.");

        internal override void RemoveIfEmpty(ExcelFormulaCellRecord cell) { }

        internal override IEnumerable<ExcelFormulaCellRecord> FormulaCells() => Array.Empty<ExcelFormulaCellRecord>();

        internal override IEnumerable<ExcelFormulaCellRecord> Cells() => Array.Empty<ExcelFormulaCellRecord>();

        internal override IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> EffectiveCoordinates() =>
            new Dictionary<ExcelFormulaCell, (int Row, int Column)>();

        internal override IEnumerable<string> MergedRanges() => Array.Empty<string>();

        internal override IReadOnlyList<ExcelFormulaTable> Tables() => Array.Empty<ExcelFormulaTable>();

        internal override bool HasTableHeaders => false;

        internal override bool IsTableHeader(int top, int left, int bottom, int right) => false;

        internal override bool HasPivotTables => false;
    }

    /// <summary>The workbooks a workbook links, as formulas read them: their sheets and names by the text formulas use.</summary>
    internal sealed class ExcelLinkedWorkbooks {
        private readonly Dictionary<string, ExcelLinkedSheetModel> _sheets = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _names = new(StringComparer.OrdinalIgnoreCase);

        internal bool IsEmpty => _sheets.Count == 0;

        internal bool TryGetSheet(string name, out ExcelLinkedSheetModel sheet) => _sheets.TryGetValue(name, out sheet!);

        /// <summary>What a name of a linked workbook refers to, written as a formula here refers to it.</summary>
        internal bool TryGetName(string qualifier, string name, out string reference) => _names.TryGetValue(qualifier + "!" + name, out reference!);

        internal void Add(int link, OfficeXmlNode root) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode book = root.Child(ns, "externalBook");
            if (book.IsNone) return;
            var sheets = new List<ExcelLinkedSheetModel>();
            var empty = new List<ExcelLinkedSheetModel>();
            bool read = false;
            foreach (OfficeXmlNode sheetName in book.Child(ns, "sheetNames").Children(ns, "sheetName")) {
                sheets.Add(new ExcelLinkedSheetModel(link, sheets.Count, sheetName.Attribute("val") ?? string.Empty));
                _sheets[sheets[sheets.Count - 1].Name] = sheets[sheets.Count - 1];
            }
            foreach (OfficeXmlNode sheetData in book.Child(ns, "sheetDataSet").Children(ns, "sheetData")) {
                int id = sheetData.Int32Attribute("sheetId") ?? -1;
                if (id < 0 || id >= sheets.Count) continue;
                bool listed = false, valued = false;
                foreach (OfficeXmlNode row in sheetData.Children(ns, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(ns, "cell")) {
                        if (cell.Attribute("r") is { } reference && ExcelA1.TryParseCellReferenceFast(reference, out int r, out int c)) {
                            string? value = cell.ChildText(ns, "v");
                            sheets[id].Add(r, c, value, cell.Attribute("t"));
                            listed = true;
                            valued |= value != null;
                        }
                    }
                }
                if (sheetData.BooleanAttribute("refreshError") == true) continue;
                sheets[id].WasRead = valued;
                read |= valued;
                if (!listed) empty.Add(sheets[id]);
            }
            // Excel stores a sheet without any cell for an empty one.
            foreach (ExcelLinkedSheetModel sheet in empty) sheet.WasRead = read;

            string workbook = "[" + link.ToString(CultureInfo.InvariantCulture) + "]";
            foreach (OfficeXmlNode definedName in book.Child(ns, "definedNames").Children(ns, "definedName")) {
                string target = (definedName.Attribute("refersTo") ?? string.Empty).TrimStart('=').Trim();
                // Only a name for one range of cells reads stored values; the link holds no others.
                if (definedName.Attribute("name") is not { Length: > 0 } name || !ExcelReference.TryParse(target, out ExcelReference? reference)
                    || reference!.Qualifier is not { Length: > 0 }) continue;
                int separator = target.LastIndexOf('!');
                string targetSheet = target.Substring(0, separator).Trim('\'');
                string scope = definedName.Int32Attribute("sheetId") is int scoped && scoped >= 0 && scoped < sheets.Count ? sheets[scoped].Name : workbook;
                _names[scope + "!" + name] = "'" + workbook + targetSheet + "'" + target.Substring(separator);
            }
        }
    }

    public partial class ExcelDocument {
        private ExcelLinkedWorkbooks? _linkedWorkbooks;
        private long _linkedWorkbooksVersion;

        /// <summary>The values stored with the workbook's external links, read again after the workbook changes.</summary>
        internal ExcelLinkedWorkbooks LinkedWorkbooks {
            get {
                long version = CaptureFormulaInputMutationVersion();
                if (_linkedWorkbooks is { } known && _linkedWorkbooksVersion == version) return known;
                var linked = new ExcelLinkedWorkbooks();
                if (_deferredWorkbook is { } workbook && _deferredPackageBytes is { } bytes) ReadLinkedWorkbooks(linked, workbook, bytes);
                else foreach ((int index, ExcelPartRef part) in ExternalLinkParts()) {
                    if (part.Exists) linked.Add(index, part.Root);
                }
                _linkedWorkbooksVersion = version;
                return _linkedWorkbooks = linked;
            }
        }

        /// <summary>Forgets the stored values of external links, after a change to the links themselves.</summary>
        private void ForgetLinkedWorkbooks() => _linkedWorkbooks = null;

        // The package stays closed: a calculation keeps the model it started with.
        private static void ReadLinkedWorkbooks(ExcelLinkedWorkbooks linked, ExcelDeferredWorkbook workbook, byte[] bytes) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            using var source = OpenSnapshot(bytes);
            using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
            int index = 0;
            foreach (OfficeXmlNode reference in ReadRoot(package, workbook.WorkbookPartName).Child(ns, "externalReferences").Children(ns, "externalReference")) {
                index++;
                string? id = reference.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (id == null || package.FindRelationship(workbook.WorkbookPartName, id) is not { IsExternal: false, TargetPartName: { } part }
                    || !package.PartExists(part)) continue;
                linked.Add(index, ReadRoot(package, part));
            }
        }

        private static OfficeXmlNode ReadRoot(OfficeOpcPackage package, string partName) {
            using OfficePooledBytes content = package.ReadPart(partName);
            byte[] copy = new byte[content.Length];
            Buffer.BlockCopy(content.Array, 0, copy, 0, copy.Length);
            OfficeXmlTree tree = OfficeXmlTree.Parse(copy, copy.Length, new OfficeXmlNamespaces.Table());
            return new OfficeXmlNode(tree, tree.Root);
        }
    }

    public partial class ExcelSheet {
        private readonly ExcelLinkedSheetModel? _linkedSheet;

        /// <summary>A sheet of a linked workbook, for formulas that read its stored values.</summary>
        private ExcelSheet(ExcelDocument document, ExcelLinkedSheetModel linkedSheet) {
            _excelDocument = document;
            _linkedSheet = linkedSheet;
        }

        /// <summary>Whether the cells can be read: always in this workbook, and when the link stores them in another one.</summary>
        private bool CanReadCells(int top, int left, int bottom, int right) => _linkedSheet?.Covers(top, left, bottom, right) ?? true;
    }
}
