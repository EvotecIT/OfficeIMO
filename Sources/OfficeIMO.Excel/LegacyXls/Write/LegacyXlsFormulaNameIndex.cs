namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed class LegacyXlsFormulaNameIndex {
        private readonly Dictionary<string, uint> _globalNames;
        private readonly Dictionary<string, uint> _localNames;
        private readonly LegacyXlsExternSheetTable _externSheetTable;
        private readonly Dictionary<string, uint> _futureFunctions;
        private readonly bool _allowsAddInFunctions;
        private ExcelStreamingFormulaReferences? _streaming;

        /// <summary>Numbers a sheet without cells that names can belong to, or gives -1; the reference table lists worksheets only.</summary>
        internal Func<string, int>? FindOtherSheet { get; init; }

        internal LegacyXlsFormulaNameIndex(
            Dictionary<string, uint> globalNames,
            Dictionary<string, uint> localNames)
            : this(globalNames, localNames, LegacyXlsExternSheetTable.Empty) {
        }

        internal LegacyXlsFormulaNameIndex(
            Dictionary<string, uint> globalNames,
            Dictionary<string, uint> localNames,
            LegacyXlsExternSheetTable externSheetTable,
            Dictionary<string, uint>? futureFunctions = null,
            bool allowsAddInFunctions = true) {
            _futureFunctions = futureFunctions ?? new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            _allowsAddInFunctions = allowsAddInFunctions;
            _globalNames = globalNames ?? throw new ArgumentNullException(nameof(globalNames));
            _localNames = localNames ?? throw new ArgumentNullException(nameof(localNames));
            _externSheetTable = externSheetTable ?? throw new ArgumentNullException(nameof(externSheetTable));
        }

        internal static LegacyXlsFormulaNameIndex Empty { get; } = new(
            new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase),
            new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase),
            LegacyXlsExternSheetTable.Empty);

        /// <summary>An index for sheets written one at a time: every sheet reference and named function gets the next free position.</summary>
        internal static LegacyXlsFormulaNameIndex CreateStreaming(ExcelStreamingFormulaReferences references) => new(
            new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase),
            new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase)) { _streaming = references };

        /// <summary>Whether sheets are still being written, so that a sheet name can't be checked against them.</summary>
        internal bool IsStreaming => _streaming != null;

        /// <summary>
        /// The same names for conditional formatting and data validation, whose formulas can't refer to external names and so
        /// can't call add-in functions.
        /// </summary>
        internal LegacyXlsFormulaNameIndex WithoutAddInFunctions() =>
            new(_globalNames, _localNames, _externSheetTable, _futureFunctions, allowsAddInFunctions: false) { FindOtherSheet = FindOtherSheet };

        /// <summary>Names of the functions newer than Excel 2003 that the workbook calls, in the order of their name records.</summary>
        internal IEnumerable<string> FutureFunctionNames => _futureFunctions.OrderBy(pair => pair.Value).Select(pair => pair.Key);

        internal bool TryGetFutureFunctionIndex(string storedName, out uint oneBasedNameIndex) {
            if (_streaming == null) return _futureFunctions.TryGetValue(storedName, out oneBasedNameIndex);
            oneBasedNameIndex = _streaming.AddFutureFunction(storedName);
            return true;
        }

        internal bool TryGetAddInFunctionIndex(string name, out ushort externSheetIndex, out uint oneBasedNameIndex) {
            externSheetIndex = 0;
            oneBasedNameIndex = 0;
            if (_streaming != null) {
                if (!Biff.BiffNamedFunctions.IsAddInFunction(name)) return false;
                oneBasedNameIndex = _streaming.AddAddInFunction(name, out externSheetIndex);
                return true;
            }
            return _allowsAddInFunctions && _externSheetTable.TryGetAddInFunctionIndex(name, out externSheetIndex, out oneBasedNameIndex);
        }

        internal bool TryGetNameIndex(string name, int sheetIndex, out uint oneBasedNameIndex) {
            oneBasedNameIndex = 0;
            if (string.IsNullOrWhiteSpace(name)) {
                return false;
            }

            if (sheetIndex >= 0 && _localNames.TryGetValue(CreateLocalKey(sheetIndex, name), out oneBasedNameIndex)) {
                return true;
            }

            return _globalNames.TryGetValue(name, out oneBasedNameIndex);
        }

        /// <summary>Gets a name of the sheet that holds the formula, although the formula states that sheet.</summary>
        internal bool TryGetOwnSheetNameIndex(string sheetName, string name, int formulaSheetIndex, out uint oneBasedNameIndex) {
            oneBasedNameIndex = 0;
            return formulaSheetIndex >= 0
                && SheetNameLookup.IndexOf(_externSheetTable.SheetNames, sheetName) == formulaSheetIndex
                && _localNames.TryGetValue(CreateLocalKey(formulaSheetIndex, name), out oneBasedNameIndex);
        }

        /// <summary>Gets a name that belongs to a sheet of this workbook, for a formula that states the sheet.</summary>
        internal bool TryGetSheetNameIndex(string sheetName, string name, out ushort externSheetIndex, out uint oneBasedNameIndex) {
            externSheetIndex = 0;
            oneBasedNameIndex = 0;
            int sheetIndex = SheetNameLookup.IndexOf(_externSheetTable.SheetNames, sheetName);
            // Conditional formatting and data validation can't hold such a reference either.
            if (sheetIndex < 0 || !_allowsAddInFunctions || !_localNames.TryGetValue(CreateLocalKey(sheetIndex, name), out oneBasedNameIndex)) return false;
            if (_externSheetTable.SheetNameReference is not ushort reference) return _externSheetTable.TryGetSheetIndex(sheetName, out externSheetIndex);
            externSheetIndex = reference;
            return true;
        }

        /// <summary>Gets a name that belongs to a sheet without cells, such as a chart sheet.</summary>
        internal bool TryGetOtherSheetNameIndex(string sheetName, string name, out uint oneBasedNameIndex) {
            oneBasedNameIndex = 0;
            return FindOtherSheet?.Invoke(sheetName) is >= 0 and int index && _localNames.TryGetValue(CreateLocalKey(index, name), out oneBasedNameIndex);
        }

        /// <summary>Gets a name of the workbook for a formula that states a sheet, unless a name of either sheet hides it.</summary>
        internal bool TryGetWorkbookNameIndex(string sheetName, string name, int formulaSheetIndex, out uint oneBasedNameIndex) {
            oneBasedNameIndex = 0;
            int sheetIndex = SheetNameLookup.IndexOf(_externSheetTable.SheetNames, sheetName);
            return sheetIndex >= 0
                && !_localNames.ContainsKey(CreateLocalKey(sheetIndex, name))
                && !_localNames.ContainsKey(CreateLocalKey(formulaSheetIndex, name))
                && _globalNames.TryGetValue(name, out oneBasedNameIndex);
        }

        internal bool TryGetExternSheetIndex(string sheetName, out ushort externSheetIndex) {
            if (_streaming != null) return _streaming.TryAddSheets(sheetName, sheetName, out externSheetIndex);
            return _externSheetTable.TryGetSheetIndex(sheetName, out externSheetIndex);
        }

        internal bool TryGetExternSheetRangeIndex(string firstSheetName, string lastSheetName, out ushort externSheetIndex) {
            if (_streaming != null) return _streaming.TryAddSheets(firstSheetName, lastSheetName, out externSheetIndex);
            return _externSheetTable.TryGetSheetRangeIndex(firstSheetName, lastSheetName, out externSheetIndex);
        }

        internal bool TryGetExternalNameIndex(string target, string name, out ushort externSheetIndex, out uint oneBasedNameIndex) {
            return _externSheetTable.TryGetExternalNameIndex(target, sheetName: null, name, out externSheetIndex, out oneBasedNameIndex);
        }

        internal bool TryGetExternalNameIndex(string target, string? sheetName, string name, out ushort externSheetIndex, out uint oneBasedNameIndex) {
            return _externSheetTable.TryGetExternalNameIndex(target, sheetName, name, out externSheetIndex, out oneBasedNameIndex);
        }

        internal static string CreateLocalKey(int sheetIndex, string name) {
            return sheetIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\0" + name;
        }
    }
}
