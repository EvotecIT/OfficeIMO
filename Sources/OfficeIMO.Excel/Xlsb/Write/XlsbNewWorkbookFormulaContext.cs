using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.LegacyXls.Write;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Encodes cell formulas of a newly generated workbook against its defined names and self-reference table.</summary>
/// <remarks>
/// The generated BrtExternSheet keeps the defined-name layout: entry 0 is the workbook, entry 1 is #REF!, entry 2 + n
/// is sheet n, and multi-sheet ranges are appended after the sheets in first-use order.
/// </remarks>
internal sealed class XlsbNewWorkbookFormulaContext : IXlsbFormulaEncodingContext {
    private readonly ExcelDocument _document;
    private readonly IReadOnlyList<ExcelSheet> _sheets;
    private readonly Dictionary<ushort, ushort> _mapped = new();
    private readonly List<(int First, int Last)> _ranges = new();
    private readonly List<string> _addedFutureFunctions = new();
    private LegacyXlsExternSheetTable? _links;
    private LegacyXlsFormulaNameIndex? _names;
    private XlsbTableReferenceIndex? _tables;
    private readonly IReadOnlyCollection<string>? _leftOutTableSheets;
    private readonly IEnumerable<XlsbDefinedNameSource> _leftOutNames;

    /// <param name="document">The workbook being written.</param>
    /// <param name="sheets">Its worksheets, in output order.</param>
    /// <param name="names">The defined names the save keeps, in the order of their records.</param>
    /// <param name="leftOutTableSheets">Names of worksheets whose tables the save leaves out; formulas can't name those tables.</param>
    /// <param name="leftOutNames">Defined names the save leaves out; a formula that means one of them is left out too.</param>
    internal XlsbNewWorkbookFormulaContext(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, IReadOnlyList<XlsbDefinedNameSource> names,
        IReadOnlyCollection<string>? leftOutTableSheets = null, IEnumerable<XlsbDefinedNameSource>? leftOutNames = null) {
        _document = document;
        _sheets = sheets;
        Names = names;
        _leftOutTableSheets = leftOutTableSheets;
        _leftOutNames = leftOutNames ?? Array.Empty<XlsbDefinedNameSource>();
    }

    /// <summary>The index of a worksheet's own name that the save leaves out, so formulas don't pick up a workbook name with the same spelling.</summary>
    internal const uint LeftOutName = 0U;

    internal IReadOnlyList<XlsbDefinedNameSource> Names { get; }

    /// <summary>Multi-sheet ranges referenced by encoded formulas, appended after the per-sheet entries.</summary>
    internal IReadOnlyList<(int First, int Last)> SheetRanges => _ranges;

    /// <summary>True once an encoded formula refers to the self-reference table.</summary>
    internal bool UsesExternalSheets => _mapped.Count != 0;

    /// <summary>
    /// Future-function names that encoded formulas call but the workbook doesn't define. The workbook writes
    /// them after its planned names (<see cref="XlsbDefinedNameWriter.CountPlannedRecords"/>), in this order.
    /// </summary>
    internal IReadOnlyList<string> AddedFutureFunctions => _addedFutureFunctions;

    public bool TryEncode(string text, string sheetName, out byte[] payload, out string? reason, bool arrayFormula = false, byte resultClass = 0) {
        _links ??= CreateSheetReferences();
        _names ??= CreateNameIndex();
        int sheetIndex = -1;
        for (int index = 0; index < _sheets.Count; index++) {
            if (string.Equals(_sheets[index].Name, sheetName, StringComparison.Ordinal)) { sheetIndex = index; break; }
        }
        _tables ??= XlsbTableReferenceIndex.Create(_leftOutTableSheets is { Count: > 0 } leftOut
            ? _sheets.Where(sheet => !leftOut.Contains(sheet.Name)) : _sheets);
        try {
            return XlsbFormulaEncoder.TryEncode(text, _names, sheetIndex, MapReference, out payload, out reason, arrayFormula, resultClass,
                ResolveFutureFunction, _tables);
        } catch (ExternalWorkbookReferenceException) {
            // Only formulas that reach another workbook need the external-link writer; local formulas still encode.
            payload = Array.Empty<byte>();
            reason = "New XLSB files can't write references to other workbooks yet.";
            return false;
        }
    }

    // Only references between the workbook's own sheets are taken from this table. The package writer reports the links to
    // other workbooks, so what the shared table says about them is not collected a second time.
    private LegacyXlsExternSheetTable CreateSheetReferences() {
        using (ExcelBinaryWriteLoss.BeginProbe(_document, xlsb: true)) return LegacyXlsExternSheetTable.Create(_document, _sheets);
    }

    private uint? ResolveFutureFunction(string name) {
        for (int index = 0; index < Names.Count; index++) {
            if (Names[index].Scope == uint.MaxValue && string.Equals(Names[index].Name, name, StringComparison.OrdinalIgnoreCase)) return (uint)(index + 1);
        }
        int added = _addedFutureFunctions.IndexOf(name);
        if (added < 0) {
            added = _addedFutureFunctions.Count;
            _addedFutureFunctions.Add(name);
        }
        return checked((uint)(XlsbDefinedNameWriter.CountPlannedRecords(Names, _sheets) + added + 1));
    }

    public XlsbWriteCell RebindSourceCell(XlsbWriteCell cell) => cell;

    public byte[] RebindSourceFormula(byte[] payload) => payload;

    // BrtName records follow the order of the names, so a name's one-based index is its position.
    private LegacyXlsFormulaNameIndex CreateNameIndex() {
        var global = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
        var local = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
        uint id = 0;
        foreach (XlsbDefinedNameSource name in Names) {
            id++;
            if (name.Scope != uint.MaxValue) local[LegacyXlsFormulaNameIndex.CreateLocalKey((int)name.Scope, name.Name)] = id;
            else global[name.Name] = id;
        }
        foreach (XlsbDefinedNameSource name in _leftOutNames) {
            if (name.Scope != uint.MaxValue) local[LegacyXlsFormulaNameIndex.CreateLocalKey((int)name.Scope, name.Name)] = LeftOutName;
        }
        return new LegacyXlsFormulaNameIndex(global, local, _links!);
    }

    private ushort MapReference(ushort generated) {
        if (_mapped.TryGetValue(generated, out ushort mapped)) return mapped;
        byte[] table = _links!.Payload;
        int offset = 2 + generated * 6;
        if (offset > table.Length - 6) throw new InvalidDataException("Invalid generated XLSB reference index.");
        int supportingLink = table[offset] | table[offset + 1] << 8;
        int first = table[offset + 2] | table[offset + 3] << 8;
        int last = table[offset + 4] | table[offset + 5] << 8;
        if (supportingLink != 0) throw new ExternalWorkbookReferenceException();
        if (first >= _sheets.Count || last >= _sheets.Count) {
            throw new InvalidDataException("Invalid generated self-reference.");
        }
        if (first == last) {
            mapped = checked((ushort)(2 + first));
        } else {
            int range = _ranges.IndexOf((first, last));
            if (range < 0) { range = _ranges.Count; _ranges.Add((first, last)); }
            mapped = checked((ushort)(2 + _sheets.Count + range));
        }
        _mapped.Add(generated, mapped);
        return mapped;
    }

    private sealed class ExternalWorkbookReferenceException : Exception { }
}

/// <summary>Encodes edited cell formulas for the native XLSB writers.</summary>
internal interface IXlsbFormulaEncodingContext {
    /// <remarks>resultClass is the operand class the formula result takes (ExcelNativeFormulaOperandTypes), or 0 for the
    /// cell default: value class, or array class for array formulas.</remarks>
    bool TryEncode(string text, string sheetName, out byte[] payload, out string? reason, bool arrayFormula = false, byte resultClass = 0);

    XlsbWriteCell RebindSourceCell(XlsbWriteCell cell);

    byte[] RebindSourceFormula(byte[] payload);
}
