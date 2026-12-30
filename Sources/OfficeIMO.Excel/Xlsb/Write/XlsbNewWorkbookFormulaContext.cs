using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Biff12;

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
    private readonly List<(int Link, int First, int Last)> _ranges = new();
    private readonly XlsbExternalReferences _otherWorkbooks;
    private readonly List<string> _addedFutureFunctions = new();
    private readonly Dictionary<string, int> _futureFunctionIndices = new(StringComparer.OrdinalIgnoreCase);
    private LegacyXlsExternSheetTable? _links;
    private LegacyXlsFormulaNameIndex? _names;
    private XlsbTableReferenceIndex? _tables;
    private readonly IReadOnlyCollection<string>? _leftOutTableSheets;
    private readonly IEnumerable<XlsbDefinedNameSource> _leftOutNames;
    private readonly XlsbTabOrder _tabs;

    /// <param name="document">The workbook being written.</param>
    /// <param name="sheets">Its worksheets, in output order.</param>
    /// <param name="tabs">Its tabs, which number the chart sheets.</param>
    /// <param name="names">The defined names the save keeps, in the order of their records.</param>
    /// <param name="links">The links to other workbooks that the save writes.</param>
    /// <param name="leftOutTableSheets">Names of worksheets whose tables the save leaves out; formulas can't name those tables.</param>
    /// <param name="leftOutNames">Defined names the save leaves out; a formula that means one of them is left out too.</param>
    internal XlsbNewWorkbookFormulaContext(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, XlsbTabOrder tabs, IReadOnlyList<XlsbDefinedNameSource> names,
        XlsbExternalLinkTable links, IReadOnlyCollection<string>? leftOutTableSheets = null, IEnumerable<XlsbDefinedNameSource>? leftOutNames = null) {
        _document = document;
        _sheets = sheets;
        _tabs = tabs;
        Names = names;
        _leftOutTableSheets = leftOutTableSheets;
        _leftOutNames = leftOutNames ?? Array.Empty<XlsbDefinedNameSource>();
        ExternalLinks = links;
        // Supporting link 0 is this workbook, and the links to others follow it.
        _otherWorkbooks = new XlsbExternalReferences(links, (link, first, last) => ReferTo(link.Position + 1, first, last));
    }

    /// <summary>The index of a worksheet's own name that the save leaves out, so formulas don't pick up a workbook name with the same spelling.</summary>
    internal const uint LeftOutName = 0U;

    internal IReadOnlyList<XlsbDefinedNameSource> Names { get; }

    internal XlsbExternalLinkTable ExternalLinks { get; }

    /// <summary>The workbook relationships of the written links, once their parts have names.</summary>
    internal IReadOnlyList<string> ExternalLinkIds { get; set; } = Array.Empty<string>();

    /// <summary>Multi-sheet ranges and sheets of other workbooks that encoded formulas refer to, appended after the per-sheet entries.</summary>
    internal IReadOnlyList<(int Link, int First, int Last)> SheetRanges => _ranges;

    /// <summary>True once an encoded formula refers to the self-reference table.</summary>
    internal bool UsesExternalSheets => _mapped.Count + _ranges.Count != 0;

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
        // The name of a chart sheet sees the other names of that sheet first, like a name of a worksheet.
        if (sheetIndex < 0) sheetIndex = _tabs.FindChartSheet(sheetName);
        _tables ??= XlsbTableReferenceIndex.Create(_leftOutTableSheets is { Count: > 0 } leftOut
            ? _sheets.Where(sheet => !leftOut.Contains(sheet.Name)) : _sheets);
        return XlsbFormulaEncoder.TryEncode(text, _names, sheetIndex, MapReference, out payload, out reason, arrayFormula, resultClass,
            ResolveFutureFunction, _tables, _otherWorkbooks);
    }

    // Only references between the workbook's own sheets are taken from this table. XlsbExternalLinkTable answers for other
    // workbooks, so what the shared table says about them is not collected.
    private LegacyXlsExternSheetTable CreateSheetReferences() {
        using (ExcelBinaryWriteLoss.BeginProbe(_document, xlsb: true)) return LegacyXlsExternSheetTable.Create(_document, _sheets);
    }

    private uint? ResolveFutureFunction(string name) {
        for (int index = 0; index < Names.Count; index++) {
            if (Names[index].Scope == uint.MaxValue && string.Equals(Names[index].Name, name, StringComparison.OrdinalIgnoreCase)) return (uint)(index + 1);
        }
        if (!CanDeclare(name, _document, _leftOutNames)) return null;
        if (!_futureFunctionIndices.TryGetValue(name, out int added)) {
            added = _addedFutureFunctions.Count;
            _addedFutureFunctions.Add(name);
            _futureFunctionIndices.Add(name, added);
        }
        return checked((uint)(XlsbDefinedNameWriter.CountPlannedRecords(Names, _sheets) + added + 1));
    }

    /// <summary>
    /// Whether a formula can add a name for what it calls. A function the workbook doesn't define may be one of its VBA project,
    /// whose names have another form, or a defined name that the save leaves out.
    /// </summary>
    internal static bool CanDeclare(string name, ExcelDocument document, IEnumerable<XlsbDefinedNameSource> leftOutNames) =>
        !XlsbFutureFunctions.IsUndefinedFunctionName(name)
            || !document.HasVbaProject && !leftOutNames.Any(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase));

    public bool MatchesSource(string? source, string? current) => string.Equals(source, current, StringComparison.Ordinal);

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
        return new LegacyXlsFormulaNameIndex(global, local, _links!) { FindOtherSheet = _tabs.FindChartSheet };
    }

    private ushort MapReference(ushort generated) {
        if (_mapped.TryGetValue(generated, out ushort mapped)) return mapped;
        byte[] table = _links!.Payload;
        int offset = 2 + generated * 6;
        if (offset > table.Length - 6) throw new InvalidDataException("Invalid generated XLSB reference index.");
        int supportingLink = table[offset] | table[offset + 1] << 8;
        int first = table[offset + 2] | table[offset + 3] << 8;
        int last = table[offset + 4] | table[offset + 5] << 8;
        if (supportingLink != 0) throw new InvalidDataException("Invalid generated self-reference.");
        if (first >= _sheets.Count || last >= _sheets.Count) {
            throw new InvalidDataException("Invalid generated self-reference.");
        }
        if (first == last) {
            mapped = checked((ushort)(2 + first));
        } else {
            mapped = ReferTo(0, first, last);
        }
        _mapped.Add(generated, mapped);
        return mapped;
    }

    private ushort ReferTo(int link, int first, int last) {
        int range = _ranges.IndexOf((link, first, last));
        if (range < 0) { range = _ranges.Count; _ranges.Add((link, first, last)); }
        return checked((ushort)(2 + _sheets.Count + range));
    }
}

/// <summary>Encodes edited cell formulas for the native XLSB writers.</summary>
internal interface IXlsbFormulaEncodingContext {
    /// <remarks>resultClass is the operand class the formula result takes (ExcelNativeFormulaOperandTypes), or 0 for the
    /// cell default: value class, or array class for array formulas.</remarks>
    bool TryEncode(string text, string sheetName, out byte[] payload, out string? reason, bool arrayFormula = false, byte resultClass = 0);

    /// <summary>Whether a formula still is the loaded one, so that its tokens can stay.</summary>
    bool MatchesSource(string? source, string? current);

    XlsbWriteCell RebindSourceCell(XlsbWriteCell cell);

    byte[] RebindSourceFormula(byte[] payload);
}
