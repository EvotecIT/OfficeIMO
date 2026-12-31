using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel;

/// <summary>
/// Encodes the formulas of a binary row writer. Rows leave before the workbook is complete, so each sheet reference and function
/// name gets its index at first use, and the workbook part, which is written last, resolves them. A formula can therefore refer to
/// a sheet that comes later.
/// </summary>
internal sealed class ExcelStreamingFormulas {
    /// <summary>The XLSB reference table starts with the workbook and #REF! entries.</summary>
    private const int XlsbReferenceOffset = 2;
    private const int MaximumListedCells = 100;
    /// <summary>The references of six bytes that fit the XLS EXTERNSHEET record after its count.</summary>
    private const int MaximumXlsReferences = 1370;

    private readonly bool _xlsb;
    private readonly OfficeLossPolicy _lossPolicy;
    private readonly OfficeSaveReport _report;
    private readonly LegacyXlsFormulaNameIndex _index;
    private readonly List<Omission> _omissions = new();
    private string _sheetName = string.Empty;

    internal ExcelStreamingFormulas(bool xlsb, OfficeLossPolicy lossPolicy, OfficeSaveReport report) {
        _xlsb = xlsb;
        _lossPolicy = lossPolicy;
        _report = report;
        _index = LegacyXlsFormulaNameIndex.CreateStreaming(References);
    }

    internal ExcelStreamingFormulaReferences References { get; } = new();

    internal void BeginSheet(string name) => _sheetName = name;

    /// <summary>Encodes a formula for the XLSB cell record or the XLS FORMULA record.</summary>
    /// <returns>False when the format can't hold the formula and the loss policy leaves it out.</returns>
    /// <exception cref="OfficeConversionException">The format can't hold the formula and the loss policy refuses that.</exception>
    internal bool TryEncode(string formula, int row, int column, out byte[] tokens, out byte[] extraData) {
        ExcelStreamingFormulaReferences.Position position = References.Mark();
        string? reason;
        bool encoded = false;
        try {
            encoded = TryEncode(formula, out tokens, out extraData, out reason);
        } catch (OverflowException) {
            tokens = extraData = Array.Empty<byte>();
            reason = "A row, reference or length in it is larger than the format can store.";
        } finally {
            if (!encoded) References.ReturnTo(position);
        }
        if (encoded) return true;

        string cell = ExcelA1.CellReference(row, column);
        string message = $"Native {FormatName} generation cannot encode formula '{formula}' at {_sheetName}!{cell}. {reason}";
        if (_lossPolicy != OfficeLossPolicy.Report)
            throw _report.Refused(message + " Write the value instead, use XLSX, or set LossPolicy to Report to leave such formulas out.",
                new Omission(_sheetName, message, cell).ToDiagnostic(Code, Format));
        Omit(message, cell);
        return false;
    }

    private bool TryEncode(string formula, out byte[] tokens, out byte[] extraData, out string? reason) {
        extraData = Array.Empty<byte>();
        if (_xlsb) {
            return XlsbFormulaEncoder.TryEncode(formula, _index, -1, static index => checked((ushort)(index + XlsbReferenceOffset)), out tokens, out reason,
                declare: (name, undefined) => undefined ? null : References.AddFutureFunction(name));
        }

        if (!LegacyXlsFormulaEncoder.TryEncodeFormulaRecord(formula, _index, -1, out tokens, out extraData, out reason)
            || !LegacyXlsWriter.FitsFormulaRecord(tokens, extraData, out reason)) return false;
        if (References.Count <= MaximumXlsReferences) return true;
        reason = $"The formulas of the workbook would refer to more than {MaximumXlsReferences} different worksheets and worksheet ranges.";
        return false;
    }

    /// <summary>Checks the references to sheets that were never written and reports what was left out. Call before the workbook part is written.</summary>
    internal void Complete(IReadOnlyList<string> sheetNames) {
        List<string> missing = References.MissingSheets(sheetNames);
        if (missing.Count != 0) {
            string message = "Formulas refer to worksheets that the writer did not write: " + string.Join(", ", missing) + ".";
            var finding = new OfficeDiagnostic(Code, OfficeDiagnosticSeverity.Warning, message + " Those references are #REF!.", null, Format,
                OfficeConversionLossKind.Approximation);
            if (_lossPolicy != OfficeLossPolicy.Report) throw _report.Refused(message, finding);
            _report.Add(finding);
        }
        foreach (Omission omission in _omissions) _report.Add(omission.ToDiagnostic(Code, Format));
    }

    private string FormatName => _xlsb ? "XLSB" : "XLS";
    private string Format => _xlsb ? ExcelBinaryWriteLoss.XlsbFormat : ExcelBinaryWriteLoss.XlsFormat;
    private string Code => _xlsb ? XlsbWriteLoss.Codes.Formula : LegacyXlsWritePreflight.Codes.Formula;

    private void Omit(string message, string cell) {
        if (_omissions.Count == 0 || _omissions[_omissions.Count - 1].Sheet != _sheetName) {
            _omissions.Add(new Omission(_sheetName, message, cell));
            return;
        }
        Omission omission = _omissions[_omissions.Count - 1];
        omission.Count++;
        if (omission.Cells.Count < MaximumListedCells) omission.Cells.Add(cell);
    }

    /// <summary>The formulas one worksheet left out: how many, the first of them, and a bounded list of their cells.</summary>
    private sealed class Omission {
        private readonly string _message;

        internal Omission(string sheet, string message, string cell) { Sheet = sheet; _message = message; Cells.Add(cell); }

        internal string Sheet { get; }
        internal long Count { get; set; } = 1;
        internal List<string> Cells { get; } = new();

        internal OfficeDiagnostic ToDiagnostic(string code, string format) {
            string cells = string.Join(", ", Cells);
            string more = Count > Cells.Count ? " and " + (Count - Cells.Count).ToString(System.Globalization.CultureInfo.InvariantCulture) + " more" : string.Empty;
            string message = Count == 1 ? $"{_message} Cell left out: {cells}."
                : $"{_message} {Count.ToString(System.Globalization.CultureInfo.InvariantCulture)} cells left out: {cells}{more}.";
            return new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning, message, "sheet:" + Sheet, format, OfficeConversionLossKind.Omission,
                new Dictionary<string, string>(StringComparer.Ordinal) { ["cells"] = cells });
        }
    }
}

/// <summary>Sheet references and function names in the order streamed formulas first used them, which is their order in the file.</summary>
internal sealed class ExcelStreamingFormulaReferences {
    // A colon can't be part of a sheet name, so it separates the two sheets of a reference, and alone it stands for the add-in book.
    private const char Separator = ':';
    private const string AddInBook = ":";
    private static readonly char[] InvalidSheetNameCharacters = { ':', '\\', '/', '?', '*', '[', ']' };

    private readonly UniqueNames _references = new();
    private readonly UniqueNames _futureFunctions = new();
    private readonly UniqueNames _addInFunctions = new();

    internal readonly record struct Position(int References, int FutureFunctions, int AddInFunctions);

    internal int Count => _references.Items.Count;
    internal bool HasReferences => Count != 0;
    internal IReadOnlyList<string> FutureFunctions => _futureFunctions.Items;
    internal IReadOnlyList<string> AddInFunctions => _addInFunctions.Items;

    internal Position Mark() => new(_references.Items.Count, _futureFunctions.Items.Count, _addInFunctions.Items.Count);

    /// <summary>Forgets what a formula that could not be encoded added.</summary>
    internal void ReturnTo(Position position) {
        _references.Truncate(position.References);
        _futureFunctions.Truncate(position.FutureFunctions);
        _addInFunctions.Truncate(position.AddInFunctions);
    }

    /// <summary>Gets the zero-based reference to a range of sheets, whether or not they are written yet.</summary>
    internal bool TryAddSheets(string first, string last, out ushort index) {
        index = 0;
        if (!IsSheetName(first) || !IsSheetName(last)) return false;
        index = checked((ushort)_references.Add(first + Separator + last));
        return true;
    }

    /// <summary>Gets the one-based index of the name that stands for a function newer than the format.</summary>
    internal uint AddFutureFunction(string storedName) => checked((uint)_futureFunctions.Add(storedName) + 1U);

    /// <summary>Gets the add-in book reference and the one-based index of an Analysis ToolPak function in it.</summary>
    internal uint AddAddInFunction(string name, out ushort reference) {
        reference = checked((ushort)_references.Add(AddInBook));
        return checked((uint)_addInFunctions.Add(name.ToUpperInvariant()) + 1U);
    }

    /// <summary>The first and last sheet of each reference; -1 for a sheet that was not written, null for the add-in book.</summary>
    internal IReadOnlyList<(int First, int Last)?> Resolve(IReadOnlyList<string> sheetNames) {
        var resolved = new (int First, int Last)?[_references.Items.Count];
        for (int index = 0; index < resolved.Length; index++) {
            string reference = _references.Items[index];
            if (reference == AddInBook) continue;
            int separator = reference.IndexOf(Separator);
            int first = SheetNameLookup.IndexOf(sheetNames, reference.Substring(0, separator));
            int last = SheetNameLookup.IndexOf(sheetNames, reference.Substring(separator + 1));
            resolved[index] = first < 0 || last < 0 ? (-1, -1) : (Math.Min(first, last), Math.Max(first, last));
        }
        return resolved;
    }

    internal List<string> MissingSheets(IReadOnlyList<string> sheetNames) => _references.Items.Where(static reference => reference != AddInBook)
        .SelectMany(static reference => reference.Split(Separator)).Distinct(StringComparer.OrdinalIgnoreCase)
        .Where(name => SheetNameLookup.IndexOf(sheetNames, name) < 0).ToList();

    private static bool IsSheetName(string name) => !string.IsNullOrWhiteSpace(name) && name.IndexOfAny(InvalidSheetNameCharacters) < 0;

    private sealed class UniqueNames {
        private readonly Dictionary<string, int> _positions = new(StringComparer.OrdinalIgnoreCase);

        internal List<string> Items { get; } = new();

        internal int Add(string name) {
            if (!_positions.TryGetValue(name, out int position)) {
                position = Items.Count;
                _positions.Add(name, position);
                Items.Add(name);
            }
            return position;
        }

        internal void Truncate(int count) {
            for (int index = Items.Count - 1; index >= count; index--) {
                _positions.Remove(Items[index]);
                Items.RemoveAt(index);
            }
        }
    }
}
