using OfficeIMO.Excel;
#if ONEDOCUMENT_COMPARISON
using One = RecursiveAI.OneDocument.Spreadsheets;
#endif

namespace OfficeIMO.RealWorldCorpus;

/// <summary>A calculation engine under test: load, forget the saved results, calculate, read each result back.</summary>
internal interface IExcelFormulaEngine : IDisposable {
    void Load(byte[] content);
    /// <summary>
    /// Clears every calculated result the file holds, also in cells whose formula the engine lost on load. A result left
    /// there would feed Excel's answer to the formulas that read it.
    /// </summary>
    void DiscardResults(ExcelSavedWorkbook workbook);
    void Calculate();
    /// <summary>Whether the engine still holds a formula in this cell. A formula lost on load would otherwise look like a perfect match.</summary>
    bool HasFormula(ExcelSavedFormula cell);
    ExcelFormulaValue Read(ExcelSavedFormula cell);
    /// <summary>Whether a missing or wrong result means the engine does not have one of the formula's functions.</summary>
    bool LacksFunction(ExcelFormulaFacts? facts, ExcelFormulaValue result);
}

internal static class ExcelFormulaEngines {
    internal const string OfficeImo = "officeimo";
    internal const string OneDocument = "onedocument";

    /// <summary>The engines in this build.</summary>
    internal static readonly string[] Available = {
        OfficeImo,
#if ONEDOCUMENT_COMPARISON
        OneDocument
#endif
    };

    internal static IExcelFormulaEngine Create(string name) => name switch {
        OfficeImo => new OfficeImoFormulaEngine(),
#if ONEDOCUMENT_COMPARISON
        OneDocument => new OneDocumentFormulaEngine(),
#endif
        _ => throw new ArgumentException($"The formula engine '{name}' is not part of this build. Build the runner with -p:OneDocumentComparison=true to compare OneDocument.")
    };

    /// <summary>The version measured, for the report.</summary>
    internal static string Describe(string name) {
        Type type = name switch {
            OfficeImo => typeof(ExcelDocument),
#if ONEDOCUMENT_COMPARISON
            OneDocument => typeof(One.Workbook),
#endif
            _ => throw new ArgumentException($"The formula engine '{name}' is not part of this build. Build the runner with -p:OneDocumentComparison=true to compare OneDocument.")
        };
        string? version = System.Reflection.CustomAttributeExtensions.GetCustomAttribute<System.Reflection.AssemblyInformationalVersionAttribute>(type.Assembly)?.InformationalVersion;
        return type.Assembly.GetName().Name + " " + (version ?? type.Assembly.GetName().Version?.ToString() ?? "unknown");
    }
}

internal sealed class OfficeImoFormulaEngine : IExcelFormulaEngine {
    private ExcelDocument? _document;
    private readonly Dictionary<string, ExcelSheet> _sheets = new(StringComparer.Ordinal);

    internal static ExcelDocument Open(byte[] content) => ExcelDocument.Load(new MemoryStream(content, writable: false));

    public void Load(byte[] content) {
        _document = Open(content);
        foreach (ExcelSheet sheet in _document.Sheets) _sheets.TryAdd(ExcelFormulaAnalysis.SheetKey(sheet.Name), sheet);
    }

    public void DiscardResults(ExcelSavedWorkbook workbook) {
        _document!.ClearCachedFormulaResults();
        // What still has a value is an ordinary cell to OfficeIMO: a lost formula, or a cell a lost array or a data table fills.
        foreach (var group in workbook.ResultCells.GroupBy(cell => (Sheet: ExcelFormulaAnalysis.SheetKey(cell.Sheet), cell.Column))) {
            if (!_sheets.TryGetValue(group.Key.Sheet, out ExcelSheet? sheet)) continue;
            int first = 0, last = 0;
            foreach (int row in group.Select(cell => cell.Row).Order().Append(int.MaxValue)) {
                bool kept = row != int.MaxValue && sheet.Cell(row, group.Key.Column).GetValue() is { IsBlank: false, HasFormula: false };
                if (kept && first > 0 && row <= last + 1) { last = row; continue; }
                // One range at a time: clearing walks the whole sheet.
                if (first > 0) sheet.Range(first, group.Key.Column, last, group.Key.Column).Clear(ExcelClearOptions.Values);
                first = last = kept ? row : 0;
            }
        }
    }

    public void Calculate() => _document!.Calculate();

    public bool HasFormula(ExcelSavedFormula cell) => _sheets.TryGetValue(ExcelFormulaAnalysis.SheetKey(cell.Sheet), out ExcelSheet? sheet) && sheet.Cell(cell.Row, cell.Column).GetValue().HasFormula;

    public ExcelFormulaValue Read(ExcelSavedFormula cell) {
        ExcelSheet sheet = _sheets[ExcelFormulaAnalysis.SheetKey(cell.Sheet)];
        ExcelCellData data = sheet.Cell(cell.Row, cell.Column).GetValue();
        if (data.CachedText == null) return ExcelFormulaValue.None;
        if (data.Value is bool boolean) return ExcelFormulaValue.FromBoolean(boolean);
        if (data.Value is double number) return ExcelFormulaValue.FromNumber(number);
        string text = Convert.ToString(data.Value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
        return sheet.TryGetCellValueSnapshot(cell.Row, cell.Column, out ExcelNativeCellValueInfo? native) && native!.OpenXmlType == ExcelCellValueType.Error
            ? ExcelFormulaValue.FromError(text)
            : ExcelFormulaValue.FromText(text);
    }

    public bool LacksFunction(ExcelFormulaFacts? facts, ExcelFormulaValue result) =>
        result.Kind == ExcelFormulaValueKind.None && facts?.Features.Contains("unsupported-function") == true;

    public void Dispose() => _document?.Dispose();
}

#if ONEDOCUMENT_COMPARISON
/// <summary>The published RecursiveAI.OneDocument.Spreadsheets package, for comparison only.</summary>
internal sealed class OneDocumentFormulaEngine : IExcelFormulaEngine {
    private One.Workbook? _workbook;
    private readonly Dictionary<string, One.Worksheet> _sheets = new(StringComparer.Ordinal);

    public void Load(byte[] content) {
        _workbook = One.Workbook.Open(new MemoryStream(content, writable: false));
        foreach (One.Worksheet sheet in _workbook.Sheets) _sheets.TryAdd(ExcelFormulaAnalysis.SheetKey(sheet.Name), sheet);
    }

    public void DiscardResults(ExcelSavedWorkbook workbook) {
        // ClearValue keeps the formula, and also empties a cell that has only the value left.
        foreach ((string name, int row, int column) in workbook.ResultCells) {
            if (_sheets.TryGetValue(ExcelFormulaAnalysis.SheetKey(name), out One.Worksheet? sheet)) sheet[row, column].ClearValue();
        }
    }

    public void Calculate() => _workbook!.RecalculateAll();

    public bool HasFormula(ExcelSavedFormula cell) => _sheets.TryGetValue(ExcelFormulaAnalysis.SheetKey(cell.Sheet), out One.Worksheet? sheet) && sheet[cell.Row, cell.Column].Formula != null;

    public ExcelFormulaValue Read(ExcelSavedFormula cell) {
        One.Cell result = _sheets[ExcelFormulaAnalysis.SheetKey(cell.Sheet)][cell.Row, cell.Column];
        return result.Value.Kind switch {
            One.CellValueKind.Number => ExcelFormulaValue.FromNumber(result.Value.Number),
            One.CellValueKind.Boolean => ExcelFormulaValue.FromBoolean(result.Value.Boolean),
            One.CellValueKind.Error => ExcelFormulaValue.FromError(result.Text),
            One.CellValueKind.Text => ExcelFormulaValue.FromText(result.Text),
            _ => ExcelFormulaValue.None
        };
    }

    // OneDocument answers a call to a function it does not have with #NAME?, as Excel does.
    public bool LacksFunction(ExcelFormulaFacts? facts, ExcelFormulaValue result) => result.Kind == ExcelFormulaValueKind.Error && result.Text == "#NAME?";

    public void Dispose() => _workbook?.Dispose();
}
#endif
