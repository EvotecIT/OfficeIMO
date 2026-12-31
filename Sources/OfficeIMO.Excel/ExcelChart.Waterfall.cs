using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    // The Excel 2016 waterfall this chart reads as a classic chart, and its part once it was read.
    private readonly ExcelChart? _waterfall;
    private ExcelPartRef _waterfallPart;

    private ExcelChart(ExcelChart waterfall, ExcelChartExPart part) : this(part.Frame, part.DrawingsPart, part.Sheet) => _waterfall = waterfall;

    /// <summary>Whether the shared chart renderer draws this kind of chart: a classic chart or an Excel 2016 waterfall.</summary>
    internal bool IsDrawn => _chartEx == null || OfficeOpenXmlChartExReader.IsDrawnType(_chartEx.ReadPart().Root);

    /// <summary>The points of each series that are totals, for a waterfall chart.</summary>
    internal IReadOnlyList<IReadOnlyList<int>?> WaterfallTotals {
        get => _chartEx?.WaterfallTotals ?? Array.Empty<IReadOnlyList<int>?>();
        set {
            if (_chartEx != null) _chartEx.WaterfallTotals = value;
        }
    }

    // Excel keeps only the names of the cells in the chart, so the classic readers take the values from the worksheet.
    private ExcelPartRef RestateWaterfall() {
        if (_waterfallPart.IsNone) {
            ExcelPartRef part = _waterfall!._chartEx!.ReadPart();
            _waterfallPart = part.WithChart(OfficeOpenXmlChartExReader.Restate(new ExcelOwnedChartPart(part), part.Root, ResolveCells, ResolveNames));
        }
        return _waterfallPart;
    }

    /// <summary>The worksheet cells of a chart formula, which Excel writes as a hidden workbook name; the inner names of nested categories.</summary>
    private string? ResolveCells(string formula, bool inRows) {
        if (!TryResolveRange(formula, out string sheet, out ExcelReferencePoint start, out ExcelReferencePoint end)) return null;
        int row = inRows ? end.Row : start.Row, column = inRows ? start.Column : end.Column;
        if (row != start.Row || column != start.Column)
            OfficeOpenXmlChartFidelityScope.Record("Only the inner names of the nested categories are drawn.");
        return ExcelChartUtils.BuildSheetQualifiedRange(sheet, ExcelA1.CellReference(row, column) + ":" + ExcelA1.CellReference(end.Row, end.Column));
    }

    /// <summary>The texts of the cells of nested names, the innermost level first; null for a single level.</summary>
    private IReadOnlyList<IReadOnlyList<string>>? ResolveNames(string formula, bool inRows) {
        if (!TryResolveRange(formula, out string name, out ExcelReferencePoint start, out ExcelReferencePoint end)) return null;
        int levels = inRows ? end.Row - start.Row + 1 : end.Column - start.Column + 1, count = inRows ? end.Column - start.Column + 1 : end.Row - start.Row + 1;
        if (levels < 2) return null;
        if (levels > 64) throw new NotSupportedException("The chart has too many levels of names.");
        if ((long)levels * count > OfficeOpenXmlChartExReader.MaximumPoints) throw new NotSupportedException("The chart has too many values.");
        ExcelSheet? sheet = _document.Sheets.FirstOrDefault(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase));
        if (sheet == null) return null;
        // Hidden cells are left out, as in the values.
        OfficeOpenXmlChartHiddenCells hidden = ExcelChartUtils.ReadHiddenCells(sheet);
        int[] shownLevels = Enumerable.Range(0, levels).Where(level => inRows ? !hidden.IsRowHidden((uint)(end.Row - level)) : !hidden.IsColumnHidden((uint)(end.Column - level))).ToArray();
        int[] shownPoints = Enumerable.Range(0, count).Where(index => inRows ? !hidden.IsColumnHidden((uint)(start.Column + index)) : !hidden.IsRowHidden((uint)(start.Row + index))).ToArray();
        (levels, count) = (shownLevels.Length, shownPoints.Length);
        if (levels < 2) return null;
        var texts = new string[levels][];
        int points = 0;
        for (int level = 0; level < levels; level++) {
            // Of the names in a chart, only the innermost are stored with the escapes of worksheet text.
            Func<string, string> store = level == 0 ? Utilities.ExcelSanitizer.EncodeXString : text => Utilities.ExcelSanitizer.SanitizeString(text);
            // Many cells can share one long text, so it is stored once and counts for each of them.
            // The chart leaves out names of spaces only.
            var stored = new Dictionary<string, string>(StringComparer.Ordinal);
            texts[level] = new string[count];
            for (int index = 0; index < count; index++) {
                if (!sheet.TryGetCellText(inRows ? end.Row - shownLevels[level] : start.Row + shownPoints[index], inRows ? start.Column + shownPoints[index] : end.Column - shownLevels[level], out string? text) || string.IsNullOrWhiteSpace(text)) {
                    texts[level][index] = string.Empty;
                    continue;
                }
                if (!stored.TryGetValue(text!, out string? shown)) stored.Add(text!, shown = store(text!));
                if ((points += OfficeOpenXmlChartExReader.CountPoints(shown)) > OfficeOpenXmlChartExReader.MaximumPoints) throw new NotSupportedException("The chart has too many values.");
                texts[level][index] = shown;
            }
        }
        return texts;
    }

    private bool TryResolveRange(string formula, out string sheet, out ExcelReferencePoint start, out ExcelReferencePoint end) {
        start = end = default!;
        string? cells = ExcelChartUtils.TryParseSheetQualifiedRange(formula, out _, out _) ? formula : _document.GetNamedRangeText(formula, HostWorksheet);
        // A name of the sheet itself comes without the sheet.
        if (cells != null && HostWorksheet != null && cells.IndexOf('!') < 0) cells = ExcelChartUtils.BuildSheetQualifiedRange(HostWorksheet.Name, cells);
        if (!ExcelChartUtils.TryParseSheetQualifiedRange(cells, out sheet, out string range) ||
            !ExcelReference.TryParse(range, out ExcelReference? address) || address is not { Start: { Row: > 0, Column: > 0 } first, End: { Row: > 0, Column: > 0 } last }) return false;
        // A range can name its corners in any order.
        start = new ExcelReferencePoint(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column), first.RowAbsolute, first.ColumnAbsolute);
        end = new ExcelReferencePoint(Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column), last.RowAbsolute, last.ColumnAbsolute);
        return true;
    }
}
