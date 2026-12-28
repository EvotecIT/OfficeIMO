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
            _waterfallPart = part.WithChart(OfficeOpenXmlChartExReader.Restate(new ExcelOwnedChartPart(part), part.Root, ResolveCells));
        }
        return _waterfallPart;
    }

    /// <summary>The worksheet cells of a chart formula, which Excel writes as a hidden workbook name; the inner names of nested categories.</summary>
    private string? ResolveCells(string formula, bool inRows) {
        string? cells = ExcelChartUtils.TryParseSheetQualifiedRange(formula, out _, out _) ? formula : _document.GetNamedRangeText(formula, HostWorksheet);
        // A name of the sheet itself comes without the sheet.
        if (cells != null && HostWorksheet != null && cells.IndexOf('!') < 0) cells = ExcelChartUtils.BuildSheetQualifiedRange(HostWorksheet.Name, cells);
        if (!ExcelChartUtils.TryParseSheetQualifiedRange(cells, out string sheet, out string range) ||
            !ExcelReference.TryParse(range, out ExcelReference? address) || address is not { Start: { Row: > 0, Column: > 0 } start, End: { Row: > 0, Column: > 0 } end }) return null;
        int row = inRows ? end.Row : start.Row, column = inRows ? start.Column : end.Column;
        if (row != start.Row || column != start.Column)
            OfficeOpenXmlChartFidelityScope.Record("Only the inner names of the nested categories are drawn.");
        return ExcelChartUtils.BuildSheetQualifiedRange(sheet, ExcelA1.CellReference(row, column) + ":" + ExcelA1.CellReference(end.Row, end.Column));
    }
}
