using System.Globalization;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection;

// Where the series of a chart take their names, categories and numbers from.
internal sealed partial class LegacyXlsEditableChart {
    /// <summary>One source of a series: its formula, and what the cells or else the chart itself hold for it.</summary>
    internal sealed record Source(string? Formula, IReadOnlyList<double>? Numbers, IReadOnlyList<string>? Texts, IReadOnlyList<IReadOnlyList<string>>? Levels = null);

    /// <summary>The sources of one series when the chart cannot be built from one shared category range.</summary>
    internal sealed record SeriesSources(Source? Categories, Source Values, Source? Sizes);

    private SeriesSources[]? _sources;
    private readonly Dictionary<string, Source> _readCategories = new(StringComparer.OrdinalIgnoreCase);

    // Points that are copied into the chart. Ranges beyond them stay linked, and a program that opens the file reads their cells.
    private int _remainingPoints = 1_000_000;

    private bool HasValues(Series series) {
        if (series.Values != null || CachedNumbers(1, series.Index) != null) return true;
        Lose($"the series '{series.Name ?? "Series " + (series.Index + 1)}', which names no cells and holds no values");
        return false;
    }

    private void ReadSources(ExcelSheet sheet) {
        LegacyXlsChartRecord? bounds = _records.FirstOrDefault(record => record.RecordType == 0x1002);
        _options = new ExcelChartOptions {
            Title = _title,
            Row = (_anchor?.StartRow ?? 0) + 1,
            Column = (_anchor?.StartColumn ?? 0) + 1,
            Width = Extent(bounds?.ChartWidth, 480),
            Height = Extent(bounds?.ChartHeight, 288)
        };
        if (!ReadSharedCells(sheet)) ReadOwnSources(sheet);

        static OfficeLength Extent(int? stored, int standard) => stored is > 65536 ? OfficeLength.Points(stored.Value / 65536d) : OfficeLength.Points(standard);
    }

    // Most charts take every series from cells beside one category range, which the authoring model writes on its own.
    private bool ReadSharedCells(ExcelSheet sheet) {
        // Excel shows the categories of the first series that has them, and counts the points when none does.
        string? shared = IsXY ? null : _series.FirstOrDefault(item => item.Categories != null)?.Categories;
        bool complete = _series.All(item => item.Values != null && (item.Categories != null || item.CountsCategories || shared != null)
            && (_type != OfficeChartType.Bubble || item.Sizes != null));
        if (!complete) return false;
        string?[] categories = _series.Select(item => item.Categories ?? shared ?? (IsXY ? item.Values : _series[0].Values)).ToArray();
        ExcelChartSeriesRange[] ranges = _series.Select((item, index) => _type == OfficeChartType.Bubble
            ? new ExcelChartSeriesRange(item.Name ?? "", categories[index]!, item.Values!, item.Sizes!)
            // The cells stand in for counted categories until the chart is written.
            : new ExcelChartSeriesRange(item.Name ?? "", categories[index]!, item.Values!)).ToArray();
        try {
            if (IsXY) {
                foreach (ExcelChartSeriesRange range in ranges) {
                    ExcelChartRangeSeries.Resolve(sheet, new[] { new ExcelChartSeriesRange(range.Name, range.XRangeA1, range.YRangeA1) });
                    if (range.BubbleSizeRangeA1 is { } sizes) ExcelChartRangeSeries.ResolveNumbers(sheet, sizes, nameof(sizes));
                }
            } else {
                ExcelChartData values = ExcelChartRangeSeries.Resolve(sheet, ranges).ReadCache();
                _options.CachedData = new OfficeChartData(shared == null
                    ? values.Categories.Select((_, index) => (index + 1).ToString(CultureInfo.InvariantCulture)) : values.Categories,
                    values.Series.Select((item, index) => Typed(item.Name, item.Values, _series[index])).ToArray());
            }
        } catch (ArgumentException) {
            return false;
        }
        if (shared != null) foreach (Series item in _series) item.CountsCategories = false;
        _ranges = ranges;
        return true;
    }

    private static OfficeSeries Typed(string name, IEnumerable<double> values, Series source) =>
        new(name, values) { ChartType = source.Group!.Type, AxisGroup = source.Group.Axis };

    // Series with categories or lengths of their own, names of ranges, several areas or stored values: the chart is built around
    // one cell and each series then gets the sources of its records.
    private void ReadOwnSources(ExcelSheet sheet) {
        _ranges = _series.Select(item => _type == OfficeChartType.Bubble
            ? new ExcelChartSeriesRange(item.Name ?? "", "A1", "A1", "A1") : new ExcelChartSeriesRange(item.Name ?? "", "A1", "A1")).ToArray();
        if (!IsXY) {
            _options.CachedData = new OfficeChartData(new[] { "" }, _series.Select((item, index) =>
                Typed(string.IsNullOrWhiteSpace(item.Name) ? "Series " + (index + 1) : item.Name!, new[] { 0D }, item)).ToArray());
        }
        _sources = _series.Select(item => new SeriesSources(ReadCategories(sheet, item),
            new Source(Qualify(item.Values), Numbers(sheet, item.Values, 1, item.Index), null),
            _type != OfficeChartType.Bubble || item.Sizes == null && CachedNumbers(3, item.Index) == null ? null
                : new Source(Qualify(item.Sizes), Numbers(sheet, item.Sizes, 3, item.Index), null))).ToArray();
        if (!IsXY) {
            Source? shared = _sources.FirstOrDefault(source => source.Categories != null)?.Categories;
            _sources = _sources.Select(source => source with { Categories = source.Categories ?? shared }).ToArray();
        }
        for (int index = 0; index < _series.Length; index++) _series[index].CountsCategories = _sources[index].Categories == null;
    }

    private Source? ReadCategories(ExcelSheet sheet, Series series) {
        if (IsXY) {
            IReadOnlyList<double>? numbers = Numbers(sheet, series.Categories, 2, series.Index);
            return series.Categories == null && numbers == null ? null : new Source(Qualify(series.Categories), numbers, null);
        }
        if (series.Categories != null && _readCategories.TryGetValue(series.Categories, out Source? read)) return read;
        if (series.Categories != null && _remainingPoints > 0 && ReadCells(sheet, series.Categories) is { Count: > 0 } levels) {
            _remainingPoints -= levels.Count * levels[0].Count;
            return _readCategories[series.Categories] = new Source(Qualify(series.Categories), null, levels[levels.Count - 1], levels.Count > 1 ? levels : null);
        }
        IReadOnlyList<string>? texts = CachedTexts(series.Index);
        return series.Categories == null && texts == null ? null : new Source(Qualify(series.Categories), null, texts);
    }

    // The texts of a category range, one list for each level, the outermost first.
    private static IReadOnlyList<IReadOnlyList<string>>? ReadCells(ExcelSheet owner, string formula) {
        if (!ExcelChartUtils.TryParseSheetQualifiedRange(ExcelChartUtils.EnsureSheetQualifiedRange(owner.Name, formula), out string name, out string reference)
            || !owner.Document.TryGetSheet(name, out ExcelSheet? sheet) || sheet == null
            || !ExcelA1.TryParseRange(reference.Contains(':') ? reference : reference + ":" + reference, out int top, out int left, out int bottom, out int right)) return null;
        int rows = bottom - top + 1, columns = right - left + 1;
        bool down = rows >= columns;
        int levels = down ? columns : rows, points = down ? rows : columns;
        // A few rows or columns are the levels of a category axis; a larger block names no categories.
        if (top < 1 || left < 1 || bottom > ExcelA1.MaxRows || right > ExcelA1.MaxColumns || levels > 8) return null;
        var texts = new List<IReadOnlyList<string>>();
        for (int level = 0; level < levels; level++) {
            var line = new string[points];
            for (int point = 0; point < points; point++)
                line[point] = sheet.TryGetCellText(down ? top + point : top + level, down ? left + level : left + point, out string? text) ? text ?? "" : "";
            texts.Add(line);
        }
        return texts;
    }

    private IReadOnlyList<double>? Numbers(ExcelSheet sheet, string? formula, ushort cache, int series) {
        if (formula != null) {
            if (_remainingPoints <= 0) return null;
            try {
                IReadOnlyList<double> numbers = ExcelChartRangeSeries.ResolveNumbers(sheet, formula, nameof(formula)).Values;
                _remainingPoints -= numbers.Count;
                return numbers;
            } catch (ArgumentException) {
                // A name, several areas or another workbook: the chart itself holds what it showed last.
            }
        }
        return CachedNumbers(cache, series);
    }

    // A chart names a range of the workbook as [0]!Name.
    private static string? Qualify(string? formula) => formula == null || formula.Contains('!') ? formula : "[0]!" + formula;

    private IReadOnlyList<double>? CachedNumbers(ushort cache, int series) =>
        Cached(cache, series, value => value is double number ? number
            : double.TryParse((string)value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) ? parsed : double.NaN, double.NaN);

    private IReadOnlyList<string>? CachedTexts(int series) =>
        Cached(2, series, value => value is double number ? InvariantNumberText.Get(number) : (string)value, "");

    private T[]? Cached<T>(ushort cache, int series, Func<object, T> read, T missing) {
        if (_records.FirstOrDefault(record => record.SeriesDataCacheIndex == cache)?.CachedValues is not { } values) return null;
        var own = values.Where(cell => cell.Key.Series == series).ToList();
        if (own.Count == 0) return null;
        var result = new T[own.Max(cell => cell.Key.Point) + 1];
        for (int index = 0; index < result.Length; index++) result[index] = missing;
        foreach (var cell in own) result[cell.Key.Point] = read(cell.Value);
        return result;
    }
}
