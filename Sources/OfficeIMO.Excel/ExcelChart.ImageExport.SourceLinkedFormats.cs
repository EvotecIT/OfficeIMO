using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    /// <summary>
    /// Reads the number formats of the worksheet cells a chart plots. Cells that cannot be resolved, such as those of
    /// another workbook, leave the formats to the chart's cache.
    /// </summary>
    private sealed class SourceFormatReader {
        private readonly ExcelChart _chart;
        private readonly Dictionary<OfficeXmlNode, OfficeChartSourceFormats?> _sources = new();
        private readonly Dictionary<ExcelSheet, SourceLinkedSheetStyles?> _sheets = new();
        private int _remainingStyleRecords = 100_000;
        private int _remainingFormatCells = 100_000;
        private string?[]? _numberFormats;
        private bool _hasNumberFormats;

        internal SourceFormatReader(ExcelChart chart) {
            _chart = chart;
            Cells = new OfficeOpenXmlChartSourceFormats.CellReader(Read, source => FindVisible(source) is { Length: 0 });
        }

        /// <summary>Finds the visible cells of a chart that leaves out hidden ones.</summary>
        internal Func<OfficeXmlNode, int, int[]?>? VisibleOffsets { get; set; }

        /// <summary>The series of the chart data that are left out because their cells are hidden.</summary>
        internal bool[]? HiddenSeries { get; set; }

        /// <summary>The same without the calculated lines of a Pareto chart.</summary>
        internal bool[]? HiddenColumns { get; set; }

        /// <summary>The cells as the shared chart readers use them.</summary>
        internal OfficeOpenXmlChartSourceFormats.CellReader Cells { get; }

        /// <summary>Whether formats stored with the chart stood in for cells that could not be read.</summary>
        internal bool UsedStoredFormats { get; private set; }

        private OfficeChartSourceFormats? Read(OfficeXmlNode source) {
            if (ReadCells(source) is { } formats)
                return formats.Points != null && FindVisible(source) is { } shown ? formats.Select(shown) : formats;
            UsedStoredFormats |= source.Child(C, "numRef").Exists;
            // The caller reads the formats stored with the chart, unless hidden points are left out of them.
            return FindVisible(source) is { } visible ? OfficeOpenXmlChartSourceFormats.Read(source)?.Select(visible) : null;
        }

        // The visible cells of a source; null when none is hidden or the chart does not store a point for each cell of a long range.
        internal int[]? FindVisible(OfficeXmlNode source) {
            if (VisibleOffsets == null || source.IsNone) return null;
            int? count = GetAddress(source, out _) is { } address
                ? (address.End.Row - address.Start.Row + 1) * (address.End.Column - address.Start.Column + 1)
                : source.Child(C, "numRef").Child(C, "numCache").Child(C, "ptCount").UInt32Val() is uint points && points <= 1_000_000U ? (int)points : null;
            return count.HasValue ? VisibleOffsets(source, count.Value) : null;
        }

        internal bool Resolves(OfficeXmlNode source) => ReadCells(source) != null;

        private OfficeChartSourceFormats? ReadCells(OfficeXmlNode source) {
            if (!_sources.TryGetValue(source, out OfficeChartSourceFormats? formats)) _sources.Add(source, formats = Resolve(source));
            return formats;
        }

        private static ExcelReference? GetAddress(OfficeXmlNode source, out string sheetName) {
            if (!ExcelChartUtils.TryParseSheetQualifiedRange(source.Child(C, "numRef").ChildText(C, "f") ??
                (OfficeOpenXmlChartSourceFormats.HasTextReference(source) ? source.Child(C, "strRef").ChildText(C, "f") : null), out sheetName, out string range) ||
                !ExcelReference.TryParse(range, out ExcelReference? address) || address == null ||
                address.Start.Row <= 0 || address.Start.Column <= 0 || address.End.Row < address.Start.Row || address.End.Column < address.Start.Column ||
                address.End.Row > 1048576 || address.End.Column > 16384 ||
                (long)(address.End.Row - address.Start.Row + 1) * (address.End.Column - address.Start.Column + 1) > 100_000L) return null;
            return address;
        }

        private OfficeChartSourceFormats? Resolve(OfficeXmlNode source) {
            if (GetAddress(source, out string sheetName) is not { } address) return null;
            int cells = (address.End.Row - address.Start.Row + 1) * (address.End.Column - address.Start.Column + 1);
            if (cells > _remainingFormatCells) return null;
            _remainingFormatCells -= cells;
            if (!_hasNumberFormats) {
                _numberFormats = _chart.ReadBoundedSourceLinkedStyles();
                _hasNumberFormats = true;
            }
            if (_numberFormats == null) return null;
            ExcelSheet sheet;
            try { sheet = _chart._document[sheetName]; } catch (ArgumentException) { return null; }
            if (!_sheets.TryGetValue(sheet, out SourceLinkedSheetStyles? styles))
                _sheets.Add(sheet, styles = ReadSourceLinkedSheetStyles(sheet, ref _remainingStyleRecords));
            if (styles == null) return null;
            bool mayHoldText = !source.Child(C, "numRef").Exists;
            var formats = new List<string?>();
            var empty = new List<int>();
            for (int row = address.Start.Row; row <= address.End.Row; row++) {
                for (int column = address.Start.Column; column <= address.End.Column; column++) {
                    uint style = styles.Resolve(row, column, ExcelA1.CellReference(row, column));
                    if (style >= _numberFormats.Length || _numberFormats[style] is not string format) return null;
                    if (!sheet.TryGetCellText(row, column, out string text) || string.IsNullOrWhiteSpace(text)) empty.Add(formats.Count);
                    // Categories with a text among them are texts.
                    else if (mayHoldText && (!sheet.TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? cell)
                        || cell!.OpenXmlType is not (null or ExcelCellValueType.Number))) return null;
                    formats.Add(OfficeOpenXmlChartSourceFormats.Normalize(format));
                }
            }
            if (mayHoldText && empty.Count == formats.Count) return null;
            // The format of an empty cell counts for nothing.
            if (empty.Count > 0 && empty.Count < formats.Count) {
                int first = 0;
                while (first < empty.Count && empty[first] == first) first++;
                foreach (int index in empty) formats[index] = formats[first];
            }
            return OfficeChartSourceFormats.Create(formats);
        }
    }

    // Whether cells of an axis cannot be read; with withoutCache, only when the chart stores nothing but General for them.
    private static bool HasUnresolvedSourceFormats(OfficeXmlNode plot, OfficeXmlNode axis, SourceFormatReader cells, bool withoutCache = false) {
        uint? id = axis.Child(C, "axId").UInt32Val();
        if (!id.HasValue) return false;
        foreach (OfficeXmlNode layer in plot.Children()) {
            uint?[] ids = ReadImageExportLayerAxisIds(layer);
            if (!ids.Contains(id)) continue;
            bool horizontal = (layer.Is(C, "scatterChart") || layer.Is(C, "bubbleChart")) && ids.FirstOrDefault() == id;
            foreach (OfficeXmlNode series in layer.Children()) {
                if (series.LocalName != "ser") continue;
                OfficeXmlNode source = GetSourceLinkedAxisSource(series, axis, horizontal);
                if (source.Child(C, "numRef").Exists && !cells.Resolves(source) &&
                    (!withoutCache || !OfficeOpenXmlChartSourceFormats.HasCachedFormat(source))) return true;
            }
        }
        return false;
    }

    // The first three c:axId values of a chart group, or the axis's own id for an axis.
    private static uint?[] ReadImageExportLayerAxisIds(OfficeXmlNode layer) {
        var ids = new List<uint?>(3);
        foreach (OfficeXmlNode item in layer.Children(C, "axId")) {
            if (ids.Count == 3) break;
            ids.Add(item.UInt32Val());
        }
        return ids.ToArray();
    }

    // The series data the axis plots: x values on a scatter or bubble horizontal axis, categories on a category or date
    // axis, and values otherwise.
    private static OfficeXmlNode GetSourceLinkedAxisSource(OfficeXmlNode series, OfficeXmlNode axis, bool horizontal) {
        if (horizontal) return series.Child(C, "xVal");
        if (axis.Is(C, "catAx") || axis.Is(C, "dateAx")) return series.Child(C, "cat");
        OfficeXmlNode values = series.Child(C, "val");
        return values.Exists ? values : series.Child(C, "yVal");
    }
}
