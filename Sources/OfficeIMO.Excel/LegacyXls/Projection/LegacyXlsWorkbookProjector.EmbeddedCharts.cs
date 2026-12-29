using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection;

internal static partial class LegacyXlsWorkbookProjector {
    private static void ProjectWorksheetCharts(LegacyXlsWorkbook workbook, IReadOnlyDictionary<LegacyXlsWorksheet, ExcelSheet> projectedSheets,
        CancellationToken token) {
        foreach (var legacy in workbook.Worksheets) {
            if (legacy.EmbeddedCharts.Count == 0) continue;
            projectedSheets.TryGetValue(legacy, out ExcelSheet? sheet);
            var drawings = workbook.DrawingRecords.Where(drawing => drawing.SheetName == legacy.Name).ToArray();
            foreach (var source in legacy.EmbeddedCharts) {
                token.ThrowIfCancellationRequested();
                var shape = FindChartAnchor(drawings, source.Offset);
                if (sheet != null && shape != null && LegacyXlsEditableChart.TryCreate(source, sheet, shape) is { } chart) {
                    chart.Write(sheet, workbook);
                    // Pictures and shapes are there already, and the ones that come later in the file lie over the chart.
                    int place = legacy.ProjectedDrawings.Count(offset => offset < source.Offset);
                    if (place < legacy.ProjectedDrawings.Count) sheet.MoveLastDrawing(place);
                    legacy.ProjectedDrawings.Insert(place, source.Offset);
                    continue;
                }

                if (workbook.UnsupportedFeatures.Any(feature => feature.RecordOffset == source.Offset
                    && feature.Code == "xls-biff-feature-embedded-chart-unprojected")) continue;
                workbook.MutableUnsupportedFeatures.Add(new XlsUnsupportedFeature(XlsUnsupportedFeatureKind.Chart,
                    "xls-biff-feature-embedded-chart-unprojected",
                    "This embedded chart uses an unqualified chart type, placement, or series source.",
                    legacy.Name, source.Offset, 0x0809, "Chart:Embedded"));
            }
        }
    }

    private static LegacyXlsDrawingAnchor? FindChartAnchor(IReadOnlyList<LegacyXlsDrawingRecord> drawings, int chartOffset) {
        // The owning OBJ immediately precedes the chart BOF, with its OfficeArt client anchor in the preceding drawing.
        int index = drawings.Count - 1;
        while (index >= 0 && drawings[index].RecordOffset >= chartOffset) index--;
        if (index < 1 || drawings[index].ObjectTypeKind != LegacyXlsDrawingObjectType.Chart) return null;
        return drawings[index - 1].AnchorEntries.LastOrDefault();
    }
}
