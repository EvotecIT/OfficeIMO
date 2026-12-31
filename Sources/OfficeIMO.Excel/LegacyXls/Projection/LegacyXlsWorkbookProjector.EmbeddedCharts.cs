using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Projection;

internal static partial class LegacyXlsWorkbookProjector {
    private static void ProjectWorksheetCharts(LegacyXlsWorkbook workbook, IReadOnlyDictionary<LegacyXlsWorksheet, ExcelSheet> projectedSheets,
        CancellationToken token) {
        foreach (var legacy in workbook.Worksheets) {
            if (legacy.EmbeddedCharts.Count == 0) continue;
            projectedSheets.TryGetValue(legacy, out ExcelSheet? sheet);
            ExcelWorksheetGeometryIndex? geometry = null;
            var drawings = workbook.DrawingRecords.Where(drawing => drawing.SheetName == legacy.Name).ToArray();
            foreach (var source in legacy.EmbeddedCharts) {
                token.ThrowIfCancellationRequested();
                int owner = FindChartObject(drawings, source.Offset);
                if (sheet != null && owner > 0
                    && legacy.GroupedCharts.TryGetValue(drawings[owner].RecordOffset, out OfficeXmlNode frame)) {
                    if (LegacyXlsEditableChart.TryCreate(source.Records, sheet, anchor: null) is { } grouped) {
                        ExcelDocument.MoveChartToFrame(grouped.Write(sheet, workbook), frame);
                        ReportChartLosses(workbook, grouped, legacy.Name, source.Offset);
                        continue;
                    }
                    frame.Remove();
                }
                LegacyXlsDrawingAnchor? shape = owner < 1 ? null : drawings[owner - 1].AnchorEntries.LastOrDefault();
                if (sheet != null && shape is { StartColumn: < ExcelA1.MaxColumns } && LegacyXlsEditableChart.TryCreate(source.Records, sheet, shape) is { } chart) {
                    (OfficeXmlNode chartFrame, ExcelPartRef part) = chart.Write(sheet, workbook).DrawingLocation;
                    if (legacy.ChartProperties.TryGetValue(drawings[owner].RecordOffset, out OfficeArtProperty[]? properties))
                        ApplyNames(workbook, legacy, drawings[owner - 1].RecordOffset, part, chartFrame.Child(ExcelChartXml.Xdr, "nvGraphicFramePr").Child(ExcelChartXml.Xdr, "cNvPr"), properties);
                    geometry ??= ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();
                    if (TryReadAnchor(geometry, shape, default, out var from, out var to, out _)) {
                        OfficeXmlNode loose = ExcelDrawingAnchorGeometry.FindAnchor(chartFrame);
                        chartFrame.Remove();
                        sheet.AppendImportedDrawing(part, chartFrame, ToWholePixels(from), ToWholePixels(to), ToPlacement(shape.Flags));
                        loose.Remove();
                    }
                    ReportChartLosses(workbook, chart, legacy.Name, source.Offset);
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
                    "This embedded chart has no place on the sheet or no series that can be read.",
                    legacy.Name, source.Offset, 0x0809, "Chart:Embedded"));
            }
            if (sheet == null || legacy.GroupedCharts.Count == 0 && legacy.ChartProperties.Count == 0) continue;
            foreach (OfficeXmlNode frame in legacy.GroupedCharts.Values.Where(frame => frame.Parent.Exists && frame.Child(ExcelChartXml.A, "graphic").IsNone)) frame.Remove();
            RemoveEmptyGroups(legacy);
            sheet.GetImportedDrawingPart().SaveRoot();
        }
    }

    /// <summary>Fills the chart sheets whose charts have series, once the worksheets those refer to exist.</summary>
    private static void ProjectChartSheetCharts(LegacyXlsWorkbook workbook, ExcelDocument document, CancellationToken token) {
        if (workbook.ChartSheets.Count == 0) return;
        ILookup<string?, LegacyXlsChartRecord> bySheet = workbook.ChartRecords.ToLookup(record => record.SheetName);
        ExcelSheet? host = document.Sheets.FirstOrDefault();
        foreach (XlsChartSheet source in workbook.ChartSheets) {
            token.ThrowIfCancellationRequested();
            LegacyXlsChartRecord[] records = bySheet[source.Name].ToArray();
            if (!records.Any(record => record.RecordType == 0x1003)) continue; // The sheet of an empty chart stays empty.
            ExcelChart? target = document.ChartSheets.FirstOrDefault(sheet => sheet.Name == source.Name)?.Chart;
            if (host != null && target != null && LegacyXlsEditableChart.TryCreate(records, host, anchor: null) is { } chart) {
                document.MoveChartToExistingChartSheet(chart.Write(host, workbook), target);
                ReportChartLosses(workbook, chart, source.Name, records[0].RecordOffset);
                continue;
            }
            workbook.MutableDiagnostics.Add(new XlsImportDiagnostic(OfficeDiagnosticSeverity.Warning, "xls-chart-sheet-unprojected",
                $"The chart on the chart sheet '{source.Name}' has no series that can be read; the sheet shows an empty chart.",
                sheetName: source.Name, recordOffset: records[0].RecordOffset));
        }
    }

    private static void ReportChartLosses(LegacyXlsWorkbook workbook, LegacyXlsEditableChart chart, string sheet, int offset) {
        foreach (string loss in chart.Losses) {
            string message = $"A chart on '{sheet}' was read without {loss}.";
            workbook.MutableDiagnostics.Add(new XlsImportDiagnostic(OfficeDiagnosticSeverity.Warning, "xls-chart-detail-unprojected",
                message, sheetName: sheet, recordOffset: offset, detailCode: "Chart:Detail"));
            // Saving asks before it leaves the detail out for good.
            workbook.MutableUnsupportedFeatures.Add(new XlsUnsupportedFeature(XlsUnsupportedFeatureKind.Chart, "xls-chart-detail-unprojected",
                message, sheet, offset, 0x0809, "Chart:Detail"));
        }
    }

    // The file only has fractions of a cell, which Excel rounds to pixels.
    private static (int Column, long ColumnOffset, int Row, long RowOffset) ToWholePixels((int Column, long ColumnOffset, int Row, long RowOffset) place) {
        static long Round(long offset) => (long)Math.Round(offset / 9525D) * 9525L;
        return (place.Column, Round(place.ColumnOffset), place.Row, Round(place.RowOffset));
    }

    // The owning OBJ immediately precedes the chart BOF, with its OfficeArt client anchor in the preceding drawing.
    private static int FindChartObject(IReadOnlyList<LegacyXlsDrawingRecord> drawings, int chartOffset) {
        int index = drawings.Count - 1;
        while (index >= 0 && drawings[index].RecordOffset >= chartOffset) index--;
        return index >= 0 && drawings[index].ObjectTypeKind == LegacyXlsDrawingObjectType.Chart ? index : -1;
    }
}
