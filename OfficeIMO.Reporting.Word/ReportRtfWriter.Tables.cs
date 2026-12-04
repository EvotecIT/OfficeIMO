using OfficeIMO.Reporting.Model;
using OfficeIMO.Rtf;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportRtfWriter {
    private void WriteBands(IReadOnlyList<ReportBand> bands, Func<string?, RtfParagraph> paragraph, Func<int, int, RtfTable> table,
        SectionLosses losses, int depth) {
        string? activeName = null;
        RtfTable? target = null;
        PlacedReportText[]? detailTemplate = null;
        foreach (var band in bands) {
            _token.ThrowIfCancellationRequested();
            if (band.FlowRow is { } row) {
                CheckTableDepth(depth, losses.Location);
                if (target is null || !StringComparer.Ordinal.Equals(activeName, row.TableName)) {
                    activeName = row.TableName;
                    target = table(0, row.Cells.Count);
                }
                detailTemplate = null;
                WriteRow(row, target.AddRow(), losses, depth);
            } else if (TryDetailFields(band, out var fields)) {
                CheckTableDepth(depth, losses.Location);
                if (target is null || detailTemplate is null || !SameColumns(detailTemplate, fields)) {
                    detailTemplate = fields;
                    target = table(0, fields.Length);
                    WriteDetailHeadings(fields, target.AddRow(), losses.Location);
                }
                activeName = null;
                losses.DetailTable = true;
                losses.Geometry |= band.Items.Any(item => item is PlacedReportRule);
                WriteDetailRow(fields, target.AddRow(), losses);
            } else {
                activeName = null;
                detailTemplate = null;
                target = null;
                WriteItems(band.Items, paragraph, losses);
            }
        }
    }

    private void WriteRow(ReportFlowTableRow source, RtfTableRow target, SectionLosses losses, int depth) {
        double width = 0;
        int previous = 0;
        for (int column = 0; column < source.Cells.Count; column++) {
            width += source.ColumnWidths[column];
            int boundary = Twips(width, losses.Location, minimum: previous + 1L);
            var cell = target.AddCell(boundary);
            WriteBands(source.Cells[column], cell.AddParagraph, cell.AddTable, losses, depth + 1);
            previous = boundary;
        }
    }

    private static bool TryDetailFields(ReportBand band, out PlacedReportText[] fields) {
        fields = Array.Empty<PlacedReportText>();
        if (band.Items.Count < 2 || band.Items.Any(item => item is not (PlacedReportRule
            or PlacedReportText { FlowLabel.Length: > 0, DependsOnPage: false }))) return false;
        fields = band.Items.OfType<PlacedReportText>().OrderBy(text => text.Rectangle.Left).ToArray();
        if (fields.Length < 2) return false;
        double top = fields[0].Rectangle.Top;
        double bottom = top + fields[0].Rectangle.Height;
        double shortest = fields[0].Rectangle.Height;
        double right = 0;
        foreach (var field in fields) {
            var rectangle = field.Rectangle;
            if (rectangle.Left < right - 0.05) return false;
            top = Math.Max(top, rectangle.Top);
            bottom = Math.Min(bottom, rectangle.Top + rectangle.Height);
            shortest = Math.Min(shortest, rectangle.Height);
            right = rectangle.Left + rectangle.Width;
        }
        return bottom - top >= shortest / 2;
    }

    private static void CheckTableDepth(int depth, string location) {
        if (depth > 15) {
            throw new ReportException("REPORT_RTF_TABLE_DEPTH", location, "The editable RTF profile supports up to 15 table levels.");
        }
    }

    private static bool SameColumns(PlacedReportText[] first, PlacedReportText[] second) {
        if (first.Length != second.Length) return false;
        for (int index = 0; index < first.Length; index++) {
            var previous = first[index];
            var current = second[index];
            if (!StringComparer.Ordinal.Equals(previous.FlowLabel, current.FlowLabel)
                || previous.Rectangle.Left != current.Rectangle.Left || previous.Rectangle.Width != current.Rectangle.Width) return false;
        }
        return true;
    }

    private static void WriteDetailHeadings(PlacedReportText[] fields, RtfTableRow row, string location) {
        row.RepeatHeader = true;
        int previous = 0;
        foreach (var field in fields) {
            previous = Twips(field.Rectangle.Left + field.Rectangle.Width, location, minimum: previous + 1L);
            row.AddCell(previous).AddParagraph().AddText(Text(field.FlowLabel!, location)).Bold = true;
        }
    }

    private void WriteDetailRow(PlacedReportText[] fields, RtfTableRow row, SectionLosses losses) {
        int previous = 0;
        foreach (var field in fields) {
            _token.ThrowIfCancellationRequested();
            previous = Twips(field.Rectangle.Left + field.Rectangle.Width, losses.Location, minimum: previous + 1L);
            var cell = row.AddCell(previous);
            RecordTextLoss(field, losses);
            if (field.ReadingValue.Length != 0) WriteText(field, cell.AddParagraph(), losses.Location, writeLabel: false);
        }
    }
}
