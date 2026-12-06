using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private void WriteBands(int parent, IReadOnlyList<ReportBand> bands, SectionLosses losses) {
        int table = OfficeXmlTree.NoNode;
        string? activeName = null;
        PlacedReportText[]? detailTemplate = null;
        foreach (var band in bands) {
            _token.ThrowIfCancellationRequested();
            if (band.FlowRow is { } row) {
                var widths = ColumnWidths(row.ColumnWidths, losses.Location);
                if (table == OfficeXmlTree.NoNode || !StringComparer.Ordinal.Equals(activeName, row.TableName)) {
                    activeName = row.TableName;
                    table = WriteTable(parent, widths);
                }
                detailTemplate = null;
                WriteRow(table, row, widths, losses);
            } else if (ReportEditableDetail.TryGetFields(band, out var fields)) {
                var widths = DetailWidths(fields, losses.Location);
                if (detailTemplate is null || !ReportEditableDetail.SameColumns(detailTemplate, fields)) {
                    detailTemplate = fields;
                    table = WriteTable(parent, widths);
                    WriteDetailHeadings(table, fields, widths, losses.Location);
                }
                activeName = null;
                losses.DetailTable = true;
                losses.Geometry |= band.Items.Any(item => item is PlacedReportRule);
                WriteDetailRow(table, fields, widths, losses);
            } else {
                table = OfficeXmlTree.NoNode;
                activeName = null;
                detailTemplate = null;
                WriteItems(parent, band.Items, losses);
            }
        }
    }

    private int WriteTable(int parent, IReadOnlyList<int> widths) {
        if (EndsWithTable(parent)) AppendSeparator(parent);
        int table = Append(parent, "tbl");
        int properties = Append(table, "tblPr");
        var width = Append(properties, "tblW");
        Attribute(width, "type", "dxa");
        Attribute(width, "w", Number(widths.Sum(value => (long)value)));
        Attribute(Append(properties, "tblLayout"), "type", "fixed");
        int grid = Append(table, "tblGrid");
        foreach (int column in widths) Attribute(Append(grid, "gridCol"), "w", Number(column));
        return table;
    }

    private void WriteRow(int table, ReportFlowTableRow source, IReadOnlyList<int> widths, SectionLosses losses) {
        int row = Append(table, "tr");
        for (int column = 0; column < source.Cells.Count; column++) {
            int cell = WriteCell(row, widths[column]);
            WriteBands(cell, source.Cells[column], losses);
            if (_document.LastChildOf(cell) == _document.FirstChildOf(cell) || EndsWithTable(cell)) AppendSeparator(cell);
        }
    }

    private void WriteDetailHeadings(int table, PlacedReportText[] fields, IReadOnlyList<int> widths, string location) {
        int row = Append(table, "tr");
        Append(Append(row, "trPr"), "tblHeader");
        for (int column = 0; column < fields.Length; column++) {
            int paragraph = Append(WriteCell(row, widths[column]), "p");
            WriteHeading(paragraph, fields[column].FlowLabel!, location);
        }
    }

    private void WriteDetailRow(int table, PlacedReportText[] fields, IReadOnlyList<int> widths, SectionLosses losses) {
        int row = Append(table, "tr");
        for (int column = 0; column < fields.Length; column++) {
            var field = fields[column];
            int paragraph = Append(WriteCell(row, widths[column]), "p");
            RecordTextLoss(field, losses);
            if (field.IsFlowVisible) WriteText(paragraph, field, losses.Location, writeLabel: false);
        }
    }

    private int WriteCell(int row, int width) {
        int cell = Append(row, "tc");
        int size = Append(Append(cell, "tcPr"), "tcW");
        Attribute(size, "type", "dxa");
        Attribute(size, "w", Number(width));
        return cell;
    }

    private void AppendSeparator(int parent) {
        int spacing = Append(Append(Append(parent, "p"), "pPr"), "spacing");
        Attribute(spacing, "before", "0");
        Attribute(spacing, "after", "0");
        Attribute(spacing, "line", "20");
        Attribute(spacing, "lineRule", "exact");
    }

    private bool EndsWithTable(int parent) {
        int child = _document.LastChildOf(parent);
        return child != OfficeXmlTree.NoNode && _document.LocalNameOf(child) == "tbl";
    }

    private static int[] ColumnWidths(IReadOnlyList<double> widths, string location) {
        CheckColumnCount(widths.Count, location);
        var result = new int[widths.Count];
        int previous = 0;
        double offset = 0;
        for (int index = 0; index < result.Length; index++) {
            offset += widths[index];
            int boundary = Twips(offset, location, 1);
            result[index] = ColumnWidth(previous, boundary, location);
            previous = boundary;
        }
        return result;
    }

    private static int[] DetailWidths(IReadOnlyList<PlacedReportText> fields, string location) {
        CheckColumnCount(fields.Count, location);
        var result = new int[fields.Count];
        int previous = 0;
        for (int index = 0; index < result.Length; index++) {
            var rectangle = fields[index].Rectangle;
            int boundary = Twips(rectangle.Left + rectangle.Width, location, 1);
            result[index] = ColumnWidth(previous, boundary, location);
            previous = boundary;
        }
        return result;
    }

    private static int ColumnWidth(int previous, int boundary, string location) =>
        boundary > previous ? boundary - previous : throw new ReportException("REPORT_DOCX_GEOMETRY", location,
            "An editable table column must have positive width at DOCX precision.");

    private static void CheckColumnCount(int count, string location) {
        // Microsoft Word rejects a row containing more than 63 cells.
        if (count is < 1 or > 63) throw new ReportException("REPORT_DOCX_TABLE_COLUMNS", location,
            "A Word table row must have between 1 and 63 editable cells.");
    }
}
