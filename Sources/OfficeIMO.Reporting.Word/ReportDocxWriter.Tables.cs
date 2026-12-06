using OfficeIMO.Reporting.Model;
using OfficeIMO.Word;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private void WriteBands(Story story, IReadOnlyList<ReportBand> bands, SectionLosses losses) {
        TableTarget? table = null;
        string? activeName = null;
        PlacedReportText[]? detailTemplate = null;
        foreach (var band in bands) {
            _token.ThrowIfCancellationRequested();
            if (band.FlowRow is { } row) {
                var widths = ColumnWidths(row.ColumnWidths, losses.Location);
                if (table is null || !StringComparer.Ordinal.Equals(activeName, row.TableName)) {
                    activeName = row.TableName;
                    table = CreateTable(story, widths);
                }
                detailTemplate = null;
                WriteRow(table, row, losses);
            } else if (ReportEditableDetail.TryGetFields(band, out var fields)) {
                if (table is null || detailTemplate is null || !ReportEditableDetail.SameColumns(detailTemplate, fields)) {
                    detailTemplate = fields;
                    table = CreateTable(story, DetailWidths(fields, losses.Location));
                    WriteDetailHeadings(table, fields, losses.Location);
                }
                activeName = null;
                losses.DetailTable = true;
                losses.Geometry |= band.Items.Any(item => item is PlacedReportRule);
                WriteDetailRow(table, fields, losses);
            } else {
                table = null;
                activeName = null;
                detailTemplate = null;
                WriteItems(story, band.Items, losses);
            }
        }
    }

    private TableTarget CreateTable(Story story, int[] widths) {
        Charge(widths.Length + 1L);
        var table = story.AddTable(widths.Length);
        table.Style = null;
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Width = WordTableWidth.Length(Length(widths.Sum()));
        table.GridColumnWidth = widths.Select(Length).ToList();
        // Report tables carry no borders; without an explicit top edge Word's nested-table fallback would draw one.
        if (story.IsCell) table.StyleDetails!.CustomBorders(topStyle: WordBorderStyle.None);
        return new TableTarget(table, widths);
    }

    private void WriteRow(TableTarget table, ReportFlowTableRow source, SectionLosses losses) {
        var cells = table.AddRow(this);
        for (int column = 0; column < source.Cells.Count; column++) {
            WriteBands(new Story(cells[column]), source.Cells[column], losses);
        }
    }

    private void WriteDetailHeadings(TableTarget table, PlacedReportText[] fields, string location) {
        var cells = table.AddRow(this);
        cells[0].Parent.RepeatHeaderRowAtTheTopOfEachPage = true;
        for (int column = 0; column < fields.Length; column++) {
            WriteHeading(new Story(cells[column]).AddParagraph(), fields[column].FlowLabel!, location);
        }
    }

    private void WriteDetailRow(TableTarget table, PlacedReportText[] fields, SectionLosses losses) {
        var cells = table.AddRow(this);
        for (int column = 0; column < fields.Length; column++) {
            var field = fields[column];
            var paragraph = new Story(cells[column]).AddParagraph();
            RecordTextLoss(field, losses);
            if (field.IsFlowVisible) WriteText(paragraph, field, losses.Location, writeLabel: false);
        }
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

    /// <summary>A body or table cell that receives report paragraphs and tables in reading order.</summary>
    private sealed class Story {
        private readonly WordDocument? _document;
        private readonly WordTableCell? _cell;
        // A new cell holds an empty paragraph that the first content replaces.
        private bool _placeholder;
        private bool _endsWithTable;

        internal Story(WordDocument document) => _document = document;

        internal Story(WordTableCell cell) {
            _cell = cell;
            _placeholder = true;
        }

        internal bool IsCell => _cell is not null;

        internal void StartSection() => _endsWithTable = false;

        internal WordParagraph AddParagraph() {
            _endsWithTable = false;
            if (_cell is null) return _document!.AddParagraph();
            bool replace = _placeholder;
            _placeholder = false;
            return _cell.AddParagraph(paragraph: null, removeExistingParagraphs: replace);
        }

        internal WordTable AddTable(int columns) {
            WordTable table;
            if (_cell is null) {
                // Word joins adjacent tables, so consecutive report tables keep a minimal paragraph between them.
                if (_endsWithTable) {
                    var separator = _document!.AddParagraph();
                    separator.LineSpacingBefore = OfficeLength.Zero;
                    separator.LineSpacingAfter = OfficeLength.Zero;
                    separator.LineSpacing = WordLineSpacing.Exact(OfficeLength.Points(1));
                }
                table = _document!.AddTable(1, columns);
            } else {
                // A nested table is followed by the paragraph Word requires before the cell ends.
                table = _cell.AddTable(1, columns, removePrecedingParagraph: _placeholder);
                _placeholder = false;
                _cell.MarginTop ??= OfficeLength.Zero;
                _cell.MarginBottom ??= OfficeLength.Zero;
            }
            _endsWithTable = true;
            return table;
        }
    }

    private sealed class TableTarget(WordTable table, int[] widths) {
        private WordTableRow? _first = table.Rows[0];

        internal IReadOnlyList<WordTableCell> AddRow(ReportDocxWriter writer) {
            writer.Charge(widths.Length + 1L);
            var row = _first ?? table.AddRow(widths.Length);
            _first = null;
            var cells = row.Cells;
            for (int column = 0; column < widths.Length; column++) cells[column].Width = WordTableWidth.Length(Length(widths[column]));
            return cells;
        }
    }
}
