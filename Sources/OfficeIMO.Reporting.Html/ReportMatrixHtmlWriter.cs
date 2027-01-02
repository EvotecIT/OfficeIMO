using System.Globalization;
using System.Xml;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Html;

/// <summary>One reading table per grouped matrix, followed by the same pages as a fixed HTML save.</summary>
internal sealed class ReportMatrixHtmlWriter(XmlWriter writer, CancellationToken token) {
    private const string Styles = """
        body{background:#fff}
        .report-print{display:none}
        .report-reading p{margin:0;white-space:pre}
        .report-reading th{text-align:left;font-weight:normal}
        .report-reading td{font-variant-numeric:tabular-nums}
        .report-reading thead{border-bottom:2px solid #8794a6}
        .report-reading tbody+tbody tr:first-child>*{border-top:2px solid #8794a6}
        .report-reading .report-table:focus-visible{outline:2px solid #245e8a;outline-offset:2px}
        """;

    internal void Write(IReadOnlyList<ReportFlowSection> sections, ReportFixedHtmlWriter pages, string language) {
        string css = pages.PageStyles + "@media screen{" + ReportFlowHtmlWriter.Styles + Styles
            + "}@media print{.report-reading{display:none}.report-print{display:block}}";
        ReportFlowHtmlWriter.StartDocument(writer, language, css);
        writer.WriteStartElement("div");
        writer.WriteAttributeString("class", "report-reading");
        foreach (var section in sections) {
            token.ThrowIfCancellationRequested();
            if (section.Header.Items.Count != 0 || section.Footer is { Items.Count: > 0 } || section.Body.Count < 2) throw InvalidGrid();
            WriteTable(section.Body);
        }
        writer.WriteFullEndElement();
        writer.WriteStartElement("div");
        writer.WriteAttributeString("class", "report-print");
        pages.WritePages();
        writer.WriteFullEndElement();
        writer.WriteFullEndElement();
        writer.WriteFullEndElement();
        writer.WriteFullEndElement();
    }

    private void WriteTable(IReadOnlyList<ReportBand> bands) {
        var header = bands[0].FlowRow ?? throw InvalidGrid();
        var columns = header.ColumnGroups ?? throw InvalidGrid();
        string name = header.TableName;
        ReportFlowHtmlProjection.ValidateText(name, "Cross-tab");
        writer.WriteStartElement("div");
        writer.WriteAttributeString("class", "report-table");
        writer.WriteAttributeString("role", "region");
        writer.WriteAttributeString("tabindex", "0");
        writer.WriteAttributeString("aria-label", name);
        writer.WriteStartElement("table");
        writer.WriteAttributeString("aria-label", name);
        WriteHeader(header, columns);

        int remaining = 0;
        for (int i = 1; i < bands.Count; i++) {
            token.ThrowIfCancellationRequested();
            var row = bands[i].FlowRow ?? throw InvalidGrid();
            if (row.TableName != name || row.Cells.Count != header.Cells.Count || row.ColumnGroups is not null) throw InvalidGrid();
            if (remaining == 0) {
                if (row.GroupRows <= 0 || row.GroupRows > 65534 / 2 || row.GroupRows > bands.Count - i) throw InvalidGrid();
                writer.WriteStartElement("tbody");
                remaining = row.GroupRows;
            } else if (row.GroupRows != 0) {
                throw InvalidGrid();
            }
            WriteMeasures(row, grandTotal: i == 1);
            if (--remaining == 0) writer.WriteFullEndElement();
        }
        writer.WriteFullEndElement();
        writer.WriteFullEndElement();
    }

    private void WriteHeader(ReportFlowTableRow header, IReadOnlyList<ReportFlowColumnGroup> columns) {
        // The three stubs hold the two row headings and the measure caption.
        ColumnGroup(3);
        ColumnGroup(1);
        int width = 4;
        foreach (var group in columns) {
            token.ThrowIfCancellationRequested();
            if (group.Span is < 1 or > 1000 || group.Span > header.Cells.Count - width) throw InvalidGrid();
            ColumnGroup(group.Span);
            width += group.Span;
        }
        if (width != header.Cells.Count) throw InvalidGrid();

        writer.WriteStartElement("thead");
        writer.WriteStartElement("tr");
        int levels = columns.Count == 0 ? 1 : 2;
        Cell(null, null, levels, 3);
        var total = header.Cells[3][0];
        Cell(total, "col", levels);
        foreach (var group in columns) Cell(group.Heading, "colgroup", colspan: group.Span);
        writer.WriteFullEndElement();
        if (columns.Count != 0) {
            writer.WriteStartElement("tr");
            int index = 4;
            foreach (var group in columns) {
                // In the flat table the first cell combines the parent and subtotal.
                // With a real parent span only the subtotal belongs in the second row.
                for (int i = 0; i < group.Span; i++, index++) Cell(i == 0 ? total : header.Cells[index][0], "col");
            }
            writer.WriteFullEndElement();
        }
        writer.WriteFullEndElement();
    }

    private void ColumnGroup(int span) {
        writer.WriteStartElement("colgroup");
        writer.WriteAttributeString("span", span.ToString(CultureInfo.InvariantCulture));
        writer.WriteFullEndElement();
    }

    private void WriteMeasures(ReportFlowTableRow row, bool grandTotal) {
        for (int measure = 0; measure < 2; measure++) {
            writer.WriteStartElement("tr");
            if (measure == 0) {
                if (row.GroupRows > 0) Cell(row.Cells[0][0], "rowgroup", row.GroupRows * 2, grandTotal ? 2 : 1);
                if (!grandTotal) Cell(row.Cells[1][0], "row", 2);
            }
            Cell(row.Cells[2][measure], "row");
            for (int i = 3; i < row.Cells.Count; i++) Cell(row.Cells[i][measure], null);
            writer.WriteFullEndElement();
        }
    }

    private void Cell(ReportBand? band, string? scope, int rowspan = 1, int colspan = 1) {
        token.ThrowIfCancellationRequested();
        writer.WriteStartElement(scope is null ? "td" : "th");
        if (scope is not null) writer.WriteAttributeString("scope", scope);
        if (colspan != 1) writer.WriteAttributeString("colspan", colspan.ToString(CultureInfo.InvariantCulture));
        if (rowspan != 1) writer.WriteAttributeString("rowspan", rowspan.ToString(CultureInfo.InvariantCulture));
        if (band is not null) {
            if (band.FlowRow is not null || band.Items.Count != 1 || band.Items[0] is not PlacedReportText text
                || text.DependsOnPage || text.ReadingTextIsMasked || text.FlowLabel is not null) throw InvalidGrid();
            ReportFlowHtmlProjection.ValidateText(text.Value, "Cross-tab");
            // The print layer has a white page and no section fill. Don't reveal
            // white-on-white content when selecting a contrasting screen background.
            if (text.Appearance is { TextRgb: 0xffffff, BackgroundRgb: null } && text.Value.Length != 0) throw InvalidGrid();
            string style = ReportFixedHtmlWriter.Alignment(text.Alignment);
            if (text.Appearance.NeedsDarkReadingBackground) style += "background-color:#000;";
            if (style.Length != 0) writer.WriteAttributeString("style", style);
            ReportFlowHtmlWriter.WriteText(writer, "p", text);
        }
        writer.WriteFullEndElement();
    }

    private static ReportException InvalidGrid() => new("REPORT_HTML_MATRIX", "Cross-tab",
        "The table has content or heading spans that cannot be represented in the reading view.");
}
