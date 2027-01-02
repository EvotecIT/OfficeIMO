using System.Xml;
using OfficeIMO.Reporting.Data;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Html;

internal sealed class ReportFlowHtmlWriter {
    internal const string Styles = """
        :root{font:1rem/1.5 system-ui,sans-serif;color:#172131;background:#fff}
        body{max-width:72rem;margin:auto;padding:clamp(.75rem,4vw,2rem);overflow-wrap:anywhere}
        .report-band{display:flex;flex-wrap:wrap;align-items:baseline;gap:.25rem 1.25rem}
        .report-band p{margin:.25rem 0;white-space:pre-wrap;min-width:0}
        .report-field{min-width:0;margin:.25rem 0}
        .report-field dt{font-size:.875rem;color:#354454}
        .report-field dd{margin:0;white-space:pre-wrap}
        .report-band img{max-width:100%;height:auto;align-self:start}
        .report-picture-link{display:block;max-width:100%;min-width:0;align-self:start}
        .report-table{overflow-x:auto;margin-block:.75rem}
        table{width:100%;border-collapse:collapse}
        th,td{border:1px solid #d5dce3;padding:.25rem .5rem;vertical-align:top}
        td>.report-table{margin-block:0}
        header,footer{margin-block:1rem}
        aside{margin-block-start:2rem;color:#354454}
        """;

    private readonly XmlWriter _writer;
    private readonly ReportFlowHtmlProjection _projection;
    private readonly CancellationToken _token;

    private ReportFlowHtmlWriter(XmlWriter writer, ReportFlowHtmlProjection projection, CancellationToken token) {
        _writer = writer;
        _projection = projection;
        _token = token;
    }

    internal static ReportWritten Write(ReportResult source, Stream destination, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ReportFlowHtmlProjection? projection = source.HasPrintableTables ? null : new ReportFlowHtmlProjection(source.FlowSections, token);
        string language = source.Culture.Name.Length == 0 ? "en" : source.Culture.Name;
        using (var writer = XmlWriter.Create(destination, new XmlWriterSettings {
            Encoding = ReportDataValue.Utf8,
            OmitXmlDeclaration = true,
            CloseOutput = false
        })) {
            if (source.HasPrintableTables) {
                var pages = new ReportFixedHtmlWriter(writer, source.Pages, token);
                new ReportMatrixHtmlWriter(writer, token).Write(source.FlowSections, pages, language);
            } else {
                new ReportFlowHtmlWriter(writer, projection!, token).WriteDocument(source.FlowSections, language);
            }
        }
        return new ReportWritten(source.FlowSections.Count, projection?.Diagnostics);
    }

    internal static void StartDocument(XmlWriter writer, string language, string styles) {
        writer.WriteDocType("html", null, null, null);
        writer.WriteStartElement("html");
        writer.WriteAttributeString("lang", language);
        writer.WriteStartElement("head");
        writer.WriteStartElement("meta");
        writer.WriteAttributeString("charset", "utf-8");
        writer.WriteEndElement();
        writer.WriteStartElement("meta");
        writer.WriteAttributeString("name", "viewport");
        writer.WriteAttributeString("content", "width=device-width, initial-scale=1");
        writer.WriteEndElement();
        writer.WriteElementString("title", "Report");
        // A style sheet is raw text in HTML; escaping would turn the child combinator into "&gt;".
        writer.WriteStartElement("style");
        writer.WriteRaw(styles);
        writer.WriteFullEndElement();
        writer.WriteFullEndElement();
        writer.WriteStartElement("body");
        writer.WriteStartElement("main");
        writer.WriteAttributeString("aria-label", "Report");
    }

    private void WriteDocument(IReadOnlyList<ReportFlowSection> sections, string language) {
        StartDocument(_writer, language, Styles);
        foreach (var section in sections) {
            _token.ThrowIfCancellationRequested();
            _writer.WriteStartElement("section");
            WritePageBand("header", section.Header);
            WriteBands(section.Body);
            WritePageBand("footer", section.Footer);
            _writer.WriteFullEndElement();
        }
        _writer.WriteFullEndElement();
        WriteDiagnostics();
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
    }

    private void WritePageBand(string tag, ReportBand? band) {
        if (band is null || !band.Items.Any(IsVisible)) return;
        _writer.WriteStartElement(tag);
        WriteItems(band.Items);
        _writer.WriteFullEndElement();
    }

    private void WriteBands(IReadOnlyList<ReportBand> bands) {
        string? activeTable = null;
        foreach (var band in bands) {
            _token.ThrowIfCancellationRequested();
            string? tableName = band.FlowRow?.TableName;
            if (!StringComparer.Ordinal.Equals(activeTable, tableName)) {
                if (activeTable is not null) EndTable();
                if (tableName is not null) StartTable(tableName);
                activeTable = tableName;
            }
            if (band.FlowRow is { } row) WriteRow(row);
            else WriteItems(band.Items);
        }
        if (activeTable is not null) EndTable();
    }

    private void StartTable(string name) {
        _writer.WriteStartElement("div");
        _writer.WriteAttributeString("class", "report-table");
        _writer.WriteStartElement("table");
        _writer.WriteAttributeString("aria-label", name);
        _writer.WriteStartElement("tbody");
    }

    private void EndTable() {
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
    }

    private void WriteRow(ReportFlowTableRow row) {
        _writer.WriteStartElement("tr");
        foreach (var cell in row.Cells) {
            _token.ThrowIfCancellationRequested();
            _writer.WriteStartElement("td");
            WriteBands(cell);
            _writer.WriteFullEndElement();
        }
        _writer.WriteFullEndElement();
    }

    private void WriteItems(IReadOnlyList<PlacedReportItem> items) {
        if (!items.Any(IsVisible)) return;
        _writer.WriteStartElement("div");
        _writer.WriteAttributeString("class", "report-band");
        foreach (var item in items.OrderBy(item => item.Rectangle.Top).ThenBy(item => item.Rectangle.Left)) {
            _token.ThrowIfCancellationRequested();
            switch (item) {
                case PlacedReportText text when IsVisible(text):
                    if (text.FlowLabel is { } label) WriteField(label, text);
                    else WriteText(_writer, "p", text);
                    break;
                case PlacedReportImage image:
                    WriteImage(image);
                    break;
            }
        }
        _writer.WriteFullEndElement();
    }

    private static bool IsVisible(PlacedReportItem item) => item is PlacedReportImage or PlacedReportText { IsFlowVisible: true };

    private void WriteField(string label, PlacedReportText text) {
        _writer.WriteStartElement("dl");
        _writer.WriteAttributeString("class", "report-field");
        _writer.WriteElementString("dt", label);
        WriteText(_writer, "dd", text);
        _writer.WriteFullEndElement();
    }

    internal static void WriteText(XmlWriter writer, string tag, PlacedReportText text) {
        writer.WriteStartElement(tag);
        if (text.ToolTip is { } toolTip) writer.WriteAttributeString("title", toolTip);
        bool justified = text.Alignment == ReportTextAlignment.Justify;
        if (justified || text.Appearance.TextRgb.HasValue || text.Appearance.BackgroundRgb.HasValue || text.Decoration.Underline) {
            string style = CssColor("color", text.Appearance.TextRgb) + CssColor("background-color", text.Appearance.BackgroundRgb)
                + (text.Decoration.Underline ? "text-decoration:underline;" : string.Empty)
                + (justified ? FormattableString.Invariant($"max-width:{text.Rectangle.Width:R}pt;text-align:justify;") : string.Empty);
            writer.WriteAttributeString("style", style);
        }
        if (text.Hyperlink is { } target) {
            writer.WriteStartElement("a");
            writer.WriteAttributeString("href", target);
            writer.WriteAttributeString("style", "color:inherit;text-decoration:inherit");
        }
        if (text.Appearance.Italic) writer.WriteStartElement("em");
        foreach (var run in text.ReadingRuns) {
            bool changedInk = run.TextRgb != text.Appearance.TextRgb;
            if (changedInk) {
                writer.WriteStartElement("span");
                writer.WriteAttributeString("style", CssColor("color", run.TextRgb));
            }
            bool bold = run.Bold || text.IsFieldHeading;
            if (run.Italic && !text.Appearance.Italic) writer.WriteStartElement("em");
            if (run.Underline && !text.Decoration.Underline) writer.WriteStartElement("u");
            if (bold) writer.WriteStartElement("strong");
            writer.WriteString(run.Text);
            if (bold) writer.WriteFullEndElement();
            if (run.Underline && !text.Decoration.Underline) writer.WriteFullEndElement();
            if (run.Italic && !text.Appearance.Italic) writer.WriteFullEndElement();
            if (changedInk) writer.WriteFullEndElement();
        }
        if (text.Appearance.Italic) writer.WriteFullEndElement();
        if (text.Hyperlink is not null) writer.WriteFullEndElement();
        writer.WriteFullEndElement();
    }

    private static string CssColor(string property, int? color) => color is int rgb
        ? FormattableString.Invariant($"{property}:#{rgb & 0xFFFFFF:X6};") : string.Empty;

    private void WriteImage(PlacedReportImage image) {
        if (image.Hyperlink is { } target) {
            _writer.WriteStartElement("a");
            _writer.WriteAttributeString("class", "report-picture-link");
            _writer.WriteAttributeString("href", target);
            if (image.ToolTip is { } hint) _writer.WriteAttributeString("title", hint);
        }
        _writer.WriteStartElement("img");
        _writer.WriteAttributeString("alt", image.ToolTip ?? image.Hyperlink ?? string.Empty);
        _writer.WriteAttributeString("style", FormattableString.Invariant(
            $"width:{image.Rectangle.Width:R}pt;aspect-ratio:{image.Rectangle.Width:R} / {image.Rectangle.Height:R};object-fit:fill"));
        _writer.WriteStartAttribute("src");
        _writer.WriteString("data:" + _projection.ImageMimeType(image) + ";base64,");
        _writer.WriteBase64(image.Bytes, 0, image.Bytes.Length);
        _writer.WriteEndAttribute();
        _writer.WriteEndElement();
        if (image.Hyperlink is not null) _writer.WriteFullEndElement();
    }

    private void WriteDiagnostics() {
        _writer.WriteStartElement("aside");
        _writer.WriteElementString("h2", "Layout changes");
        _writer.WriteStartElement("ul");
        foreach (var diagnostic in _projection.Diagnostics) {
            _writer.WriteStartElement("li");
            _writer.WriteAttributeString("data-code", diagnostic.Code);
            _writer.WriteString(diagnostic.Message);
            _writer.WriteFullEndElement();
        }
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
    }
}
