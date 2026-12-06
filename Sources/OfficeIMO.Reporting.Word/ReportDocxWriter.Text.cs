using System.Globalization;
using System.Xml;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private void WriteItems(int parent, IReadOnlyList<PlacedReportItem> items, SectionLosses losses) {
        foreach (var item in items.OrderBy(item => item.Rectangle.Top).ThenBy(item => item.Rectangle.Left)) {
            _token.ThrowIfCancellationRequested();
            switch (item) {
                case PlacedReportText text:
                    RecordTextLoss(text, losses);
                    if (text.IsFlowVisible) WriteText(Append(parent, "p"), text, losses.Location);
                    break;
                case PlacedReportImage image:
                    WritePicture(Append(parent, "p"), image, losses);
                    break;
                case PlacedReportRule or PlacedReportFilledBox:
                    losses.Geometry = true;
                    break;
                default:
                    throw new ReportException("REPORT_DOCX_ITEM", losses.Location, "The editable DOCX profile cannot represent a report item.");
            }
        }
    }

    private static void RecordTextLoss(PlacedReportText text, SectionLosses losses) {
        losses.PageFields |= text.DependsOnPage;
        losses.MaskedText |= text.ReadingTextIsMasked && text.Value.Length != 0;
        losses.FixedText |= text.HasFixedTextOverflow && text.ReadingValue.Length != 0;
        losses.Geometry |= text.Appearance is { Frame: true } or { Shadow: true }
            || text.Decoration.Top != ReportLineStyle.None || text.Decoration.Bottom != ReportLineStyle.None;
    }

    private void WriteText(int paragraph, PlacedReportText source, string location, bool writeLabel = true) {
        string? alignment = source.Alignment switch {
            ReportTextAlignment.Right => "right",
            ReportTextAlignment.Center => "center",
            ReportTextAlignment.Justify => "both",
            _ => null
        };
        if (alignment is not null) Property(Append(paragraph, "pPr"), "jc", alignment);
        if (writeLabel && source.FlowLabel is { Length: > 0 } label) WriteHeading(paragraph, label + ": ", location);
        int parent = paragraph;
        if (source.Hyperlink is { } target) {
            parent = Append(paragraph, "hyperlink");
            Attribute(parent, "id", AddExternalLink(target, source.ToolTip), Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships);
            if (source.ToolTip is { } hint) Attribute(parent, "tooltip", hint);
        }
        foreach (var part in source.ReadingRuns) WriteTextRun(parent, source, part, location);
    }

    private string AddExternalLink(string target, string? hint) {
        Charge((long)target.Length + (hint?.Length ?? 0));
        return _package.AddRelationship(MainPart, Core.Internal.OpenXml.OfficeXmlNamespaces.TransitionalRelationshipTypePrefix
            + "hyperlink", target, external: true);
    }

    private void WriteTextRun(int paragraph, PlacedReportText source, PlacedReportTextRun part, string location) {
        int run = Append(paragraph, "r");
        int format = Append(run, "rPr");
        SetFont(format, source.Appearance.FontFamily ?? "Arial", location);
        if (part.Bold || source.IsFieldHeading) Append(format, "b");
        if (source.Appearance.Italic) Append(format, "i");
        if (part.TextRgb is int rgb) Property(format, "color", Color(rgb));
        double halfPoints = Math.Round(source.FontSize * 2, MidpointRounding.AwayFromZero);
        if (!(halfPoints >= 2 && halfPoints <= 3277)) {
            throw new ReportException("REPORT_DOCX_FONT", location, "Word requires font sizes from 2 through 3277 half-points.");
        }
        Property(format, "sz", Number((int)halfPoints));
        Property(format, "szCs", Number((int)halfPoints));
        if (source.Decoration.Underline) Property(format, "u", "single");
        if (source.Appearance.BackgroundRgb is int fill) {
            int shading = Append(format, "shd");
            Attribute(shading, "val", "clear");
            Attribute(shading, "fill", Color(fill));
        }
        WriteRunContent(run, part.Text, location);
    }

    private void WriteHeading(int paragraph, string text, string location) {
        int run = Append(paragraph, "r");
        int format = Append(run, "rPr");
        SetFont(format, "Arial", location);
        Append(format, "b");
        WriteRunContent(run, text, location);
    }

    private void SetFont(int format, string family, string location) {
        VerifyText(family, location);
        int fonts = Append(format, "rFonts");
        Attribute(fonts, "ascii", family);
        Attribute(fonts, "hAnsi", family);
        Attribute(fonts, "eastAsia", family);
        Attribute(fonts, "cs", family);
    }

    private void WriteRunContent(int run, string value, string location) {
        Charge(value.Length);
        VerifyText(value, location);
        int start = 0;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character is not ('\r' or '\n' or '\t')) continue;
            WriteTextSegment(run, value, start, index - start);
            Append(run, character == '\t' ? "tab" : "br");
            if (character == '\r' && index + 1 < value.Length && value[index + 1] == '\n') index++;
            start = index + 1;
        }
        WriteTextSegment(run, value, start, value.Length - start);
    }

    private void WriteTextSegment(int run, string text, int start, int count) {
        if (count == 0) return;
        int node = Append(run, "t");
        Attribute(node, "space", "preserve", Core.Internal.OpenXml.OfficeXmlNamespaces.Xml);
        _document.SetInnerText(node, start == 0 && count == text.Length ? text : text.Substring(start, count));
    }

    private static void VerifyText(string value, string location) {
        try {
            XmlConvert.VerifyXmlChars(value);
        } catch (XmlException ex) {
            throw new ReportException("REPORT_DOCX_TEXT", location, "The report contains invalid editable text.", ex);
        }
    }

    private static string Color(int rgb) => (rgb & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
}
