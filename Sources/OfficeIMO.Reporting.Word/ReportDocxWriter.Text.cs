using System.Xml;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Word;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private void WriteItems(Story story, IReadOnlyList<PlacedReportItem> items, SectionLosses losses) {
        foreach (var item in items.OrderBy(item => item.Rectangle.Top).ThenBy(item => item.Rectangle.Left)) {
            _token.ThrowIfCancellationRequested();
            switch (item) {
                case PlacedReportText text:
                    RecordTextLoss(text, losses);
                    if (text.IsFlowVisible) WriteText(story.AddParagraph(), text, losses.Location);
                    break;
                case PlacedReportImage image:
                    WritePicture(story.AddParagraph(), image, losses);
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

    private void WriteText(WordParagraph paragraph, PlacedReportText source, string location, bool writeLabel = true) {
        OfficeAlignment? alignment = source.Alignment switch {
            ReportTextAlignment.Right => OfficeAlignment.Right,
            ReportTextAlignment.Center => OfficeAlignment.Center,
            ReportTextAlignment.Justify => OfficeAlignment.Justify,
            _ => null
        };
        if (alignment is not null) paragraph.Alignment = alignment;
        if (writeLabel && source.FlowLabel is { Length: > 0 } label) WriteHeading(paragraph, label + ": ", location);
        WordHyperlink? link = source.Hyperlink is { } target ? AddLink(paragraph, target, source.ToolTip, location) : null;
        bool first = true;
        foreach (var part in source.ReadingRuns) {
            // A new link already holds one empty run for the first part.
            var run = link is null ? paragraph.AddText(string.Empty) : first ? link.Runs[0] : link.AddText(string.Empty);
            first = false;
            WriteTextRun(run, source, part, location);
        }
    }

    private WordHyperlink AddLink(WordParagraph paragraph, string target, string? hint, string location) {
        Charge((long)target.Length + (hint?.Length ?? 0));
        VerifyText(target, location);
        if (hint is not null) VerifyText(hint, location);
        return WordHyperlink.AddHyperlink(paragraph, string.Empty, new Uri(target, UriKind.Absolute), new WordHyperlinkOptions { Tooltip = hint ?? string.Empty });
    }

    private void WriteTextRun(WordParagraph run, PlacedReportText source, PlacedReportTextRun part, string location) {
        double halfPoints = Math.Round(source.FontSize * 2, MidpointRounding.AwayFromZero);
        if (!(halfPoints >= 2 && halfPoints <= 3277)) {
            throw new ReportException("REPORT_DOCX_FONT", location, "Word requires font sizes from 2 through 3277 half-points.");
        }
        SetText(run, part.Text, source.Appearance.FontFamily ?? "Arial", location);
        if (part.Bold || source.IsFieldHeading) run.Bold = true;
        if (source.Appearance.Italic || part.Italic) run.Italic = true;
        if (part.TextRgb is int rgb) run.Color = Color(rgb);
        run.FontSize = OfficeLength.Points(halfPoints / 2);
        run.FontSizeComplexScript = OfficeLength.Points(halfPoints / 2);
        if (source.Decoration.Underline || part.Underline) run.UnderlineStyle = OfficeTextDecorationStyle.Single;
        if (source.Appearance.BackgroundRgb is int fill) run.BackgroundColor = Color(fill);
    }

    private void WriteHeading(WordParagraph paragraph, string text, string location) {
        var run = paragraph.AddText(string.Empty);
        SetText(run, text, "Arial", location);
        run.Bold = true;
    }

    /// <summary>Writes run text, where tabs and line breaks become Word tab and break characters inside the run.</summary>
    private void SetText(WordParagraph run, string value, string family, string location) {
        Charge(value.Length + family.Length + 16L);
        VerifyText(family, location);
        VerifyText(value, location);
        run.FontFamily = family;
        if (value.Length != 0) run.Text = value;
    }

    private static void VerifyText(string value, string location) {
        try {
            XmlConvert.VerifyXmlChars(value);
        } catch (XmlException ex) {
            throw new ReportException("REPORT_DOCX_TEXT", location, "The report contains invalid editable text.", ex);
        }
    }

    private static OfficeColor Color(int rgb) => OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
}
