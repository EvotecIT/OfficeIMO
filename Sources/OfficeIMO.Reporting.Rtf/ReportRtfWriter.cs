using System.Diagnostics;
using System.Xml;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Rtf;

namespace OfficeIMO.Reporting.Rtf;

internal sealed partial class ReportRtfWriter {
    private readonly RtfDocument _document = RtfDocument.Create();
    private readonly List<OfficeDiagnostic> _diagnostics = new();
    private readonly Dictionary<byte[], Picture> _pictures = new();
    private readonly Dictionary<string, int> _fontIds = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<int, int> _colorIds = new();
    private readonly CancellationToken _token;
    private long _remainingImageWork;

    private ReportRtfWriter(int workLimit, CancellationToken token) {
        _remainingImageWork = workLimit;
        _token = token;
        // Arial is the only explicit font admitted by the current RDL profile.
        _document.Settings.DefaultFontId = _document.AddFont("Arial");
    }

    internal static OfficeConversionReport Write(ReportResult source, Stream destination, string? path,
        OfficeConversionLossPolicy lossPolicy, CancellationToken token) {
        if (lossPolicy is not (OfficeConversionLossPolicy.Block or OfficeConversionLossPolicy.Allow)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        var timer = Stopwatch.StartNew();
        token.ThrowIfCancellationRequested();
        var writer = new ReportRtfWriter(source.WorkLimit, token);
        writer.WriteSections(source.FlowSections);
        token.ThrowIfCancellationRequested();
        if (lossPolicy == OfficeConversionLossPolicy.Block &&
            writer._diagnostics.Any(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission)) {
            throw new OfficeConversionException("The selected RTF export policy blocks omitted content.",
                new OfficeConversionReport("Prepared report", "RTF", null, 0, timer.Elapsed, writer._diagnostics));
        }
        byte[] bytes;
        try {
            bytes = writer._document.ToBytes(new RtfSaveOptions {
                MaterializeStyleFormatting = false, MaximumCharacters = source.WorkLimit
            }, encoding: null, token);
        } catch (RtfWriteLimitException ex) {
            throw new ReportException("REPORT_WORK_LIMIT", "RTF", "The serialized RTF exceeds the run work limit.", ex);
        }
        token.ThrowIfCancellationRequested();
        ReportResult.WriteBytes(destination, bytes, token);
        return new OfficeConversionReport("Prepared report", "RTF", path, source.FlowSections.Count, timer.Elapsed, writer._diagnostics);
    }

    private void WriteSections(IReadOnlyList<ReportFlowSection> sections) {
        _diagnostics.Add(new OfficeDiagnostic("REPORT_RTF_LAYOUT", OfficeDiagnosticSeverity.Information,
            "Editable paragraphs and tables reflow. Exact positions, band heights and page breaks are omitted.",
            lossKind: OfficeConversionLossKind.Approximation));
        if (sections.Any(section => section.HasDetailColumns)) _diagnostics.Add(ReportFlowSection.ColumnLayoutLoss);
        if (sections.Count == 1) {
            WritePageSetup(_document.PageSetup, sections[0].PageSetup, "Section 1");
            WriteSection(sections[0], _document.AddParagraph, _document.AddTable, "Section 1");
            return;
        }

        for (int index = 0; index < sections.Count; index++) {
            _token.ThrowIfCancellationRequested();
            var source = sections[index];
            var target = _document.AddSection();
            string location = FormattableString.Invariant($"Section {index + 1}");
            WritePageSetup(target.PageSetup, source.PageSetup, location);
            WriteSection(source, target.AddParagraph, target.AddTable, location);
        }
    }

    private void WriteSection(ReportFlowSection source, Func<string?, RtfParagraph> paragraph, Func<int, int, RtfTable> table,
        string location) {
        _token.ThrowIfCancellationRequested();
        var losses = new SectionLosses(location) { Geometry = source.HasSpanningDrawings };
        WriteItems(source.Header.Items, paragraph, losses);
        WriteBands(source.Body, paragraph, table, losses, depth: 1);
        if (source.Footer is { } footer) WriteItems(footer.Items, paragraph, losses);
        if (source.RepeatsPageBands) AddLoss(losses, "REPEATED_BANDS", "Page headers and footers appear once per report section.",
            OfficeConversionLossKind.Approximation);
        if (source.RepeatsGroupHeaders) AddLoss(losses, "REPEATED_GROUP_HEADERS", "Group headers appear once per group.",
            OfficeConversionLossKind.Approximation);
        if (source.HasSectionUnderlay) AddLoss(losses, "SECTION_UNDERLAY", "Underlaid header content appears in the reading order. Its overlap is omitted.",
            OfficeConversionLossKind.Approximation);
        if (losses.Geometry) AddLoss(losses, "DECORATION", "Drawn rules, boxes, frames and shadows are omitted.", OfficeConversionLossKind.Omission);
        if (losses.PageFields) AddLoss(losses, "PAGE_FIELDS", "Page-dependent text, including page numbers and page totals, is omitted.",
            OfficeConversionLossKind.Omission);
        if (losses.ToolTips) AddLoss(losses, "TOOLTIPS", "Tooltips on items without a hyperlink are omitted.",
            OfficeConversionLossKind.Omission);
        if (losses.MaskedText) AddLoss(losses, "MASKED_TEXT", "Text masked by matching foreground and background colors is omitted.",
            OfficeConversionLossKind.Omission);
        if (losses.FixedText) AddLoss(losses, "FIXED_TEXT", "Fixed text boxes can display their full evaluated text.",
            OfficeConversionLossKind.Approximation);
        if (losses.Bitmap) AddLoss(losses, "BITMAP", "Bitmap pictures are re-encoded as PNG.",
            OfficeConversionLossKind.Approximation);
        if (losses.DetailTable) AddLoss(losses, "DETAIL_TABLE", "Aligned detail fields are written as editable tables with labelled columns.",
            OfficeConversionLossKind.Approximation);
    }

    private static void WritePageSetup(RtfPageSetup destination, ReportFlowPageSetup source, string location) {
        int width = Twips(source.Width, location, minimum: 1), height = Twips(source.Height, location, minimum: 1);
        int left = Twips(source.LeftMargin, location), right = Twips(source.RightMargin, location);
        int top = Twips(source.TopMargin, location), bottom = Twips(source.BottomMargin, location);
        if ((long)left + right >= width || (long)top + bottom >= height) {
            throw new ReportException("REPORT_RTF_GEOMETRY", location, "The paper has no editable body area at RTF precision.");
        }
        destination.PaperWidthTwips = width;
        destination.PaperHeightTwips = height;
        destination.MarginLeftTwips = left;
        destination.MarginRightTwips = right;
        destination.MarginTopTwips = top;
        destination.MarginBottomTwips = bottom;
        destination.Landscape = width > height;
    }

    private void WriteItems(IReadOnlyList<PlacedReportItem> items, Func<string?, RtfParagraph> paragraph, SectionLosses losses) {
        foreach (var item in items.OrderBy(item => item.Rectangle.Top).ThenBy(item => item.Rectangle.Left)) {
            _token.ThrowIfCancellationRequested();
            switch (item) {
                case PlacedReportText text:
                    RecordTextLoss(text, losses);
                    if (text.IsFlowVisible) WriteText(text, paragraph(null), losses.Location);
                    break;
                case PlacedReportImage image:
                    WritePicture(image, paragraph(null), losses);
                    break;
                case PlacedReportRule or PlacedReportFilledBox:
                    losses.Geometry = true;
                    break;
                default:
                    throw new ReportException("REPORT_RTF_ITEM", losses.Location, "The editable RTF profile cannot represent a report item.");
            }
        }
    }

    private static void RecordTextLoss(PlacedReportText text, SectionLosses losses) {
        losses.PageFields |= text.DependsOnPage;
        losses.MaskedText |= text.ReadingTextIsMasked && text.Value.Length != 0;
        losses.ToolTips |= HasStandaloneToolTip(text);
        losses.FixedText |= text.HasFixedTextOverflow && text.ReadingValue.Length != 0;
        losses.Geometry |= text.Appearance is { Frame: true } or { Shadow: true }
            || text.Decoration.Top != ReportLineStyle.None || text.Decoration.Bottom != ReportLineStyle.None;
    }

    private void WriteText(PlacedReportText source, RtfParagraph destination, string location, bool writeLabel = true) {
        if (writeLabel && source.FlowLabel is { Length: > 0 } label) destination.AddText(Text(label, location) + ": ").Bold = true;
        destination.Alignment = source.Alignment switch {
            ReportTextAlignment.Right => RtfTextAlignment.Right,
            ReportTextAlignment.Center => RtfTextAlignment.Center,
            ReportTextAlignment.Justify => RtfTextAlignment.Justify,
            _ => RtfTextAlignment.Left
        };
        var targetParagraph = LinkResult(source, destination, location);
        foreach (var part in source.ReadingRuns) WriteTextRun(source, targetParagraph, part, location);
    }

    // RTF carries a screen tip only on a hyperlink field.
    private static bool HasStandaloneToolTip(PlacedReportItem item) => item.Hyperlink is null && item.ToolTip is { Length: > 0 };

    private static RtfParagraph LinkResult(PlacedReportItem source, RtfParagraph destination, string location) {
        if (source.Hyperlink is not { } target) return destination;
        var link = new RtfHyperlinkFieldInfo {
            Target = new Uri(Text(target, location), UriKind.Absolute),
            ScreenTip = source.ToolTip is { } hint ? Text(hint, location) : null
        };
        return destination.AddField(link.ToInstruction()).Result;
    }

    private void WriteTextRun(PlacedReportText source, RtfParagraph destination, PlacedReportTextRun part, string location) {
        var run = destination.AddText(Text(part.Text, location));
        run.FontSize = source.FontSize;
        run.Bold = part.Bold || source.IsFieldHeading;
        run.Italic = source.Appearance.Italic;
        run.Underline = source.Decoration.Underline;
        run.ForegroundColorIndex = ColorId(part.TextRgb);
        run.HighlightColorIndex = ColorId(source.Appearance.BackgroundRgb);
        if (source.Appearance.FontFamily is { Length: > 0 } family) {
            if (!_fontIds.TryGetValue(family, out int fontId)) {
                if (family.IndexOf(';') >= 0 || family.IndexOfAny(new[] { '\r', '\n', '\t' }) >= 0) {
                    throw new ReportException("REPORT_RTF_FONT", location, "An authored font name cannot be represented in the RTF font table.");
                }
                fontId = _document.AddFont(Text(family, location));
                _fontIds.Add(family, fontId);
            }
            run.FontId = fontId;
        }
    }

    private void WritePicture(PlacedReportImage source, RtfParagraph destination, SectionLosses losses) {
        if (!_pictures.TryGetValue(source.Bytes, out Picture picture)) {
            picture = PreparePicture(source.Bytes, losses.Location);
            _pictures.Add(source.Bytes, picture);
        }
        ChargeImage(2 * picture.Bytes.LongLength, losses.Location);
        losses.Bitmap |= picture.Normalized;
        losses.ToolTips |= HasStandaloneToolTip(source);
        var image = LinkResult(source, destination, losses.Location).AddImage(picture.Format, picture.Bytes);
        image.SourceWidth = picture.Width;
        image.SourceHeight = picture.Height;
        image.DesiredWidthTwips = Twips(source.Rectangle.Width, losses.Location, minimum: 1);
        image.DesiredHeightTwips = Twips(source.Rectangle.Height, losses.Location, minimum: 1);
    }

    private Picture PreparePicture(byte[] bytes, string location) {
        ChargeImage(bytes.LongLength, location);
        if (OfficeImageReader.TryIdentify(bytes, null, out var info) &&
            info.Format is OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Bmp) {
            long pixels = (long)info.Width * info.Height;
            ChargeImage(pixels, location);
            if (info.Format == OfficeImageFormat.Bmp && OfficeImagePngConverter.TryConvertToPng(bytes,
                new OfficeRasterDecodeOptions { CancellationToken = _token }, out byte[] png, out _)) {
                return new Picture(RtfImageFormat.Png, png, info.Width, info.Height, Normalized: true);
            }
            if (info.Format != OfficeImageFormat.Bmp && OfficeImageReader.TryValidateContent(bytes, null, _token, out _)) {
                return new Picture(info.Format == OfficeImageFormat.Png ? RtfImageFormat.Png : RtfImageFormat.Jpeg,
                    bytes, info.Width, info.Height);
            }
        }
        throw new ReportException("REPORT_RTF_IMAGE", location,
            "The report contains an invalid picture or a picture format without a qualified editable RTF representation.");
    }

    private void ChargeImage(long work, string location) {
        _remainingImageWork -= work;
        if (_remainingImageWork < 0) {
            throw new ReportException("REPORT_WORK_LIMIT", location, "The editable RTF picture content exceeds the run work limit.");
        }
    }

    private int? ColorId(int? color) {
        if (color is not int rgb) return null;
        if (!_colorIds.TryGetValue(rgb, out int colorId)) {
            colorId = _document.AddColor((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
            _colorIds.Add(rgb, colorId);
        }
        return colorId;
    }

    private static int Twips(double points, string location, long minimum = 0) {
        double twips = Math.Round(points * 20, MidpointRounding.AwayFromZero);
        if (!(twips >= minimum && twips <= int.MaxValue)) {
            throw new ReportException("REPORT_RTF_GEOMETRY", location, "A report dimension cannot be represented in RTF twips.");
        }
        return (int)twips;
    }

    private static string Text(string value, string location) {
        try {
            XmlConvert.VerifyXmlChars(value);
            return value.Replace("\r\n", "\n").Replace('\r', '\n');
        } catch (XmlException ex) {
            throw new ReportException("REPORT_RTF_TEXT", location, "The report contains invalid editable text.", ex);
        }
    }

    private void AddLoss(SectionLosses losses, string code, string message, OfficeConversionLossKind kind) =>
        _diagnostics.Add(new OfficeDiagnostic("REPORT_RTF_" + code,
            kind == OfficeConversionLossKind.Omission ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
            message, losses.Location, lossKind: kind));

    private sealed class SectionLosses(string location) {
        internal string Location { get; } = location;
        internal bool Geometry { get; set; }
        internal bool PageFields { get; set; }
        internal bool MaskedText { get; set; }
        internal bool ToolTips { get; set; }
        internal bool FixedText { get; set; }
        internal bool Bitmap { get; set; }
        internal bool DetailTable { get; set; }
    }

    private readonly record struct Picture(RtfImageFormat Format, byte[] Bytes, int Width, int Height, bool Normalized = false);
}
