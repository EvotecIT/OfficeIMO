using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Data;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Html;

/// <summary>Writes prepared pages as positioned HTML text, SVG geometry and inline pictures.</summary>
internal sealed class ReportFixedHtmlWriter {
    private const string StandardFonts = "Helvetica,Arial,\"Liberation Sans\",Arimo,sans-serif";
    private const string Styles =
        "body{margin:0;background:#eee}"
        + ".report-page{position:relative;overflow:hidden;margin:1rem auto;background:#fff}"
        + ".report-page>*{position:absolute;margin:0;box-sizing:border-box}"
        + ".report-drawing{left:0;top:0;width:100%;height:100%;overflow:visible;pointer-events:none}"
        + ".report-text{white-space:pre-wrap;color:#000;font-family:" + StandardFonts + "}"
        + ".report-text a{color:inherit}"
        + ".report-line{white-space:pre}"
        + ".report-clip{overflow:hidden}"
        + ".report-picture img{display:block;width:100%;height:100%}"
        + "@media print{body{background:#fff}.report-page{margin:0;break-after:page}.report-page:last-child{break-after:auto}}";

    private readonly XmlWriter _writer;
    private readonly Dictionary<byte[], string> _imageTypes;
    private readonly CancellationToken _token;
    private double _pageWidth;
    private double _pageHeight;
    private bool _drawingOpen;

    private ReportFixedHtmlWriter(XmlWriter writer, Dictionary<byte[], string> imageTypes, CancellationToken token) {
        _writer = writer;
        _imageTypes = imageTypes;
        _token = token;
    }

    internal static void Write(ReportResult report, Stream destination, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        // Validate every page first, so a caller-owned stream receives nothing when the report cannot be represented.
        var imageTypes = Validate(report.Pages, token);
        string[]? fixedPages = null;
        if (report.FixedFont != null) {
            fixedPages = new string[report.PageCount];
            for (int index = 0; index < fixedPages.Length; index++) {
                token.ThrowIfCancellationRequested();
                string prefix = "sheet" + index.ToString(CultureInfo.InvariantCulture) + "-";
                fixedPages[index] = OfficeDrawingSvgExporter.ToSvg(report.Pages[index].FixedDrawing!,
                    1, OfficeSvgSizeUnit.Point, null, prefix, token);
            }
        }
        string language = report.Culture.Name.Length == 0 ? "en" : report.Culture.Name;
        using var writer = XmlWriter.Create(destination, new XmlWriterSettings {
            Encoding = ReportDataValue.Utf8,
            OmitXmlDeclaration = true,
            CloseOutput = false
        });
        new ReportFixedHtmlWriter(writer, imageTypes, token).WriteDocument(report.Pages, language, fixedPages);
    }

    private static Dictionary<byte[], string> Validate(IReadOnlyList<ReportPage> pages, CancellationToken token) {
        var imageTypes = new Dictionary<byte[], string>();
        for (int index = 0; index < pages.Count; index++) {
            string location = "Page " + (index + 1).ToString(CultureInfo.InvariantCulture);
            foreach (var item in pages[index].Items) {
                token.ThrowIfCancellationRequested();
                ValidateText(item.ToolTip, location);
                ValidateText(item.Hyperlink, location);
                switch (item) {
                    case PlacedReportText text:
                        ValidateText(text.WrappedText ?? text.Value, location);
                        ValidateText(text.Appearance.FontFamily, location);
                        if (text.StyledRuns is { } runs) {
                            foreach (var run in runs) ValidateText(run.Text, location);
                        }
                        if (text.IsFixedRightAlignedTitle) _ = FixedTitleScale(text, location);
                        break;
                    case PlacedReportImage image when !imageTypes.ContainsKey(image.Bytes):
                        if (!OfficeImageReader.TryValidateContent(image.Bytes, null, token, out var info)
                            || !OfficeImageInfo.IsBrowserPreviewSafeFormat(info.Format)) {
                            throw new ReportException("REPORT_FIXED_HTML_IMAGE", location,
                                "The page contains an invalid picture or a picture format without a qualified inline browser representation.");
                        }
                        imageTypes.Add(image.Bytes, info.MimeType);
                        break;
                    case PlacedReportImage or PlacedReportRule or PlacedReportFilledBox:
                        break;
                    default:
                        throw new ReportException("REPORT_FIXED_HTML_ITEM", location, "The page contains an unsupported drawing item.");
                }
            }
        }
        return imageTypes;
    }

    /// <summary>
    /// Returns the horizontal scale that keeps a fixed right-aligned title on one line inside its box, or null when it
    /// already fits or its characters have no standard metrics. Titles use the standard Helvetica metrics that Arial and
    /// its metric-compatible substitutes share.
    /// </summary>
    private static double? FixedTitleScale(PlacedReportText title, string location) {
        string text = title.WrappedText ?? title.Value;
        // Without standard metrics the fit can't be measured, so the browser lays the title out as before.
        if (!ReportStandardTextMetrics.TryMeasureWidth1000(text, title.Bold, out double width1000)) return null;
        double measured = width1000 * title.FontSize / 1000;
        double available = title.Rectangle.Width - 2 * title.ContentPadding;
        if (measured <= available) return null;
        // Leave the same small clearance as the PDF title fit, so rounding in the browser does not push ink past the edge.
        double scale = (available - TitleClearance) / measured;
        if (!(scale > 0)) {
            throw new ReportException("REPORT_FIXED_HTML_TITLE_WIDTH", location, "The fixed right-aligned title has no room inside its box.");
        }
        return scale;
    }

    private const double TitleClearance = .05;

    private static void ValidateText(string? text, string location) {
        if (text is null) return;
        try {
            XmlConvert.VerifyXmlChars(text);
        } catch (XmlException ex) {
            throw new ReportException("REPORT_FIXED_HTML_TEXT", location, "The report contains text that cannot be represented in HTML.", ex);
        }
    }

    private void WriteDocument(IReadOnlyList<ReportPage> pages, string language, string[]? fixedPages) {
        var pageSizes = new Dictionary<(double Width, double Height), int>();
        var css = new StringBuilder(Styles);
        foreach (var page in pages) {
            var size = (page.Width, page.Height);
            if (pageSizes.ContainsKey(size)) continue;
            int index = pageSizes.Count + 1;
            pageSizes.Add(size, index);
            css.Append(FormattableString.Invariant(
                $"@page report-{index}{{size:{size.Width:R}pt {size.Height:R}pt;margin:0}}.report-size-{index}{{page:report-{index};width:{size.Width:R}pt;height:{size.Height:R}pt}}"));
        }

        _writer.WriteDocType("html", null, null, null);
        _writer.WriteStartElement("html");
        _writer.WriteAttributeString("lang", language);
        _writer.WriteStartElement("head");
        _writer.WriteStartElement("meta");
        _writer.WriteAttributeString("charset", "utf-8");
        _writer.WriteEndElement();
        _writer.WriteElementString("title", "Report");
        // A style sheet is raw text in HTML; escaping would turn the child combinator into "&gt;".
        _writer.WriteStartElement("style");
        _writer.WriteRaw(css.ToString());
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
        _writer.WriteStartElement("body");
        _writer.WriteStartElement("main");
        _writer.WriteAttributeString("aria-label", "Paginated report");
        for (int index = 0; index < pages.Count; index++) {
            _token.ThrowIfCancellationRequested();
            var page = pages[index];
            _pageWidth = page.Width;
            _pageHeight = page.Height;
            _writer.WriteStartElement("section");
            _writer.WriteAttributeString("class", "report-page report-size-" + pageSizes[(page.Width, page.Height)].ToString(CultureInfo.InvariantCulture));
            _writer.WriteAttributeString("aria-label", "Page " + (index + 1).ToString(CultureInfo.InvariantCulture));
            if (fixedPages != null) _writer.WriteRaw(fixedPages[index]);
            foreach (var item in page.Items) {
                _token.ThrowIfCancellationRequested();
                switch (item) {
                    case PlacedReportRule rule:
                        WriteLine(rule.Rectangle.Left, rule.Rectangle.Top, rule.Rectangle.Left + rule.Rectangle.Width,
                            rule.Rectangle.Top + rule.Rectangle.Height, rule.Thickness, rule.StrokeRgb, rule.DashStyle);
                        break;
                    case PlacedReportFilledBox box:
                        WriteRectangle(box.Rectangle, box.FillRgb, box.Stroke?.Rgb, box.Stroke?.Thickness ?? 0, box.CornerRadius);
                        break;
                    case PlacedReportImage image:
                        WriteImage(image);
                        break;
                    case PlacedReportText text:
                        WriteTextChrome(text);
                        WriteText(text, page.UseStandardFontMetrics);
                        break;
                }
            }
            CloseDrawing();
            _writer.WriteFullEndElement();
        }
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
    }

    // Consecutive drawing items share one page-sized SVG layer, which keeps the authored paint order.
    private void OpenDrawing() {
        if (_drawingOpen) return;
        _writer.WriteStartElement("svg");
        _writer.WriteAttributeString("class", "report-drawing");
        _writer.WriteAttributeString("viewBox", FormattableString.Invariant($"0 0 {_pageWidth:R} {_pageHeight:R}"));
        _writer.WriteAttributeString("aria-hidden", "true");
        _drawingOpen = true;
    }

    private void CloseDrawing() {
        if (!_drawingOpen) return;
        _writer.WriteFullEndElement();
        _drawingOpen = false;
    }

    private void WriteTextChrome(PlacedReportText item) {
        var bounds = item.Rectangle;
        var appearance = item.Appearance;
        if (appearance.Shadow) {
            WriteRectangle(new ReportRectangle(bounds.Left + appearance.ShadowOffset, bounds.Top + appearance.ShadowOffset,
                bounds.Width, bounds.Height), 0, null, 0, 0);
        }
        if (appearance.BackgroundRgb.HasValue || appearance.Frame) {
            // A cross-tab grid puts adjacent cell borders on the same line.
            double inset = appearance.Frame && !appearance.HairlineFrame ? .5 : 0;
            WriteRectangle(new ReportRectangle(bounds.Left + inset, bounds.Top + inset, bounds.Width - 2 * inset, bounds.Height - 2 * inset),
                appearance.BackgroundRgb ?? (appearance.Shadow ? 0xffffff : null),
                appearance.Frame ? appearance.BorderRgb ?? 0 : null, appearance.FrameWidth, 0);
        }
        int borderRgb = appearance.BorderRgb ?? 0;
        for (int i = 0; i < (int)item.Decoration.Top; i++) {
            double y = bounds.Top + .25 + i;
            WriteLine(bounds.Left, y, bounds.Left + bounds.Width, y, .5, borderRgb, OfficeStrokeDashStyle.Solid);
        }
        for (int i = 0; i < (int)item.Decoration.Bottom; i++) {
            double y = bounds.Top + bounds.Height - .25 - i;
            WriteLine(bounds.Left, y, bounds.Left + bounds.Width, y, .5, borderRgb, OfficeStrokeDashStyle.Solid);
        }
    }

    private void WriteRectangle(ReportRectangle bounds, int? fillRgb, int? strokeRgb, double strokeWidth, double cornerRadius) {
        OpenDrawing();
        _writer.WriteStartElement("rect");
        _writer.WriteAttributeString("x", Number(bounds.Left));
        _writer.WriteAttributeString("y", Number(bounds.Top));
        _writer.WriteAttributeString("width", Number(Math.Max(0, bounds.Width)));
        _writer.WriteAttributeString("height", Number(Math.Max(0, bounds.Height)));
        if (cornerRadius > 0) _writer.WriteAttributeString("rx", Number(cornerRadius));
        _writer.WriteAttributeString("fill", fillRgb is int fill ? Color(fill) : "none");
        if (strokeRgb is int stroke && strokeWidth > 0) {
            _writer.WriteAttributeString("stroke", Color(stroke));
            _writer.WriteAttributeString("stroke-width", Number(strokeWidth));
        }
        _writer.WriteEndElement();
    }

    private void WriteLine(double x1, double y1, double x2, double y2, double thickness, int rgb, OfficeStrokeDashStyle dashStyle) {
        OpenDrawing();
        _writer.WriteStartElement("line");
        _writer.WriteAttributeString("x1", Number(x1));
        _writer.WriteAttributeString("y1", Number(y1));
        _writer.WriteAttributeString("x2", Number(x2));
        _writer.WriteAttributeString("y2", Number(y2));
        _writer.WriteAttributeString("stroke", Color(rgb));
        _writer.WriteAttributeString("stroke-width", Number(thickness));
        if (DashArray(dashStyle, thickness) is { } dashes) _writer.WriteAttributeString("stroke-dasharray", dashes);
        _writer.WriteEndElement();
    }

    private static string? DashArray(OfficeStrokeDashStyle style, double thickness) {
        double w = thickness <= 0 ? 1 : thickness;
        double[]? pattern = style switch {
            OfficeStrokeDashStyle.Dash => new[] { 4 * w, 2 * w },
            OfficeStrokeDashStyle.Dot => new[] { w, 2 * w },
            OfficeStrokeDashStyle.DashDot => new[] { 4 * w, 2 * w, w, 2 * w },
            OfficeStrokeDashStyle.DashDotDot => new[] { 4 * w, 2 * w, w, 2 * w, w, 2 * w },
            _ => null
        };
        return pattern is null ? null : string.Join(" ", pattern.Select(Number));
    }

    private void WriteImage(PlacedReportImage image) {
        CloseDrawing();
        var bounds = image.Rectangle;
        string position = Position(bounds);
        if (image.Hyperlink is { } target) {
            _writer.WriteStartElement("a");
            _writer.WriteAttributeString("class", "report-picture");
            _writer.WriteAttributeString("href", target);
            if (image.ToolTip is { } hint) _writer.WriteAttributeString("title", hint);
            _writer.WriteAttributeString("style", position);
        }
        _writer.WriteStartElement("img");
        _writer.WriteAttributeString("alt", image.ToolTip ?? image.Hyperlink ?? string.Empty);
        if (image.Hyperlink is null) {
            if (image.ToolTip is { } hint) _writer.WriteAttributeString("title", hint);
            _writer.WriteAttributeString("style", position);
        }
        _writer.WriteStartAttribute("src");
        _writer.WriteString("data:" + _imageTypes[image.Bytes] + ";base64,");
        _writer.WriteBase64(image.Bytes, 0, image.Bytes.Length);
        _writer.WriteEndAttribute();
        _writer.WriteEndElement();
        if (image.Hyperlink is not null) _writer.WriteFullEndElement();
    }

    private void WriteText(PlacedReportText item, bool standardFontMetrics) {
        string value = item.WrappedText ?? item.Value;
        if (item.ClipOverflow) {
            // Fixed fields show their first line only, cut at the box edge.
            int newline = value.IndexOfAny(new[] { '\r', '\n' });
            if (newline >= 0) value = value.Substring(0, newline);
        }
        if (value.Length == 0 && item.ToolTip is null && item.Hyperlink is null) return;
        CloseDrawing();

        var bounds = item.Rectangle;
        if (item.ContentPadding > 0) {
            double padding = item.ContentPadding;
            bounds = new ReportRectangle(bounds.Left + padding, bounds.Top + padding, bounds.Width - 2 * padding, bounds.Height - 2 * padding);
        }
        double lineHeight = Math.Min(bounds.Height, item.LineHeight ?? 1.2 * item.FontSize);
        var style = new StringBuilder(Position(bounds));
        style.Append(FormattableString.Invariant($"font-size:{item.FontSize:R}pt;line-height:{lineHeight:R}pt;"));
        if (item.Appearance.FontFamily is { Length: > 0 } family && !standardFontMetrics) {
            style.Append("font-family:\"").Append(CssString(family)).Append("\",").Append(StandardFonts).Append(';');
        }
        style.Append(item.Alignment switch {
            ReportTextAlignment.Center => "text-align:center;",
            ReportTextAlignment.Right => "text-align:right;",
            ReportTextAlignment.Justify => "text-align:justify;",
            _ => string.Empty
        });
        if (item.Bold && item.StyledRuns is null) style.Append("font-weight:bold;");
        if (item.Appearance.Italic) style.Append("font-style:italic;");
        if (item.Decoration.Underline) style.Append("text-decoration:underline;");
        if (item.Appearance.TextRgb is int ink) style.Append("color:").Append(Color(ink)).Append(';');

        bool singleLine = item.ClipOverflow || item.FitSingleLineWidth || item.IsFixedRightAlignedTitle;
        string classes = "report-text" + (singleLine ? " report-line" : string.Empty)
            + (item.HasFixedTextOverflow ? " report-clip" : string.Empty);
        _writer.WriteStartElement("div");
        _writer.WriteAttributeString("class", classes);
        if (item.ToolTip is { } toolTip) _writer.WriteAttributeString("title", toolTip);
        _writer.WriteAttributeString("style", style.ToString());
        double? titleScale = item.IsFixedRightAlignedTitle ? FixedTitleScale(item, "Title") : null;
        if (titleScale is double scale) {
            // Compress the complete line from the box's right edge, as the PDF title fit does, so no text leaves the page.
            _writer.WriteStartElement("span");
            _writer.WriteAttributeString("style", FormattableString.Invariant(
                $"position:absolute;right:0;top:0;transform-origin:100% 0;transform:scaleX({scale:R})"));
        }
        if (item.Hyperlink is { } target) {
            _writer.WriteStartElement("a");
            _writer.WriteAttributeString("href", target);
            if (value.Length == 0) _writer.WriteAttributeString("aria-label", item.ToolTip ?? target);
        }
        if (item.StyledRuns is { } runs && !item.ClipOverflow) {
            foreach (var run in runs) {
                if (run.Text.Length == 0) continue;
                string runStyle = (run.Bold ? "font-weight:bold;" : string.Empty)
                    + (run.TextRgb is int color ? "color:" + Color(color) + ";" : string.Empty);
                if (runStyle.Length == 0) {
                    _writer.WriteString(run.Text);
                    continue;
                }
                _writer.WriteStartElement("span");
                _writer.WriteAttributeString("style", runStyle);
                _writer.WriteString(run.Text);
                _writer.WriteFullEndElement();
            }
        } else {
            _writer.WriteString(value);
        }
        if (item.Hyperlink is not null) _writer.WriteFullEndElement();
        if (titleScale is not null) _writer.WriteFullEndElement();
        _writer.WriteFullEndElement();
    }

    private static string Position(ReportRectangle bounds) => FormattableString.Invariant(
        $"left:{bounds.Left:R}pt;top:{bounds.Top:R}pt;width:{Math.Max(0, bounds.Width):R}pt;height:{Math.Max(0, bounds.Height):R}pt;");

    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    private static string Color(int rgb) => FormattableString.Invariant($"#{rgb & 0xFFFFFF:X6}");

    private static string CssString(string value) {
        var builder = new StringBuilder(value.Length);
        foreach (char character in value) {
            if (character is '"' or '\\') builder.Append('\\').Append(character);
            else if (!char.IsControl(character)) builder.Append(character);
        }
        return builder.ToString();
    }
}
