using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private readonly Dictionary<byte[], XElement> _positionedImages = new();
    private long _positionedImageCharacters;
    private bool _positionedFormatsNumbers;
    private bool _positionedCalculatesNumbers;

    private List<XElement> WriteBandItems(ReportPositionedBandItem band, double top, double width,
        PositionedBinding binding, PositionedScope scope, int firstZIndex = 0, List<string>? blankObjects = null,
        bool reportHeader = false) {
        var items = new List<XElement>(band.Items.Count);
        foreach (var item in band.Items) {
            _token.ThrowIfCancellationRequested();
            var rectangle = item is ReportSubreportItem subreport ? item.Rectangle with { Width = subreport.PrintableWidth(width) } : item.Rectangle;
            if (rectangle.Left < 0 || rectangle.Top < 0 || rectangle.Left + rectangle.Width > width + 0.001 ||
                rectangle.Top + rectangle.Height > band.Rectangle.Height + 0.001) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal band", "A positioned object lies outside the Crystal band.");
            }
            if (reportHeader && item is ReportGroupedGaugeItem) continue;
            rectangle = rectangle with { Top = rectangle.Top + top };
            var positioned = item switch {
                ReportTextItem text => WritePositionedText(text, rectangle, binding, scope,
                    allowGrowth: text.Grows && CanGrowPositionedText(text, band, scope, reportHeader), blankObjects),
                ReportHorizontalRule rule => WritePositionedRule(rule, rectangle),
                ReportFilledBox box => WritePositionedBox(box, rectangle),
                ReportImageItem picture => WritePositionedImage(picture, rectangle),
                ReportGroupedChartItem chart when reportHeader => WriteGroupedChart(chart, rectangle, binding),
                ReportNumericChartItem chart when reportHeader => WriteNumericChart(chart, rectangle, binding),
                ReportSubreportItem child when _packageChildren is not null => WriteLinkedSubreport(child, band, rectangle, binding, scope),
                _ => throw new ReportException("RDL_EXPORT_CRYSTAL_ITEM", "Crystal band", "The positioned object has no qualified RDL translation.")
            };
            positioned.Add(new XElement(_ns + "ZIndex", firstZIndex + items.Count));
            items.Add(positioned);
        }
        return items;
    }

    private static bool CanGrowPositionedText(ReportTextItem text, ReportPositionedBandItem band, PositionedScope scope, bool reportHeader) =>
        scope == PositionedScope.ReportLastRecord && band.Items.Count == 1 ||
        (scope == PositionedScope.Detail || (reportHeader && band.BackgroundRgb is null && band.Background is null && text.Runs.Count == 1
            && text.Runs[0].Definition is ReportExpressionDefinition.Literal)) && HasClearGrowthPath(text, band);

    private static bool HasClearGrowthPath(ReportItem item, ReportPositionedBandItem band) =>
        band.Items.All(other => ReferenceEquals(other, item) ||
            other.Rectangle.Left + other.Rectangle.Width <= item.Rectangle.Left + .001 ||
            other.Rectangle.Left >= item.Rectangle.Left + item.Rectangle.Width - .001 ||
            other.Rectangle.Top + other.Rectangle.Height <= item.Rectangle.Top + .001);

    private XElement WritePositionedText(ReportTextItem text, ReportRectangle rectangle, PositionedBinding binding,
        PositionedScope scope, bool allowGrowth, List<string>? blankObjects) {
        string name = AnonymousName("Textbox");
        if (text.InterpretInlineHtml) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_HTML_FIELD", name,
                "The calculated HTML field requires run interpretation at execution time.");
        }
        if (text.IsRepositorySnapshot) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_REPOSITORY_TEXT", OfficeDiagnosticSeverity.Warning,
                "The editable textbox contains the saved literal. RDL cannot refresh it from the Crystal repository.",
                name, lossKind: OfficeConversionLossKind.Omission));
        }
        if (text.Alignment == ReportTextAlignment.Justify) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_TEXT_JUSTIFICATION", OfficeDiagnosticSeverity.Warning,
                "The editable RDL leaves the paragraph left aligned because portable RDL has no justified paragraph alignment.",
                name, lossKind: OfficeConversionLossKind.Approximation));
        }
        bool fixedPageText = text.Grows && IsPositionedPageScope(scope);
        bool grows = text.Grows && !fixedPageText && !text.UsesSingleLineRichLayout;
        if (grows && (!allowGrowth || text.Runs.Count != 1)) throw UnsupportedGrowingText(name);
        _positionedConsumesContainerWhitespace |= grows;
        if (fixedPageText) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_TEXT_GROWTH", OfficeDiagnosticSeverity.Warning,
                "A physical RDL page band has fixed height. Growing Crystal text keeps its authored textbox size and can be clipped.",
                name, lossKind: OfficeConversionLossKind.Omission));
        }
        if (text.UsesSingleLineRichLayout && !fixedPageText) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_INLINE_GROWTH", OfficeDiagnosticSeverity.Warning,
                "The editable RDL uses the authored textbox size for this growing inline paragraph.",
                name, lossKind: OfficeConversionLossKind.Omission));
        }
        if (grows && scope == PositionedScope.Detail) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_DETAIL_TEXT_GROWTH", OfficeDiagnosticSeverity.Information,
                "Growing Crystal detail text uses the RDL renderer's line measurement. Row heights and page breaks can change.",
                name, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (grows && scope == PositionedScope.Report) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_REPORT_HEADER_TEXT_GROWTH", OfficeDiagnosticSeverity.Information,
                "Growing Crystal report-header text uses the RDL renderer's line measurement. The body can start at a different position.",
                name, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (text.TruncateWrappedLines || text.HasFixedScalarClipping) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_FIXED_TEXT", OfficeDiagnosticSeverity.Information,
                "The exported textbox has fixed height. Line wrapping and truncation depend on the RDL renderer.",
                name, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (!(text.FontSize >= 1 && text.FontSize <= 200) || text.Runs.Count == 0) {
            throw new ReportException("RDL_EXPORT_TEXTBOX", name, "The Crystal textbox size or content is outside the RDL range.");
        }
        if (text.HasOpaqueConditionalAppearance) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_APPEARANCE", name, "The Crystal conditional text appearance has no qualified RDL translation.");
        }
        if (text.BooleanText is not null) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_EXPRESSION", name, "The printed words of a yes or no field have no qualified RDL translation.");
        }
        if (text.Appearance.Shadow) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SHADOW", OfficeDiagnosticSeverity.Warning,
                "The Crystal textbox shadow is omitted.", name, lossKind: OfficeConversionLossKind.Omission));
        }
        if (text.UsesInlineTabs) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_INLINE_TABS", OfficeDiagnosticSeverity.Warning,
                "The RDL renderer turns tabs inside text runs into spaces. The original tab positions are omitted.",
                name, lossKind: OfficeConversionLossKind.Omission));
        }
        var rawValues = text.Runs.Select(run => WritePositionedValue(run, binding, scope, name, grows && text.DisplayText is null)).ToArray();
        var visibility = PositionedTextVisibility(text, rawValues, binding, scope, name);
        XElement? displayValue = text.DisplayText is { } display ? WriteDisplayValue(display, rawValues, binding, scope, name) : null;
        XElement[] values = displayValue is null ? rawValues : [displayValue];
        string? isZero = null;
        string? zeroDisplayFormat = null;
        if (displayValue is null && text.SuppressZeroDisplay) {
            if (text.FormatForRun(0).Pattern is not { } numberFormat) throw UnsupportedTextCondition(name);
            isZero = PositionedIsZero(text, values, binding) ?? throw UnsupportedTextCondition(name);
            zeroDisplayFormat = $"=If({isZero}, \"0;0;''\", {VbString(numberFormat)})";
        }
        var (foreground, background) = PositionedColors(text, rawValues, binding, scope, name);
        foreground = PositionedConditionalColor(text, rawValues, foreground, binding, scope, name);
        if (blankObjects is not null) {
            blankObjects.Add(WriteBlankTextCondition(text, values, visibility, isZero, background, name));
        }
        bool normalizeLineBreaks = (text.Grows && !text.UsesSingleLineRichLayout)
            || (scope == PositionedScope.ReportLastRecord && text.TruncateWrappedLines);
        var runs = values.Select((value, index) => {
            bool isLiteralRun = values.Length > 1 && text.Runs[index].Definition is ReportExpressionDefinition.Literal;
            var runFormat = displayValue is not null || isLiteralRun ? default : text.FormatForRun(index);
            if (runFormat.AppendTwelveHourClock) {
                value = WriteShortDateWithClock(value, runFormat, name);
                runFormat = default;
            }
            _positionedFormatsNumbers |= runFormat.Pattern is { Length: > 0 } format && format[0] is 'C' or 'F' or 'N' or '0' or '$' or '#';
            string? pattern = runFormat.Pattern;
            if (text.Runs[index].Definition is ReportExpressionDefinition.DataRefresh { AsTime: true }) {
                pattern = pattern switch {
                    @"h\:mm" => "H':'mm",
                    @"hh\:mm" => "HH':'mm",
                    _ => throw new ReportException("RDL_EXPORT_CRYSTAL_DATA_REFRESH_FORMAT", name,
                        "The Crystal data retrieval time format has no qualified RDL translation.")
                };
            }
            var authored = text.FormatForRun(index);
            bool bold = authored.Bold ?? text.Bold;
            string? ink = authored.TextRgb is int rgb ? Color(rgb) : foreground;
            return new XElement(_ns + "TextRun", normalizeLineBreaks ? NormalizeTextRunLineBreaks(value) : value, WritePositionedFont(text.FontSize, bold,
                text.Appearance, text.Decoration.Underline, zeroDisplayFormat ?? pattern, name, ink,
                runFormat.Culture, runFormat.GregorianDate));
        });
        string? displayAlignment = null;
        if (displayValue is not null && text.Alignment == ReportTextAlignment.NumericRight) {
            displayAlignment = rawValues[0].Attribute("EvaluationMode") is not null ? "Left"
                : $"=If(IsNothing(CObj({rawValues[0].Value.Substring(1)})), \"Left\", \"Right\")";
        }
        var paragraph = WritePositionedParagraph(runs, text.Alignment, displayAlignment);
        var localBounds = visibility is null ? rectangle : rectangle with { Top = 0, Left = 0 };
        var textbox = new XElement(_ns + "Textbox", new XAttribute("Name", name),
            new XElement(_ns + "Paragraphs", paragraph), new XElement(_ns + "CanGrow", grows),
            WritePositionedToolTip(text.ToolTip, name),
            WritePositionedHyperlink(text.Hyperlink, name),
            visibility, WritePositionedTextBoxStyle(text.Appearance, text.Decoration, background),
            WriteRectangle(localBounds, name));
        if (visibility is null) return textbox;

        string slot = AnonymousName("Rectangle");
        string reservedSpace = AnonymousName("Rectangle");
        // A statically hidden item reserves space even when ReportViewer removes the conditional textbox from layout.
        var spacer = new XElement(_ns + "Rectangle", new XAttribute("Name", reservedSpace),
            new XElement(_ns + "DataElementOutput", "NoOutput"),
            new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", true)), WriteRectangle(localBounds, reservedSpace));
        textbox.Add(new XElement(_ns + "ZIndex", 1));
        return new XElement(_ns + "Rectangle", new XAttribute("Name", slot), new XElement(_ns + "ReportItems", spacer, textbox),
            WriteRectangle(rectangle, slot));
    }

    private XElement? WritePositionedToolTip(string? toolTip, string location) {
        if (toolTip is null) return null;
        string value = "=" + VbString(toolTip);
        if (value.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "The tooltip exceeds the RDL expression limit.");
        }
        return new XElement(_ns + "ToolTip", value);
    }

    private XElement? WritePositionedHyperlink(string? hyperlink, string location) {
        if (hyperlink is null) return null;
        string value = "=" + VbString(hyperlink);
        if (value.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "The hyperlink exceeds the RDL expression limit.");
        }
        return new XElement(_ns + "ActionInfo", new XElement(_ns + "Actions",
            new XElement(_ns + "Action", new XElement(_ns + "Hyperlink", value))));
    }

    // A literal may itself begin with "=". Only an expression can lose that prefix.
    private static string? PositionedFieldOperand(XElement value) =>
        (string?)value.Attribute("EvaluationMode") switch {
            "Constant" => VbString(value.Value),
            null when value.Value.StartsWith("=", StringComparison.Ordinal) => value.Value.Substring(1),
            _ => null
        };

    private XElement WriteDisplayValue(ReportExpression display, XElement[] rawValues, PositionedBinding binding,
        PositionedScope scope, string location) {
        if (rawValues.Length != 1 || display.DependsOnPage || display.Definition is not { } expression) {
            throw UnsupportedDisplayString(location);
        }
        string? currentValue = null;
        if (display.DependsOnCurrentField) {
            // Record-scope expressions can capture the raw value without a second physical-page ReportItems reference.
            if (scope is not (PositionedScope.Detail or PositionedScope.ReportLastRecord)) throw UnsupportedDisplayString(location);
            currentValue = PositionedFieldOperand(rawValues[0]) ?? throw UnsupportedDisplayString(location);
        }
        string value;
        try {
            value = WritePositionedScalarFormula(expression, binding, scope, location, currentValue: currentValue);
        } catch (ReportException exception) when (exception.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION") {
            throw UnsupportedDisplayString(location, exception);
        }
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_DISPLAY_STRING_VALUE", OfficeDiagnosticSeverity.Warning,
            "The RDL textbox exports the Crystal display formula's text. Exports of this textbox omit its original scalar value.",
            location, lossKind: OfficeConversionLossKind.Omission));
        return new XElement(_ns + "Value", "=" + value);
    }

    private static ReportException UnsupportedDisplayString(string location, Exception? inner = null) =>
        new("RDL_EXPORT_CRYSTAL_DISPLAY_STRING", location, "The Crystal display formula has no qualified RDL translation.", inner);

    private XElement WriteShortDateWithClock(XElement value, ReportTextRunFormat format, string location) {
        if (format is not { Pattern: "d", Culture: null, GregorianDate: false } ||
            !value.Value.StartsWith("=", StringComparison.Ordinal)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_DATE_TIME", location,
                "The Crystal date and authored clock format has no qualified RDL translation.");
        }
        // The native layout applies the report culture to the short date and an invariant AM/PM clock.
        string rendered = "=(Function(dateValue As Object) If(IsNothing(dateValue), CType(Nothing, String), " +
            "CDate(dateValue).ToString(\"d\", System.Globalization.CultureInfo.CurrentCulture) & " +
            $"CDate(dateValue).ToString(\"'  'h':'mm':'ss tt\", {InvariantCulture})))(CObj({value.Value.Substring(1)}))";
        if (rendered.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "The Crystal date and clock exceeds the RDL expression limit.");
        }
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_DATE_TIME_VALUE", OfficeDiagnosticSeverity.Warning,
            "The RDL textbox exports the formatted date and clock as text. Exports of this textbox omit its original typed date value.",
            location, lossKind: OfficeConversionLossKind.Omission));
        return new XElement(_ns + "Value", rendered);
    }

    private XElement WritePositionedParagraph(IEnumerable<XElement> runs, ReportTextAlignment alignment, string? expression = null) =>
        new(_ns + "Paragraph", new XElement(_ns + "TextRuns", runs),
            new XElement(_ns + "Style", new XElement(_ns + "TextAlign", expression ?? alignment switch {
                ReportTextAlignment.Left or ReportTextAlignment.Justify => "Left",
                ReportTextAlignment.Center => "Center",
                _ => "Right"
            })));

    private XElement WritePositionedFont(double fontSize, bool bold, ReportTextAppearance appearance, bool underline,
        string? numberFormat, string name, string? foreground, CultureInfo? numberCulture = null, bool gregorianDate = false) =>
        new(_ns + "Style", Size("FontSize", fontSize, name, positive: true),
            appearance.FontFamily is { } family ? new XElement(_ns + "FontFamily", family) : null,
            bold ? new XElement(_ns + "FontWeight", "Bold") : null,
            appearance.Italic ? new XElement(_ns + "FontStyle", "Italic") : null,
            underline ? new XElement(_ns + "TextDecoration", "Underline") : null,
            foreground is not null ? new XElement(_ns + "Color", foreground) : null,
            numberFormat is { } format ? new XElement(_ns + "Format", format) : null,
            gregorianDate ? new XElement(_ns + "Calendar", "Gregorian") : null,
            numberCulture is not null ? new XElement(_ns + "Language", numberCulture.Name) : null);

    private XElement? WritePositionedTextBoxStyle(ReportTextAppearance appearance, ReportTextDecoration decoration, string? background) {
        var style = new XElement(_ns + "Style");
        if (background is not null) style.Add(new XElement(_ns + "BackgroundColor", background));
        string borderColor = appearance.BorderRgb is int rgb ? Color(rgb) : "Black";
        if (appearance.Frame) style.Add(Border("Border", ReportLineStyle.Single, appearance.FrameWidth, borderColor));
        else {
            if (decoration.Top != ReportLineStyle.None) style.Add(Border("TopBorder", decoration.Top, 1, borderColor));
            if (decoration.Bottom != ReportLineStyle.None) style.Add(Border("BottomBorder", decoration.Bottom, 1, borderColor));
        }
        return style.HasElements ? style : null;
    }

    private static (string? Foreground, string? Background) PositionedColors(ReportTextItem text, XElement[] values,
        PositionedBinding binding, PositionedScope scope, string location) {
        string? foreground = text.Appearance.TextRgb is int ink ? Color(ink) : null;
        string? background = text.Appearance.BackgroundRgb is int fill ? Color(fill) : null;
        if (text.NumericHighlights is not { Rules.Count: > 0 } highlights) return (foreground, background);
        // Each rule adds a nested If, inside the outer null guard and around the numeric conversion.
        if (highlights.Rules.Count > RdlReader.MaxExpressionDepth - 3) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_APPEARANCE", location,
                "The highlight rules exceed the supported RDL expression depth.");
        }
        string? fieldName = text.Runs.Count == 1 ? text.Runs[0].Definition switch {
            ReportExpressionDefinition.Field field => field.Name,
            ReportExpressionDefinition.Sum sum => sum.FieldName,
            _ => null
        } : null;
        if (IsPositionedPageScope(scope) || fieldName is null ||
            binding.Dataset.FieldTypes?.TryGetValue(fieldName, out Type? type) != true ||
            (type != typeof(decimal) && type != typeof(short) && type != typeof(int)) ||
            !values[0].Value.StartsWith("=", StringComparison.Ordinal)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_APPEARANCE", location,
                "The Crystal highlights require a single typed decimal or integer field or summary.");
        }

        string value = values[0].Value.Substring(1);
        return (ColorExpression(foreground ?? "Black", rule => Color(rule.TextRgb)),
            highlights.Rules.Any(rule => rule.BackgroundRgb is not null)
                ? ColorExpression(background, rule => rule.BackgroundRgb is int rgb ? Color(rgb) : null)
                : background);

        string ColorExpression(string? fallback, Func<ReportNumericHighlight, string?> select) {
            string defaultColor = fallback is null ? "Nothing" : VbString(fallback);
            string result = defaultColor;
            foreach (var rule in highlights.Rules.Reverse()) {
                string comparison = rule.AtMost ? "<=" : ">=";
                string threshold = rule.Threshold.ToString(CultureInfo.InvariantCulture) + "D";
                string color = select(rule) is { } selected ? VbString(selected) : defaultColor;
                result = $"If(CDec({value}) {comparison} {threshold}, {color}, {result})";
            }
            return $"=If(IsNothing({value}), {defaultColor}, {result})";
        }
    }

    private XElement WritePositionedRule(ReportHorizontalRule rule, ReportRectangle rectangle) {
        string name = AnonymousName("Line");
        if (!IsRdlBorderWidth(rule.Thickness)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LINE", name, "The Crystal stroke width is outside the RDL border range.");
        }
        string lineStyle = rule.DashStyle switch {
            OfficeStrokeDashStyle.Solid => "Solid",
            OfficeStrokeDashStyle.Dot => "Dotted",
            OfficeStrokeDashStyle.Dash => "Dashed",
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_LINE", name, "The line dash style is unsupported for an RDL Line.")
        };
        var border = new XElement(_ns + "Border", new XElement(_ns + "Style", lineStyle),
            new XElement(_ns + "Color", rule.StrokeRgb == 0 ? "Black" : Color(rule.StrokeRgb)),
            Size("Width", rule.Thickness, "Border", positive: true));
        return new XElement(_ns + "Line", new XAttribute("Name", name), WriteRectangle(rectangle, name), new XElement(_ns + "Style", border));
    }

    private XElement Border(string element, ReportLineStyle style, double width, string color = "Black") =>
        new(_ns + element, new XElement(_ns + "Style", style == ReportLineStyle.Double ? "Double" : "Solid"),
            new XElement(_ns + "Color", color), Size("Width", width, element, positive: true));

    private XElement WritePositionedBox(ReportFilledBox box, ReportRectangle rectangle) {
        string name = AnonymousName("Rectangle");
        if (box.Stroke is { } outline && !IsRdlBorderWidth(outline.Thickness)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_BOX_OUTLINE", name,
                "The box outline is outside the RDL border width range of 0.25 to 20 points.");
        }
        if (box.CornerRadius != 0) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_BOX_ROUNDING", OfficeDiagnosticSeverity.Warning,
                "The Crystal box is exported with square corners.", name, lossKind: OfficeConversionLossKind.Approximation));
        }
        return new XElement(_ns + "Rectangle", new XAttribute("Name", name), WriteRectangle(rectangle, name),
            new XElement(_ns + "Style", box.Stroke is { } stroke
                ? Border("Border", ReportLineStyle.Single, stroke.Thickness, Color(stroke.Rgb)) : null,
                box.FillRgb is int fill ? new XElement(_ns + "BackgroundColor", Color(fill)) : null));
    }

    private static bool IsRdlBorderWidth(double width) => width is >= .25 and <= 20;

    private XElement WritePositionedImage(ReportImageItem picture, ReportRectangle rectangle) {
        string name = AnonymousName("Image");
        if (picture.IsRepositorySnapshot) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_REPOSITORY_IMAGE", OfficeDiagnosticSeverity.Warning,
                "The editable image contains the saved bitmap. RDL cannot refresh it from the Crystal repository.",
                name, lossKind: OfficeConversionLossKind.Omission));
        }
        if (!_positionedImages.TryGetValue(picture.Bytes, out XElement? asset)) {
            byte[] data = picture.Bytes;
            if (data.Length > RdlReport.MaxXmlCharacters * 3 / 4) {
                throw new ReportException("RDL_EXPORT_LIMIT", name, "The Crystal picture exceeds the RDL embedded resource limit.");
            }
            if (!OfficeImageReader.TryValidateContent(data, null, out var info, _token)) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_IMAGE", name, "The Crystal picture is malformed.");
            }
            string mime;
            if (info.Format == OfficeImageFormat.Bmp && OfficeImagePngConverter.TryConvertToPng(data, _token, out byte[] png)) {
                data = png;
                mime = "image/png";
            } else if (info.Format is OfficeImageFormat.Png or OfficeImageFormat.Jpeg) {
                mime = info.ContentType;
            } else {
                throw new ReportException("RDL_EXPORT_CRYSTAL_IMAGE", name, "The Crystal picture has no qualified RDL image encoding.");
            }
            _positionedImageCharacters += 4 * ((data.LongLength + 2) / 3);
            if (_positionedImageCharacters > RdlReport.MaxXmlCharacters) {
                throw new ReportException("RDL_EXPORT_LIMIT", name, "The Crystal pictures exceed the RDL embedded resource limit.");
            }
            asset = new XElement(_ns + "EmbeddedImage", new XAttribute("Name", AnonymousName("Picture")),
                new XElement(_ns + "MIMEType", mime), new XElement(_ns + "ImageData", Convert.ToBase64String(data)));
            _positionedImages.Add(picture.Bytes, asset);
        }
        return new XElement(_ns + "Image", new XAttribute("Name", name), new XElement(_ns + "Source", "Embedded"),
            new XElement(_ns + "Value", asset.Attribute("Name")!.Value), new XElement(_ns + "Sizing", "Fit"),
            WritePositionedToolTip(picture.ToolTip, name), WritePositionedHyperlink(picture.Hyperlink, name),
            WriteRectangle(rectangle, name));
    }

    private XElement WritePositionedValue(ReportExpression expression, PositionedBinding binding, PositionedScope scope,
        string location, bool growingText = false) {
        _token.ThrowIfCancellationRequested();
        var definition = expression.Definition;
        if (definition is ReportExpressionDefinition.Literal literal) {
            return new XElement(_ns + "Value", new XAttribute("EvaluationMode", "Constant"), literal.Text);
        }
        if (definition is ReportExpressionDefinition.PageNumber { IncludeTotal: false }
            && scope is PositionedScope.Report or PositionedScope.ReportLastRecord) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_REPORT_FOOTER_PAGE_NUMBER", OfficeDiagnosticSeverity.Warning,
                "The report footer keeps the textbox's position, but its page number is omitted because RDL page globals require a physical page band.",
                location, lossKind: OfficeConversionLossKind.Omission));
            return new XElement(_ns + "Value", new XAttribute("EvaluationMode", "Constant"), string.Empty);
        }
        if (definition is ReportExpressionDefinition.FormulaField source
            && binding.Dataset.FieldTypes?.TryGetValue(source.Name, out var type) == true
            && (type == typeof(string) || type == typeof(DateTime))) {
            _positionedHasTextLengthLimit |= type == typeof(string);
            definition = new ReportExpressionDefinition.Field(source.Name);
        }
        if (growingText && definition is not (ReportExpressionDefinition.TextSwitch or ReportExpressionDefinition.TextConcatenation or
            ReportExpressionDefinition.ConditionalText or ReportExpressionDefinition.DefaultNumberText or ReportExpressionDefinition.IntegerNumberText
            or ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.OrdinalText }) &&
            (definition is not ReportExpressionDefinition.Field growingField ||
                binding.Dataset.FieldTypes?.TryGetValue(growingField.Name, out var growingType) != true || growingType != typeof(string))) {
            throw UnsupportedGrowingText(location);
        }
        string formula = definition switch {
            ReportExpressionDefinition.Field field when scope == PositionedScope.Detail => FieldValue(binding, field.Name),
            ReportExpressionDefinition.Field field when scope == PositionedScope.ReportLastRecord =>
                PositionedReportFooterField(binding, field.Name),
            ReportExpressionDefinition.Field field when scope is PositionedScope.PageFirstRecord or PositionedScope.PageLastRecord =>
                PositionedPageField(binding, field.Name, scope),
            ReportExpressionDefinition.DateParameter date => PositionedDateParameter(binding, date.Name),
            ReportExpressionDefinition.CalendarDate date => PositionedCalendarDate(date.Value),
            ReportExpressionDefinition.MonthText { Input: ReportExpressionDefinition.FormulaField monthField }
                when scope == PositionedScope.Group && binding.Dataset.Execution?.Group is { IsCalendarMonth: true } month
                    && monthField.Name == month.Field => PositionedGroupMonthText(binding, monthField.Name),
            ReportExpressionDefinition.NonNegativeIntegerField field when scope == PositionedScope.Detail =>
                WriteNonNegativeIntegerField(field, binding, location),
            ReportExpressionDefinition.Sum sum when !IsPositionedPageScope(scope) => PositionedSum(sum, binding, scope),
            ReportExpressionDefinition.RecordAggregate aggregate when !IsPositionedPageScope(scope) =>
                PositionedRecordAggregate(aggregate, binding, scope, location),
            ReportExpressionDefinition.GroupPercentageOfReport percentage when scope == PositionedScope.Group =>
                PositionedGroupPercentage(percentage, binding, scope),
            ReportExpressionDefinition.CalculatedSum sum => PositionedCalculatedSum(sum, binding, location),
            ReportExpressionDefinition.ScaledNumber scaled when scope == PositionedScope.Detail => PositionedScale(scaled, binding),
            ReportExpressionDefinition.CharacterCount count when scope == PositionedScope.Detail => PositionedCharacterCount(count, binding),
            ReportExpressionDefinition.GroupKey when scope == PositionedScope.Group && binding.Dataset.Execution?.Group is { } group =>
                PositionedGroupLabel(group, binding, binding.GroupName),
            ReportExpressionDefinition.NumericGroupKey when scope == PositionedScope.Group && binding.Dataset.Execution?.Group is { } group =>
                PositionedNumericGroupKey(group, binding, binding.GroupName),
            ReportExpressionDefinition.PageNumber page when IsPositionedPageScope(scope) => page.IncludeTotal
                ? "\"Page \" & Globals!PageNumber & \" of \" & Globals!TotalPages" : "Globals!PageNumber",
            ReportExpressionDefinition.PrintDate date => date.AsText
                ? $"Format({PositionedPrintDate(binding)}, \"d\")" : PositionedPrintDate(binding),
            ReportExpressionDefinition.DataRefresh refresh when binding.DataRefreshName is { } parameter => refresh.AsTime
                ? $"DateTime.MinValue.Add(CDate(Parameters!{parameter}.Value).TimeOfDay)"
                : $"CDate(Parameters!{parameter}.Value).Date",
            ReportExpressionDefinition.DetailRecordNumber when scope == PositionedScope.Detail => "RowNumber(Nothing)",
            ReportExpressionDefinition.TextSwitch or ReportExpressionDefinition.TextConcatenation or ReportExpressionDefinition.ConditionalText or
                ReportExpressionDefinition.DefaultNumberText or ReportExpressionDefinition.IntegerNumberText or ReportExpressionDefinition.TextParameter or
                ReportExpressionDefinition.MonthText or
                ReportExpressionDefinition.ConditionalNumber or ReportExpressionDefinition.FormulaNumberField or ReportExpressionDefinition.NumberSwitch or
                ReportExpressionDefinition.NumberArithmetic or ReportExpressionDefinition.NumberProduct or ReportExpressionDefinition.NumberFunction or ReportExpressionDefinition.DateDayDifference or
                ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.Number or ReportComparisonKind.OrdinalText }
                when scope is PositionedScope.Detail or PositionedScope.Report or PositionedScope.ReportLastRecord or PositionedScope.Group || IsPositionedPageScope(scope) =>
                WritePositionedScalarFormula(definition, binding, scope, location),
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_EXPRESSION", location,
                $"The Crystal expression '{expression.Source}' has no qualified RDL translation in this band.")
        };
        return new XElement(_ns + "Value", "=" + formula);
    }

    private XElement NormalizeTextRunLineBreaks(XElement value) {
        if ((string?)value.Attribute("EvaluationMode") == "Constant") {
            return new XElement(_ns + "Value", new XAttribute("EvaluationMode", "Constant"),
                value.Value.Replace("\r\n", "\n").Replace('\r', '\n'));
        }
        return new XElement(_ns + "Value", $"=If(CStr({value.Value.Substring(1)}), \"\").Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)");
    }

    private static ReportException UnsupportedGrowingText(string location) =>
        new("RDL_EXPORT_CRYSTAL_GROWING_TEXT", location,
            "Growing Crystal text has no qualified RDL translation that preserves fixed within-section positions.");

    private static bool IsPositionedPageScope(PositionedScope scope) =>
        scope is PositionedScope.Page or PositionedScope.PageFirstRecord or PositionedScope.PageLastRecord;

    private string PositionedPageField(PositionedBinding binding, string field, PositionedScope scope) {
        if (!binding.PageRecordFields.TryGetValue(field, out string? textbox)) {
            textbox = AnonymousName("PageRecordField");
            binding.PageRecordFields.Add(field, textbox);
        }
        return PageRecordAggregate(textbox, scope);
    }

    private XElement WritePageRecordSource(string name, string value) =>
        new(_ns + "Textbox", new XAttribute("Name", name),
            new XElement(_ns + "Paragraphs", WritePositionedParagraph(new[] {
                new XElement(_ns + "TextRun", new XElement(_ns + "Value", "=" + value))
            }, ReportTextAlignment.Left)), new XElement(_ns + "CanGrow", false),
            new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", true)),
            WriteRectangle(new ReportRectangle(0, 0, 1, 1), name));

    private string WriteNonNegativeIntegerField(ReportExpressionDefinition.NonNegativeIntegerField field,
        PositionedBinding binding, string location) {
        if (binding.Dataset.FieldTypes?.TryGetValue(field.Name, out Type? type) != true || type != typeof(int)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_EXPRESSION", location,
                "The Crystal nonnegative integer style requires a typed Int32 RDL field.");
        }
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_INTEGER_DOMAIN", OfficeDiagnosticSeverity.Warning,
            $"Crystal's qualified display profile for '{field.Name}' rejects negative values. Supply nonnegative integers to preserve that profile in RDL.",
            location, lossKind: OfficeConversionLossKind.Omission));
        return FieldValue(binding, field.Name);
    }

    private string PositionedSum(ReportExpressionDefinition.Sum operation, PositionedBinding binding, PositionedScope scope) {
        string scopeName = operation.InGroup
            ? scope is PositionedScope.Group or PositionedScope.Detail && binding.GroupName is { } name ? name
                : throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", operation.FieldName, "The Crystal group summary is outside its RDL group scope.")
            : binding.Dataset.Name;
        if (binding.Dataset.FieldTypes?.TryGetValue(operation.FieldName, out Type? type) != true ||
            (type != typeof(double) && type != typeof(decimal) && type != typeof(int))) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", operation.FieldName, "The Crystal summary requires a typed numeric RDL field.");
        }
        string field = FieldValue(binding, operation.FieldName);
        string coerce = type == typeof(double) ? "CDbl" : "CDec";
        string aggregate = $"Sum({coerce}({field}), {VbString(scopeName)})";
        _positionedCalculatesNumbers = true;
        _positionedCalculatedSumOrder |= type == typeof(double) && binding.Dataset.Execution is { Sorts.Count: > 0 };
        return $"If(IsNothing({aggregate}), {coerce}(0), {aggregate})";
    }

    private string PositionedGroupPercentage(ReportExpressionDefinition.GroupPercentageOfReport operation, PositionedBinding binding,
        PositionedScope scope) {
        if (binding.Dataset.FieldTypes?.TryGetValue(operation.FieldName, out Type? type) != true || type != typeof(decimal)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", operation.FieldName, "The Crystal percentage requires a typed Currency field.");
        }
        string subtotal = PositionedSum(new ReportExpressionDefinition.Sum(operation.FieldName, InGroup: true), binding, scope);
        string total = PositionedSum(new ReportExpressionDefinition.Sum(operation.FieldName, InGroup: false), binding, scope);
        // Decimal division signals an invalid zero total, while the finite result uses the native Number operation order.
        return $"(Function(total As Decimal) If(total = 0D, CObj(1D / total), CObj(100R * CDbl({subtotal}) / CDbl(total))))({total})";
    }

    private string PositionedCalculatedSum(ReportExpressionDefinition.CalculatedSum operation, PositionedBinding binding, string location) {
        if (operation.Dataset != binding.Dataset.Name) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location, "The calculated summary is outside its RDL dataset scope.");
        }
        string operand = WritePositionedScalarFormula(operation.Input, binding, PositionedScope.Detail, location, datasetSummand: true);
        string aggregate = $"Sum({operand}, {VbString(operation.Dataset)})";
        if (aggregate.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "The Crystal calculated summary exceeds the RDL expression limit.");
        }
        _positionedCalculatesNumbers = true;
        _positionedCalculatedSumOrder |= binding.Dataset.Execution is { } execution && (execution.HasGroups || execution.Sorts.Count != 0);
        return aggregate;
    }

    private string PositionedScale(ReportExpressionDefinition.ScaledNumber operation, PositionedBinding binding) {
        string field = FieldValue(binding, operation.FieldName);
        _positionedCalculatesNumbers = true;
        return $"If(IsNothing({field}), Nothing, CObj(CDbl({field}) * {RdlNumber(operation.Multiplier)} / {RdlNumber(operation.Divisor)}))";
    }

    private string PositionedCharacterCount(ReportExpressionDefinition.CharacterCount operation, PositionedBinding binding) {
        if (binding.Dataset.FieldTypes?.TryGetValue(operation.FieldName, out Type? type) != true || type != typeof(string)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_EXPRESSION", operation.FieldName,
                "The Crystal character count requires a typed string RDL field.");
        }
        string field = FieldValue(binding, operation.FieldName);
        string character = VbCharacter(operation.Character);
        string maximum = operation.MaximumInputCodeUnits.ToString(CultureInfo.InvariantCulture);
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CHARACTER_COUNT_RANGE", OfficeDiagnosticSeverity.Information,
            $"Crystal permits at most {maximum} UTF-16 code units in this loop. The report work budget can lower that limit. The RDL expression applies neither limit, and counts text with characters outside the basic Unicode range that Crystal evaluation rejects.",
            operation.FieldName, lossKind: OfficeConversionLossKind.Omission));
        string value = $"CStr({field})";
        return $"If(IsNothing({field}), Nothing, CObj(CDbl(Len({value}) - Len(Replace({value}, {character}, \"\", 1, -1, 0)))))";
    }

    private static string Color(int rgb) => "#" + (rgb & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
}
