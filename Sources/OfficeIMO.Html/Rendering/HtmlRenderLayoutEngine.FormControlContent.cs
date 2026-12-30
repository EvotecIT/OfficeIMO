using System.Globalization;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddFormControlContent(
        ICollection<HtmlRenderVisual> visuals,
        IElement element,
        HtmlRenderBoxStyle style,
        double boxX,
        double boxY,
        double boxWidth,
        double boxHeight,
        string source,
        HtmlInlineLayout? buttonInline) {
        string tag = element.TagName.ToLowerInvariant();
        string type = NormalizeInputType(element);
        double contentX = boxX + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = boxY + style.BorderTopWidth + style.PaddingTop;
        double contentWidth = Math.Max(0.01D, boxWidth - style.HorizontalInsets);
        double contentHeight = Math.Max(0.01D, boxHeight - style.VerticalInsets);

        if (tag == "input" && type == "checkbox") {
            if (HtmlFormControlSemantics.IsIndeterminate(element)) {
                OfficeShape mark = OfficeShape.Rectangle(contentWidth * 0.65D, Math.Max(2D, contentHeight * 0.18D));
                mark.FillColor = ControlAccentColor;
                mark.StrokeWidth = 0D;
                visuals.Add(new HtmlRenderShape(mark, contentX + contentWidth * 0.175D, contentY + contentHeight * 0.41D, visuals.Count, source: source + ":indeterminate"));
            } else if (HtmlFormControlSemantics.IsEffectivelyChecked(element)) AddCheckboxMark(visuals, contentX, contentY, contentWidth, contentHeight, source);
            return;
        }
        if (tag == "input" && type == "radio") {
            ReplaceControlBackgroundWithRadio(visuals, boxX, boxY, boxWidth, boxHeight, style, source);
            if (HtmlFormControlSemantics.IsEffectivelyChecked(element)) AddRadioMark(visuals, contentX, contentY, contentWidth, contentHeight, source);
            return;
        }
        if (tag == "input" && type == "range") {
            AddRangeContent(visuals, element, contentX, contentY, contentWidth, contentHeight, source);
            return;
        }
        if (tag == "input" && type == "color") {
            AddColorContent(visuals, element, contentX, contentY, contentWidth, contentHeight, source);
            return;
        }
        if (tag == "progress" || tag == "meter") {
            AddGaugeContent(visuals, element, tag, contentX, contentY, contentWidth, contentHeight, style, source);
            return;
        }

        if (tag == "textarea") {
            string text = NormalizeControlMultilineText(HtmlFormControlSemantics.GetValues(element).FirstOrDefault() ?? string.Empty);
            bool placeholder = text.Length == 0;
            if (placeholder) text = NormalizeControlMultilineText(element.GetAttribute("placeholder") ?? string.Empty);
            bool softWrap = !string.Equals(element.GetAttribute("wrap"), "off", StringComparison.OrdinalIgnoreCase);
            HtmlRenderBoxStyle textStyle = placeholder ? ResolvePlaceholderTextStyle(element, style, contentWidth) : style;
            AddMultilineControlText(visuals, text, contentX, contentY, contentWidth, contentHeight, textStyle, placeholder, source, softWrap);
            return;
        }

        if (tag == "select") {
            AddSelectContent(visuals, element, contentX, contentY, contentWidth, contentHeight, style, source);
            return;
        }

        if (tag == "button") {
            AddButtonInlineContent(visuals, buttonInline!, contentX, contentY, contentHeight);
            return;
        }

        string value;
        bool isPlaceholder = false;
        OfficeAlignment alignment = OfficeAlignment.Left;
        if (tag == "input" && IsButtonInputType(type)) {
            value = ResolveButtonLabel(element, type);
            alignment = OfficeAlignment.Center;
        } else if (tag == "input" && type == "file") {
            value = "Choose file";
        } else {
            value = tag == "input"
                ? HtmlFormControlSemantics.GetValues(element).FirstOrDefault() ?? string.Empty
                : NormalizeControlText(element.GetAttribute("value"));
            if (type == "password" && value.Length > 0) value = new string('*', value.Length);
            if (value.Length == 0 && HtmlFormControlSemantics.IsPlaceholderApplicable(tag, type)) {
                value = NormalizeControlText(element.GetAttribute("placeholder"));
                isPlaceholder = value.Length > 0;
            }
        }

        HtmlRenderBoxStyle valueStyle = isPlaceholder ? ResolvePlaceholderTextStyle(element, style, contentWidth) : style;
        AddSingleLineControlText(
            visuals,
            value,
            contentX,
            contentY,
            contentWidth,
            contentHeight,
            valueStyle,
            isPlaceholder,
            alignment,
            source);
    }

    private HtmlInlineLayout LayoutButtonInlineContent(IElement element, HtmlRenderBoxStyle style, double width) {
        HtmlRenderBoxStyle contentStyle = style.Clone();
        if (!_styleResolver.IsPropertySpecified(element, "text-align")) {
            contentStyle.Alignment = OfficeAlignment.Center;
        }
        return LayoutInlineNodes(element.ChildNodes, width, contentStyle, 0, null, element);
    }

    private static void AddButtonInlineContent(
        ICollection<HtmlRenderVisual> visuals,
        HtmlInlineLayout inline,
        double x,
        double y,
        double height) {
        double offsetY = y + Math.Max(0D, (height - inline.Height) / 2D);
        foreach (HtmlRenderVisual visual in inline.Visuals) {
            visuals.Add(visual.Translate(x, offsetY, visuals.Count));
        }
    }

    private static void AddCheckboxMark(
        ICollection<HtmlRenderVisual> visuals,
        double x,
        double y,
        double width,
        double height,
        string source) {
        double left = x + width * 0.20D;
        double middleX = x + width * 0.43D;
        double middleY = y + height * 0.72D;
        OfficeShape first = OfficeShape.Line(left, y + height * 0.52D, middleX, middleY);
        first.StrokeColor = ControlAccentColor;
        first.StrokeWidth = Math.Max(1.5D, width * 0.13D);
        first.StrokeLineCap = OfficeStrokeLineCap.Round;
        visuals.Add(new HtmlRenderShape(first, Math.Min(left, middleX), Math.Min(y + height * 0.52D, middleY), visuals.Count, source: source + ":checked"));

        double right = x + width * 0.84D;
        OfficeShape second = OfficeShape.Line(middleX, middleY, right, y + height * 0.25D);
        second.StrokeColor = ControlAccentColor;
        second.StrokeWidth = first.StrokeWidth;
        second.StrokeLineCap = OfficeStrokeLineCap.Round;
        visuals.Add(new HtmlRenderShape(second, Math.Min(middleX, right), Math.Min(middleY, y + height * 0.25D), visuals.Count, source: source + ":checked"));
    }

    private static void ReplaceControlBackgroundWithRadio(
        ICollection<HtmlRenderVisual> visuals,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBoxStyle style,
        string source) {
        visuals.Clear();
        OfficeShape circle = OfficeShape.Ellipse(width, height);
        circle.FillColor = style.BackgroundColor;
        circle.StrokeColor = style.BorderColor;
        circle.StrokeWidth = Math.Max(1D, style.BorderWidth);
        visuals.Add(new HtmlRenderShape(circle, x, y, visuals.Count, source: source));
    }

    private static void AddRadioMark(
        ICollection<HtmlRenderVisual> visuals,
        double x,
        double y,
        double width,
        double height,
        string source) {
        double dotWidth = Math.Max(2D, width * 0.48D);
        double dotHeight = Math.Max(2D, height * 0.48D);
        OfficeShape dot = OfficeShape.Ellipse(dotWidth, dotHeight);
        dot.FillColor = ControlAccentColor;
        dot.StrokeWidth = 0D;
        visuals.Add(new HtmlRenderShape(
            dot,
            x + (width - dotWidth) / 2D,
            y + (height - dotHeight) / 2D,
            visuals.Count,
            source: source + ":checked"));
    }

    private static void AddRangeContent(
        ICollection<HtmlRenderVisual> visuals,
        IElement element,
        double x,
        double y,
        double width,
        double height,
        string source) {
        double fraction = HtmlFormControlSemantics.GetRangeFraction(element);
        double trackHeight = Math.Max(2D, Math.Min(4D, height * 0.25D));
        double trackY = y + (height - trackHeight) / 2D;
        OfficeShape track = OfficeShape.RoundedRectangle(width, trackHeight, Math.Min(width, trackHeight) / 2D);
        track.FillColor = OfficeColor.FromRgb(196, 196, 196);
        track.StrokeWidth = 0D;
        visuals.Add(new HtmlRenderShape(track, x, trackY, visuals.Count, source: source + ":track"));

        double thumbSize = Math.Max(8D, Math.Min(height, 14D));
        OfficeShape thumb = OfficeShape.Ellipse(thumbSize, thumbSize);
        thumb.FillColor = ControlAccentColor;
        thumb.StrokeColor = OfficeColor.White;
        thumb.StrokeWidth = 1D;
        visuals.Add(new HtmlRenderShape(
            thumb,
            x + fraction * Math.Max(0D, width - thumbSize),
            y + (height - thumbSize) / 2D,
            visuals.Count,
            source: source + ":thumb"));
    }

    private static void AddColorContent(
        ICollection<HtmlRenderVisual> visuals,
        IElement element,
        double x,
        double y,
        double width,
        double height,
        string source) {
        string value = HtmlFormControlSemantics.GetValues(element).FirstOrDefault() ?? string.Empty;
        OfficeColor color = HtmlRenderCssValues.TryColor(value, out OfficeColor parsed)
            ? parsed
            : OfficeColor.Black;
        OfficeShape swatch = OfficeShape.Rectangle(width, height);
        swatch.FillColor = color;
        swatch.StrokeColor = OfficeColor.FromRgb(96, 96, 96);
        swatch.StrokeWidth = 1D;
        visuals.Add(new HtmlRenderShape(swatch, x, y, visuals.Count, source: source + ":swatch"));
    }

    private void AddGaugeContent(
        ICollection<HtmlRenderVisual> visuals,
        IElement element,
        string tag,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBoxStyle style,
        string source) {
        double fraction = ResolveNumericFraction(element, 0D, tag == "progress" ? 1D : 1D, tag == "progress" ? 0D : 0D);
        OfficeShape track = OfficeShape.RoundedRectangle(width, height, Math.Min(3D, Math.Min(width, height) / 2D));
        track.FillColor = OfficeColor.FromRgb(224, 224, 224);
        track.StrokeWidth = 0D;
        visuals.Add(new HtmlRenderShape(track, x, y, visuals.Count, source: source + ":track"));
        double fillWidth = Math.Max(0.01D, width * fraction);
        OfficeShape fill = OfficeShape.RoundedRectangle(fillWidth, height, Math.Min(3D, Math.Min(fillWidth, height) / 2D));
        fill.FillColor = tag == "meter" && fraction < 0.25D ? OfficeColor.FromRgb(206, 73, 52) : ControlAccentColor;
        fill.StrokeWidth = 0D;
        visuals.Add(new HtmlRenderShape(fill, x, y, visuals.Count, source: source + ":value"));

        string label = Math.Round(fraction * 100D, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture) + "%";
        AddSingleLineControlText(visuals, label, x, y, width, height, style, false, OfficeAlignment.Center, source + ":label");
    }

    private void AddSelectContent(
        ICollection<HtmlRenderVisual> visuals,
        IElement element,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBoxStyle style,
        string source) {
        bool listBox = element.HasAttribute("multiple")
            || HtmlFormControlSemantics.GetSelectDisplaySize(element) > 1;
        if (listBox) {
            IElement[] options = element.QuerySelectorAll("option").ToArray();
            var selectedOptions = new HashSet<IElement>(HtmlFormControlSemantics.GetEffectiveSelectedOptions(element));
            double rowHeight = ResolveUsedReplacedDimension(style.LineHeight);
            int visibleRows = (int)Math.Min(options.Length, Math.Max(1D, Math.Floor(height / rowHeight)));
            int firstSelected = Array.FindIndex(options, selectedOptions.Contains);
            // Match the initial viewport of the native PDF choice appearance.
            int first = Math.Min(Math.Max(0, firstSelected), Math.Max(0, options.Length - visibleRows));
            for (int row = 0; row < visibleRows; row++) {
                IElement option = options[first + row];
                double rowY = y + row * rowHeight;
                double visibleHeight = Math.Min(rowHeight, Math.Max(0D, height - row * rowHeight));
                HtmlRenderBoxStyle rowStyle = style;
                bool disabled = HtmlFormControlSemantics.IsEffectivelyDisabled(element)
                    || HtmlFormControlSemantics.IsOptionEffectivelyDisabled(option);
                if (selectedOptions.Contains(option)) {
                    OfficeShape selection = OfficeShape.Rectangle(width, visibleHeight);
                    selection.FillColor = disabled ? ControlDisabledFillColor : ControlAccentColor;
                    selection.StrokeWidth = 0D;
                    if (style.PaintVisible) visuals.Add(new HtmlRenderShape(selection, x, rowY, visuals.Count, source: source + ":selection"));
                    rowStyle = style.Clone();
                    rowStyle.Color = disabled ? style.Color : OfficeColor.White;
                } else if (disabled) {
                    rowStyle = style.Clone();
                    rowStyle.Color = ControlDisabledBorderColor;
                }
                AddSingleLineControlText(visuals, HtmlFormControlSemantics.GetOptionLabel(option),
                    x, rowY, width, visibleHeight, rowStyle, false, OfficeAlignment.Left, source);
            }
            return;
        }

        IElement? selected = HtmlFormControlSemantics.GetEffectiveSelectedOptions(element).SingleOrDefault();
        string value = selected == null ? string.Empty : HtmlFormControlSemantics.GetOptionLabel(selected);
        AddSingleLineControlText(visuals, value, x, y, Math.Max(1D, width - 16D), height, style, false, OfficeAlignment.Left, source);

        double arrowWidth = Math.Min(8D, width * 0.12D);
        double arrowHeight = Math.Max(3D, arrowWidth * 0.55D);
        double arrowX = x + width - arrowWidth - 3D;
        double arrowY = y + (height - arrowHeight) / 2D;
        OfficeShape arrow = OfficeShape.Polygon(
            new OfficePoint(0D, 0D),
            new OfficePoint(arrowWidth, 0D),
            new OfficePoint(arrowWidth / 2D, arrowHeight));
        arrow.FillColor = style.Color;
        arrow.StrokeWidth = 0D;
        visuals.Add(new HtmlRenderShape(arrow, arrowX, arrowY, visuals.Count, source: source + ":arrow"));
    }

    private void AddSingleLineControlText(
        ICollection<HtmlRenderVisual> visuals,
        string text,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBoxStyle style,
        bool placeholder,
        OfficeAlignment alignment,
        string source) {
        if (text.Length == 0 || width <= 0D || height <= 0D) return;
        if (style.PaintVisible) _fontUsage?.Observe(text, style.Font.FamilyName, style.FontDescriptor);
        double lineHeight = Math.Min(style.LineHeight, height);
        double textY = y + Math.Max(0D, (height - lineHeight) / 2D);
        AddTextMetricVisual(visuals, new HtmlRenderText(
            text,
            x,
            textY,
            Math.Max(0.01D, width),
            Math.Max(0.01D, lineHeight),
            style.Font,
            style.Color,
            alignment,
            lineHeight,
            visuals.Count,
            linkUri: null,
            source: source,
            semanticRole: "form-control",
            layoutY: null,
            semanticNodeId: null,
            textAdvanceWidth: null,
            bidiVisualOrderResolved: false,
            semanticFragmentOrder: null,
            logicalTextOrder: null,
            underlineStyle: style.UnderlineStyle,
            strikethroughStyle: style.StrikethroughStyle,
            baseline: style.Baseline,
            decorationColor: style.DecorationColor,
            featureSettings: style.TextFeatureSettings,
            fontPalette: style.FontPalette,
            fontDescriptor: style.FontDescriptor).SetUnsynthesizedStyles(style.UnsynthesizedStyles));
    }

    private void AddMultilineControlText(
        ICollection<HtmlRenderVisual> visuals,
        string text,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBoxStyle style,
        bool placeholder,
        string source,
        bool softWrap) {
        if (text.Length == 0 || width <= 0D || height <= 0D) return;
        IReadOnlyList<string> lines = WrapTextToWidth(text, width, style, softWrap);
        double lineHeight = ResolveUsedReplacedDimension(style.LineHeight);
        int maximumLines = Math.Max(1, (int)Math.Floor(height / lineHeight));
        for (int index = 0; index < Math.Min(lines.Count, maximumLines); index++) {
            string line = lines[index];
            if (line.Length == 0) continue;
            if (style.PaintVisible) _fontUsage?.Observe(line, style.Font.FamilyName, style.FontDescriptor);
            AddTextMetricVisual(visuals, new HtmlRenderText(
                line,
                x,
                y + index * lineHeight,
                Math.Max(0.01D, width),
                Math.Min(lineHeight, Math.Max(0.01D, height - index * lineHeight)),
                style.Font,
                style.Color,
                OfficeAlignment.Left,
                lineHeight,
                visuals.Count,
                linkUri: null,
                source: source,
                semanticRole: "form-control",
                layoutY: null,
                semanticNodeId: null,
                textAdvanceWidth: null,
                bidiVisualOrderResolved: false,
                semanticFragmentOrder: null,
                logicalTextOrder: null,
                underlineStyle: style.UnderlineStyle,
                strikethroughStyle: style.StrikethroughStyle,
                baseline: style.Baseline,
                decorationColor: style.DecorationColor,
                featureSettings: style.TextFeatureSettings,
                fontPalette: style.FontPalette,
                fontDescriptor: style.FontDescriptor).SetUnsynthesizedStyles(style.UnsynthesizedStyles));
        }
    }

    private IReadOnlyList<string> WrapTextToWidth(string text, double width, HtmlRenderBoxStyle style, bool softWrap) {
        var result = new List<string>();
        foreach (string logicalLine in text.Split('\n')) {
            if (!softWrap || logicalLine.Length == 0 || MeasureInlineText(logicalLine, style) <= width + 0.0001D) {
                result.Add(logicalLine);
                continue;
            }

            string remaining = logicalLine;
            while (remaining.Length > 0) {
                int fit = 0;
                int lastWhitespace = -1;
                TextElementEnumerator elements = StringInfo.GetTextElementEnumerator(remaining);
                while (elements.MoveNext()) {
                    int end = elements.ElementIndex + elements.GetTextElement().Length;
                    if (MeasureInlineText(remaining.Substring(0, end), style) > width + 0.0001D) break;
                    fit = end;
                    if (char.IsWhiteSpace(remaining[end - 1])) lastWhitespace = end;
                }
                if (fit == 0) {
                    elements = StringInfo.GetTextElementEnumerator(remaining);
                    if (!elements.MoveNext()) break;
                    fit = elements.GetTextElement().Length;
                }
                int take = lastWhitespace > 0 ? lastWhitespace : fit;
                result.Add(remaining.Substring(0, take));
                remaining = remaining.Substring(take);
            }
        }
        return result;
    }

}
