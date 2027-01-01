using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    /// <summary>Supplies the document-root parent after the final rendering cascade, never the body's styles.</summary>
    internal (HtmlComputedStyle Computed, HtmlRenderBoxStyle Used) ResolvePageStyleParent() {
        foreach (var pair in _computedStyles.Elements) {
            if (pair.Key.LocalName.Equals("html", StringComparison.OrdinalIgnoreCase))
                return (pair.Value, KeepGeneratedWhitespace(pair.Value, Resolve(pair.Key, _viewportWidth)));
        }
        return (new HtmlComputedStyle(new Dictionary<string, string>()), new HtmlRenderBoxStyle {
            Font = new OfficeFontInfo(_options.DefaultFontFamily, _options.DefaultFontSize),
            LineHeight = _options.DefaultFontSize * _options.DefaultLineHeight,
            Color = OfficeColor.Black,
            WhiteSpaceCollapse = "preserve"
        });
    }

    /// <summary>Generated margin text keeps its spaces and line breaks until the stylesheet sets white-space for the page or its root.</summary>
    private static HtmlRenderBoxStyle KeepGeneratedWhitespace(HtmlComputedStyle computed, HtmlRenderBoxStyle root) {
        if (computed.HasCascadeState("white-space") || computed.HasCascadeState("white-space-collapse")) return root;
        root = root.Clone();
        root.WhiteSpaceCollapse = "preserve";
        return root;
    }

    internal HtmlComputedStyleSet PageComputedStyles => _computedStyles;
    internal System.Threading.CancellationToken PageCancellationToken => _cancellationToken;

    /// <summary>Uses the ordinary font sizing and leading owners for a computed non-DOM paged context.</summary>
    internal HtmlRenderBoxStyle ResolvePageTypography(
        HtmlComputedStyle computed, HtmlRenderBoxStyle parent, double viewportWidth, double viewportHeight, string source) {
        double previousWidth = _activeContainerWidth, previousHeight = _activeContainerHeight;
        double previousViewportWidth = _viewportWidth, previousViewportHeight = _viewportHeight;
        double previousAdvance = _activeCharacterAdvance;
        bool previousUpright = _activeUprightVerticalText;
        try {
            _viewportWidth = _activeContainerWidth = viewportWidth;
            _viewportHeight = _activeContainerHeight = viewportHeight;
            string writingMode = ResolveWritingMode(computed.GetValue("writing-mode"), parent.WritingMode);
            string textOrientation = ResolveTextOrientation(computed.GetValue("text-orientation"), parent.TextOrientation);
            _activeUprightVerticalText = textOrientation == "upright" && writingMode is "vertical-rl" or "vertical-lr";
            _activeCharacterAdvance = ContainsCharacterUnit(computed.GetValue("font-size"))
                ? _measureCharacterAdvance(parent) : double.NaN;
            string family = ResolveFontFamily(string.Empty, computed, parent.Font.FamilyName, _options.DefaultFontFamily);
            HtmlFontSizeContext? context = _fontDefaults.HasValue
                ? ResolveBrowserFontSize(string.Empty, computed, family, parent, true, string.Empty) : null;
            double size = context?.Pixels ?? ResolveComputedFontSize(string.Empty, computed,
                computed.GetValue("font-size"), parent.Font.Size, true, string.Empty);
            OfficeFontFaceDescriptor descriptor = ResolveFontFaceDescriptor(string.Empty, computed, parent.FontDescriptor);
            var font = new OfficeFontInfo(family, size, descriptor, descriptor.ToStyle());
            _activeCharacterAdvance = ContainsCharacterUnit(computed.GetValue("line-height"))
                ? _measureCharacterAdvance(new HtmlRenderBoxStyle { Font = font, FontDescriptor = descriptor }) : double.NaN;
            double leading = ResolveComputedLineHeight(computed, size, parent, out double alignment, out bool natural);
            OfficeColor fallback = computed.IsResetValue("color") ? OfficeColor.Black : parent.Color;
            string colorValue = computed.GetValue("color");
            bool supportedColor = HtmlRenderCssValues.TryColor(colorValue, out OfficeColor parsed);
            OfficeColor color = supportedColor ? parsed : fallback;
            if (colorValue.Length > 0 && !colorValue.Trim().Equals("currentcolor", StringComparison.OrdinalIgnoreCase)
                && !supportedColor)
                ReportUnsupportedGeneratedColor(source, "color", colorValue);
            _activeCharacterAdvance = ContainsCharacterUnit(computed.GetValue("letter-spacing")) || ContainsCharacterUnit(computed.GetValue("word-spacing"))
                ? _measureCharacterAdvance(new HtmlRenderBoxStyle {
                    Font = font, FontDescriptor = descriptor, WritingMode = writingMode, TextOrientation = textOrientation
                }) : double.NaN;
            double letterSpacing = ResolveInheritableTextSpacing(computed, "letter-spacing", size, parent.LetterSpacing,
                parent.LetterSpacingFontBasis, out double letterSpacingBasis);
            double wordSpacing = ResolveInheritableTextSpacing(computed, "word-spacing", size, parent.WordSpacing,
                parent.WordSpacingFontBasis, out double wordSpacingBasis);
            ResolveWhiteSpace(computed, parent, out string whiteSpaceCollapse, out string textWrapMode, out string textWrapStyle);
            return new HtmlRenderBoxStyle {
                LetterSpacing = letterSpacing, LetterSpacingFontBasis = letterSpacingBasis,
                WordSpacing = wordSpacing, WordSpacingFontBasis = wordSpacingBasis,
                TextTransform = ResolveInheritedTextTransform(computed, parent.TextTransform),
                Direction = computed.IsResetValue("direction") ? "ltr" : ResolveDirection(computed.GetValue("direction"), parent.Direction),
                Language = parent.Language,
                WhiteSpaceCollapse = whiteSpaceCollapse,
                PreserveWhitespace = whiteSpaceCollapse is "preserve" or "break-spaces" or "preserve-spaces",
                PreserveLineBreaks = whiteSpaceCollapse == "preserve-breaks",
                CollapseSegmentBreaks = whiteSpaceCollapse == "preserve-spaces",
                BreakSpaces = whiteSpaceCollapse == "break-spaces",
                PreventTextWrapping = textWrapMode == "nowrap",
                TextWrapStyle = textWrapStyle,
                Font = font, FontDescriptor = descriptor, FontSizeContext = context, Color = color,
                LineHeight = leading, InlineAlignmentLineHeight = alignment, UsesNaturalLineHeight = natural,
                WritingMode = writingMode,
                TextOrientation = textOrientation
            };
        } finally {
            _viewportWidth = previousViewportWidth;
            _viewportHeight = previousViewportHeight;
            _activeContainerWidth = previousWidth;
            _activeContainerHeight = previousHeight;
            _activeCharacterAdvance = previousAdvance;
            _activeUprightVerticalText = previousUpright;
        }
    }
}
