using System.Globalization;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private readonly HtmlComputedStyleSet _computedStyles;
    private readonly HtmlRenderOptions _options;
    private readonly HtmlRenderingFontDefaults? _fontDefaults;
    private readonly HtmlDiagnosticReport _diagnostics;
    private readonly System.Threading.CancellationToken _cancellationToken;
    private double _rootFontSize;
    private readonly HtmlComputedStyle? _rootStyle;
    private readonly Dictionary<IElement, HashSet<string>> _reportedUnsupportedColors = new Dictionary<IElement, HashSet<string>>();
    private double _viewportWidth;
    private double _viewportHeight;
    private double _activeContainerWidth = double.NaN;
    private double _activeContainerHeight = double.NaN;
    private readonly Func<HtmlRenderBoxStyle, double> _measureCharacterAdvance;
    private readonly Func<HtmlRenderBoxStyle, InlineFontBox?>? _measureFontBox;
    private double _activeCharacterAdvance = double.NaN;
    private bool _activeUprightVerticalText;

    internal HtmlRenderStyleResolver(HtmlComputedStyleSet computedStyles, HtmlRenderOptions options, HtmlDiagnosticReport diagnostics,
        Func<HtmlRenderBoxStyle, double> measureCharacterAdvance,
        System.Threading.CancellationToken cancellationToken = default,
        Func<HtmlRenderBoxStyle, InlineFontBox?>? measureFontBox = null) {
        _computedStyles = computedStyles;
        _options = options;
        _fontDefaults = computedStyles.FontDefaults ?? HtmlRenderingFontDefaults.ForRendering(options);
        _diagnostics = diagnostics;
        _measureCharacterAdvance = measureCharacterAdvance;
        _measureFontBox = measureFontBox;
        _cancellationToken = cancellationToken;
        _viewportWidth = options.Mode == HtmlRenderMode.Paged ? options.PageWidth : options.ViewportWidth;
        _viewportHeight = options.Mode == HtmlRenderMode.Paged ? options.PageHeight : options.ViewportHeight ?? 1056D;
        _rootFontSize = options.DefaultFontSize;
        foreach (KeyValuePair<IElement, HtmlComputedStyle> entry in computedStyles.Elements) {
            if (!string.Equals(entry.Key.LocalName, "html", StringComparison.OrdinalIgnoreCase)) continue;
            _rootStyle = entry.Value;
            if (_fontDefaults.HasValue && entry.Value.FontSizeContext is HtmlFontSizeContext rootContext) {
                _rootFontSize = rootContext.Pixels;
                break;
            }
            ResolveSpecifiedRootFontSize(entry.Value);
            break;
        }
    }

    internal double RootFontSize => _rootFontSize;

    internal void SetViewport(double width, double height) {
        if (_viewportWidth == width && _viewportHeight == height) return;
        _viewportWidth = width;
        _viewportHeight = height;
        if (_rootStyle == null || _options.Mode != HtmlRenderMode.Paged) return;
        if (!_fontDefaults.HasValue) {
            ResolveSpecifiedRootFontSize(_rootStyle);
        } else {
            string family = ResolveElementFontFamily("html", _rootStyle, _options.DefaultFontFamily, _options);
            _rootFontSize = ResolveBrowserFontSize("html", _rootStyle, family, null, false, string.Empty, viewportRoot: true).Pixels;
        }
    }

    private void ResolveSpecifiedRootFontSize(HtmlComputedStyle root) {
        if (root.IsImplicitlyInheritedValue("font-size") || root.IsInheritedValue("font-size")) return;
        _rootFontSize = ResolveFontSize(root.GetValue("font-size"), _options.DefaultFontSize, _options.DefaultFontSize);
    }

    internal HtmlRenderBoxStyle Resolve(IElement element, double containingWidth, HtmlRenderBoxStyle? parent = null) {
        HtmlComputedStyle computed = _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? found)
            ? found
            : new HtmlComputedStyle(new Dictionary<string, string>());
        return ResolveCore(element, computed, containingWidth, parent, false, string.Empty);
    }

    /// <summary>
    /// Resolves like <see cref="Resolve(IElement, double, HtmlRenderBoxStyle?)"/>. When no containing width can change
    /// the result and the resolution reported nothing, also returns the context a repeated resolve would leave.
    /// </summary>
    internal HtmlRenderBoxStyle Resolve(IElement element, double containingWidth, HtmlRenderBoxStyle? parent,
        out WidthIndependentResolution? widthIndependent) {
        HtmlComputedStyle computed = _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? found)
            ? found
            : new HtmlComputedStyle(new Dictionary<string, string>());
        int diagnosticCount = _diagnostics.Count;
        HtmlRenderBoxStyle style = ResolveCore(element, computed, containingWidth, parent, false, string.Empty);
        // Only percentages, the img dimension source and size containers read the containing width.
        bool independent = _diagnostics.Count == diagnosticCount
            && parent?.ContainerType is not ("inline-size" or "size")
            && !element.LocalName.Equals("img", StringComparison.OrdinalIgnoreCase)
            && (element.GetAttribute("width")?.IndexOf('%') ?? -1) < 0
            && !GetDeclarationFacts(computed).HasPercentages;
        widthIndependent = independent ? CaptureResolution() : null;
        return style;
    }

    /// <summary>
    /// Resolves like <see cref="Resolve(IElement, double, HtmlRenderBoxStyle?)"/>. When the resolution reported nothing,
    /// also returns the context that resolving the same element, width and parent again would leave.
    /// </summary>
    internal HtmlRenderBoxStyle ResolveRepeatable(IElement element, double containingWidth, HtmlRenderBoxStyle? parent,
        out WidthIndependentResolution? repeatable) {
        int diagnosticCount = _diagnostics.Count;
        HtmlRenderBoxStyle style = Resolve(element, containingWidth, parent);
        repeatable = _diagnostics.Count == diagnosticCount ? CaptureResolution() : null;
        return style;
    }

    /// <summary>
    /// Leaves the length context that repeating a resolve with the same inputs would leave, or returns false
    /// when the viewport has changed since and the style must be resolved again.
    /// </summary>
    internal bool TryRestoreResolution(WidthIndependentResolution resolution) {
        if (!resolution.ViewportWidth.Equals(_viewportWidth) || !resolution.ViewportHeight.Equals(_viewportHeight)) return false;
        _activeContainerWidth = resolution.ContainerWidth;
        _activeContainerHeight = resolution.ContainerHeight;
        _activeCharacterAdvance = resolution.CharacterAdvance;
        _activeUprightVerticalText = resolution.UprightVerticalText;
        return true;
    }

    internal sealed class WidthIndependentResolution {
        internal WidthIndependentResolution(double viewportWidth, double viewportHeight,
            double containerWidth, double containerHeight, double characterAdvance, bool uprightVerticalText) {
            ViewportWidth = viewportWidth;
            ViewportHeight = viewportHeight;
            ContainerWidth = containerWidth;
            ContainerHeight = containerHeight;
            CharacterAdvance = characterAdvance;
            UprightVerticalText = uprightVerticalText;
        }

        internal double ViewportWidth { get; }
        internal double ViewportHeight { get; }
        internal double ContainerWidth { get; }
        internal double ContainerHeight { get; }
        internal double CharacterAdvance { get; }
        internal bool UprightVerticalText { get; }
    }

    /// <summary>
    /// Percentages and stretched sizes and limits of a positioned box refer to its containing block,
    /// and a stretched box fills what its insets leave of it.
    /// </summary>
    internal void ApplyPositionedPercentages(IElement element, HtmlRenderBoxStyle style, double containingWidth, double containingHeight,
        double horizontalInsets, double verticalInsets, HtmlPseudoElementKind? kind = null) {
        if (!(kind.HasValue ? _computedStyles.TryGetPseudoStyle(element, kind.Value, out HtmlComputedStyle? computed)
            : _computedStyles.Elements.TryGetValue(element, out computed)) || computed == null) return;
        computed = PhysicalizeLogicalProperties(computed, style.WritingMode, style.Direction);
        double previousWidth = _activeContainerWidth, previousHeight = _activeContainerHeight, previousAdvance = _activeCharacterAdvance;
        // Relative lengths refer to this box and not to the one resolved last.
        _activeContainerWidth = style.ContainerUnitWidth ?? double.NaN;
        _activeContainerHeight = style.ContainerUnitHeight ?? double.NaN;
        _activeCharacterAdvance = style.CharacterAdvance;
        style.ExplicitWidth = Read("width", vertical: false) ?? style.ExplicitWidth;
        style.MinWidth = Read("min-width", vertical: false) ?? style.MinWidth;
        style.MaxWidth = Read("max-width", vertical: false) ?? style.MaxWidth;
        style.ExplicitHeight = Read("height", vertical: true) ?? style.ExplicitHeight;
        style.MinHeight = Read("min-height", vertical: true) ?? style.MinHeight;
        style.MaxHeight = Read("max-height", vertical: true) ?? style.MaxHeight;
        _activeContainerWidth = previousWidth;
        _activeContainerHeight = previousHeight;
        _activeCharacterAdvance = previousAdvance;

        double? Read(string property, bool vertical) {
            string value = ResolveStretchSize(computed.GetValue(property), style, vertical, vertical ? verticalInsets : horizontalInsets);
            return value.IndexOf('%') < 0 ? null : vertical
                ? ReadVerticalLength(value, null, containingHeight, style.Font.Size)
                : ReadLength(value, null, containingWidth, style.Font.Size);
        }
    }

    internal bool UsesPositionedPercentageHeight(IElement element, HtmlRenderBoxStyle style) {
        if (!_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) return false;
        computed = PhysicalizeLogicalProperties(computed, style.WritingMode, style.Direction);
        return Uses("height") || Uses("min-height") || Uses("max-height");

        bool Uses(string property) => ResolveStretchSize(computed.GetValue(property), style, vertical: true).IndexOf('%') >= 0;
    }

    internal bool TryResolvePseudo(
        IElement element,
        HtmlPseudoElementKind kind,
        double containingWidth,
        HtmlRenderBoxStyle parent,
        out HtmlRenderBoxStyle style) {
        if (!_computedStyles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle computed)) {
            style = null!;
            return false;
        }

        string semanticRole = kind switch {
            HtmlPseudoElementKind.Before => "generated-before",
            HtmlPseudoElementKind.After => "generated-after",
            HtmlPseudoElementKind.Marker => "list-marker",
            HtmlPseudoElementKind.FootnoteCall => "footnote-call",
            HtmlPseudoElementKind.FootnoteMarker => "footnote-marker",
            HtmlPseudoElementKind.FirstLetter => "first-letter",
            HtmlPseudoElementKind.FirstLine => "first-line",
            _ => "form-control"
        };
        // The letter inherits from the text it starts, which an inline descendant or ::first-line can style.
        if (kind == HtmlPseudoElementKind.FirstLetter && parent.Origin != null) computed = computed.InheritFrom(parent.Origin.Computed);
        style = ResolveCore(element, computed, containingWidth, parent, true, semanticRole);
        return true;
    }

    /// <summary>Resolves a style again as if <paramref name="parent"/> were the box it inherits from.</summary>
    internal HtmlRenderBoxStyle ResolveUnder(HtmlRenderStyleOrigin origin, double containingWidth, HtmlRenderBoxStyle parent) =>
        ResolveCore(origin.Element, parent.Origin == null ? origin.Computed : origin.Computed.InheritFrom(parent.Origin.Computed),
            containingWidth, parent, origin.PseudoSemanticRole.Length > 0, origin.PseudoSemanticRole);

    internal bool IsPseudoPropertySpecified(IElement element, HtmlPseudoElementKind kind, string propertyName) =>
        _computedStyles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle computed)
        && computed.IsSpecifiedValue(propertyName);

    internal bool IsPseudoPropertyAuthored(IElement element, HtmlPseudoElementKind kind, string propertyName) =>
        _computedStyles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle computed)
        && HasAuthoredValue(computed, propertyName);

    /// <summary>The element's text-justify mode, whether or not it owns any text; null without a computed style.</summary>
    internal string? ResolveTextJustifyMode(IElement element) =>
        _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)
            ? ResolveTextJustifyMode(computed.GetValue("text-justify"))
            : null;

    internal bool IsPropertySpecified(IElement element, string propertyName) =>
        _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)
        && computed.IsSpecifiedValue(propertyName);

    /// <summary>Includes explicit CSS inheritance and resets, while rollback exposes the UA default.</summary>
    internal bool IsPropertyAuthored(IElement element, string propertyName) =>
        _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)
        && HasAuthoredValue(computed, propertyName);

    private HtmlRenderBoxStyle ResolveCore(
        IElement element,
        HtmlComputedStyle computed,
        double containingWidth,
        HtmlRenderBoxStyle? parent,
        bool pseudoElement,
        string pseudoSemanticRole) {
        string tag = element.TagName.ToLowerInvariant();
        double viewportWidth = _viewportWidth;
        double viewportHeight = _viewportHeight;
        string writingMode = ResolveWritingMode(computed.GetValue("writing-mode"), parent?.WritingMode);
        string textOrientation = ResolveTextOrientation(computed.GetValue("text-orientation"), parent?.TextOrientation);
        _activeUprightVerticalText = (writingMode == "vertical-rl" || writingMode == "vertical-lr")
            && textOrientation == "upright";
        _activeContainerWidth = parent?.ContainerType == "inline-size" || parent?.ContainerType == "size"
            ? containingWidth
            : parent?.ContainerUnitWidth ?? viewportWidth;
        _activeContainerHeight = parent?.ContainerType == "size"
            ? ResolveDefiniteContentHeight(parent) ?? viewportHeight
            : parent?.ContainerUnitHeight ?? viewportHeight;
        double parentFontSize = parent?.Font.Size ?? _options.DefaultFontSize;
        string fontSizeValue = computed.GetValue("font-size");
        _activeCharacterAdvance = ContainsCharacterUnit(fontSizeValue)
            ? _measureCharacterAdvance(parent ?? new HtmlRenderBoxStyle { Font = new OfficeFontInfo(_options.DefaultFontFamily, _options.DefaultFontSize) })
            : double.NaN;
        string fontTag = pseudoElement ? string.Empty : tag;
        string defaultFamily = !pseudoElement && UsesDocumentMonospaceFamily(tag, _options)
            ? ResolveInitialFontFamily(tag, _options)
            : parent?.Font.FamilyName ?? _options.DefaultFontFamily;
        // Explicit CSS inheritance uses the parent's surviving family, including
        // Document mode's code tags whose unstyled fallback remains monospace.
        if (computed.IsInheritedValue("font-family") && !computed.IsImplicitlyInheritedValue("font-family"))
            defaultFamily = parent?.Font.FamilyName ?? _options.DefaultFontFamily;
        string family = pseudoElement
            ? ResolveFontFamily(fontTag, computed, defaultFamily, ResolveInitialFontFamily(fontTag, _options))
            : ResolveElementFontFamily(fontTag, computed, defaultFamily, _options);
        if (_fontDefaults.HasValue && HtmlFontSizePolicy.IsSoleGenericMonospace(family)) family = "monospace";
        HtmlFontSizeContext? fontSizeContext = _fontDefaults.HasValue
            ? ResolveBrowserFontSize(tag, computed, family, parent, pseudoElement, pseudoSemanticRole)
            : null;
        double fontSize = fontSizeContext?.Pixels ?? ResolveComputedFontSize(tag, computed, fontSizeValue, parentFontSize,
            pseudoElement, pseudoSemanticRole);
        OfficeFontFaceDescriptor fontDescriptor = ResolveFontFaceDescriptor(
            fontTag,
            computed,
            parent?.FontDescriptor ?? OfficeFontFaceDescriptor.Regular);
        string display = pseudoElement
            ? ResolvePseudoDisplay(computed.GetValue("display"))
            : ResolveDisplay(element, computed);
        // An inline box cannot turn the direction of the lines it is part of, so it becomes a box of its own.
        if (display == "inline" && parent != null && writingMode != parent.WritingMode && tag is not ("br" or "math")) display = "inline-block";
        bool propagatedUnderline = parent != null && parent.UnderlineStyle != OfficeTextDecorationStyle.None
            && CanReceiveTextDecoration(display, computed.GetValue("position"), computed.GetValue("float"));
        OfficeFontStyle fontStyle = ResolveTextDecorations(fontTag, computed);
        bool defaultLink = !pseudoElement && tag == "a" && element.HasAttribute("href");
        if (defaultLink && !HasAuthoredValue(computed, "text-decoration-line") && !HasAuthoredValue(computed, "text-decoration")) {
            fontStyle |= OfficeFontStyle.Underline;
        }
        // Decoration follows boxes. A contents element forwards an ancestor's band,
        // but its own declarations and tag defaults cannot originate one.
        if (display == "contents") fontStyle &= ~(OfficeFontStyle.Underline | OfficeFontStyle.Strikethrough);
        bool ownsUnderline = (fontStyle & OfficeFontStyle.Underline) == OfficeFontStyle.Underline;
        if (propagatedUnderline) fontStyle |= OfficeFontStyle.Underline;
        fontStyle &= ~(OfficeFontStyle.Bold | OfficeFontStyle.Italic);
        fontStyle |= fontDescriptor.ToStyle();
        OfficeTextDecorationStyle decorationStyle = ResolveTextDecorationStyle(computed.GetValue("text-decoration-style"));
        string direction = ResolveDirection(computed.GetValue("direction"), parent?.Direction);
        string unicodeBidi = NormalizeCssValue(computed.GetValue("unicode-bidi"), "normal");
        // A box with lines of its own is already isolated from the text around it.
        if (unicodeBidi == "isolate" && display is not ("inline" or "contents")) unicodeBidi = "normal";
        string language = ResolveLanguage(element, parent?.Language);

        string fontVariant = string.IsNullOrWhiteSpace(computed.GetValue("font-variant"))
            ? parent?.FontVariant ?? "normal"
            : computed.GetValue("font-variant").Trim().ToLowerInvariant();
        string fontVariantCaps = string.IsNullOrWhiteSpace(computed.GetValue("font-variant-caps"))
            ? fontVariant
            : computed.GetValue("font-variant-caps").Trim().ToLowerInvariant();
        string textTransform = ResolveTextTransform(element, computed, parent?.TextTransform ?? "none");
        // Petite capitals use the small-cap route, as CSS Fonts allows when a font has no petite caps.
        bool approximateSmallCaps = fontVariantCaps.IndexOf("small-caps", StringComparison.OrdinalIgnoreCase) >= 0
            || fontVariantCaps.IndexOf("petite-caps", StringComparison.OrdinalIgnoreCase) >= 0;
        OfficeTextFeatureSettings textFeatureSettings = ResolveTextFeatureSettings(computed);
        DeclarationFacts declarationFacts = GetDeclarationFacts(computed);
        _activeCharacterAdvance = declarationFacts.HasCharacterUnits
            ? _measureCharacterAdvance(new HtmlRenderBoxStyle {
                Font = new OfficeFontInfo(family, fontSize, fontDescriptor, fontStyle),
                FontDescriptor = fontDescriptor,
                TextFeatureSettings = textFeatureSettings,
                WritingMode = writingMode,
                TextOrientation = textOrientation
            })
            : double.NaN;
        string fontPalette = ResolveInheritedKeyword(computed.GetValue("font-palette"), parent?.FontPalette, "normal");

        double lineHeight = ResolveComputedLineHeight(computed, fontSize, parent, out double alignmentLineHeight, out bool usesNaturalLineHeight);
        string verticalAlign = ResolveTextVerticalAlign(pseudoElement ? string.Empty : tag, computed);
        int baselineLevel = ResolveTextBaselineLevel(verticalAlign, parent?.BaselineLevel ?? 0);
        double baselineOffset = ResolveTextBaselineOffset(
            verticalAlign,
            parent?.BaselineOffset ?? 0D,
            parent?.Font.Size ?? fontSize,
            fontSize,
            lineHeight);
        if (baselineLevel == 0 && Math.Abs(baselineOffset) > 0.000001D) baselineLevel = baselineOffset < 0D ? 1 : -1;
        // middle, text-top and text-bottom shift an inline box against its parent's font. The shift
        // is a position, not a superscript or subscript, so it does not change the baseline level.
        bool inlineLevel = display.StartsWith("inline", StringComparison.Ordinal) || pseudoElement && display == "inline";
        double keywordShift = inlineLevel && (verticalAlign is "middle" or "text-top" or "text-bottom")
            ? ResolveVerticalAlignKeywordShift(verticalAlign, new HtmlRenderBoxStyle {
                Font = new OfficeFontInfo(family, fontSize, fontDescriptor, fontStyle),
                FontDescriptor = fontDescriptor,
                LineHeight = lineHeight,
                InlineAlignmentLineHeight = alignmentLineHeight,
                UsesNaturalLineHeight = usesNaturalLineHeight
            }, parent)
            : 0D;
        string lineRelativeAlign = !inlineLevel ? string.Empty
            : verticalAlign is "top" or "bottom" ? verticalAlign
            : display == "inline" ? parent?.LineRelativeAlign ?? string.Empty
            : string.Empty;
        // A top or bottom box starts a group; inline descendants stay in it. An atomic inline box, such as an
        // inline-block, joins its parent's group without passing the group to its own contents.
        bool startsLineRelativeGroup = inlineLevel && verticalAlign is "top" or "bottom";
        string atomicLineRelativeAlign = inlineLevel && display != "inline" && !startsLineRelativeGroup
            ? parent?.LineRelativeAlign ?? string.Empty
            : string.Empty;
        OfficeColor color = defaultLink && !HasAuthoredValue(computed, "color")
            ? OfficeColor.FromRgb(0, 0, 238)
            : tag == "mark" && !pseudoElement && !HasAuthoredValue(computed, "color")
            ? OfficeColor.Black
            : computed.IsInheritedValue("color") && parent != null
            ? parent.Color
            : ResolveColor(element, computed.GetValue("color"), parent?.Color ?? OfficeColor.Black, pseudoElement, "color");
        ResolveWhiteSpace(computed, parent, out string whiteSpaceCollapse, out string textWrapMode, out string textWrapStyle);
        bool defaultCentered = (tag == "caption" || (tag == "math" && display == "block"))
            && (string.IsNullOrWhiteSpace(computed.GetValue("text-align")) || computed.IsImplicitlyInheritedValue("text-align"));
        OfficeAlignment alignment = ResolveAlignment(computed.GetValue("text-align"), direction, parent,
            out bool justifyText, out bool justifyAll);
        bool textAlignJustify = justifyText && !defaultCentered;
        // text-align-last is inherited on its own. A justify-all declared on this element also sets it,
        // unless a text-align-last declaration wins the cascade. Without a declaration this element
        // keeps its parent's computed last-line value, including one that came from justify-all; an
        // inherited start or end keyword resolves against this element's direction.
        string lastLineValue = computed.GetValue("text-align-last").Trim().ToLowerInvariant();
        bool declaresLastLine = computed.IsResetValue("text-align-last")
            || lastLineValue.Length > 0 && !computed.IsImplicitlyInheritedValue("text-align-last");
        bool declaresJustifyAll = justifyAll && !computed.IsImplicitlyInheritedValue("text-align");
        OfficeAlignment? computedTextAlignLast = declaresJustifyAll && !OutranksTextAlign(computed, "text-align-last")
                ? OfficeAlignment.Justify
            : declaresLastLine || parent == null ? ResolveTextAlignLast(lastLineValue, direction, parent)
            : lastLineValue is "start" or "end" ? ResolveTextAlignLast(lastLineValue, direction, parent)
            : parent.ComputedTextAlignLast;
        OfficeAlignment? textAlignLast = computedTextAlignLast;
        string textJustifyMode = ResolveTextJustifyMode(computed.GetValue("text-justify"));
        bool textJustifyNone = textJustifyMode == "none";
        // text-justify applies to text, so it does not decide whether the block's lines are justified:
        // runs with none keep their spaces, and inline descendants can override it.
        justifyText = textAlignJustify;
        var style = new HtmlRenderBoxStyle {
            Origin = new HtmlRenderStyleOrigin(element, computed, parent, pseudoSemanticRole),
            Display = display,
            DisplayWasSpecified = computed.IsSpecifiedValue("display") || computed.IsInheritedValue("display"),
            PaintVisible = ResolvePaintVisibility(computed.GetValue("visibility"), parent),
            Font = new OfficeFontInfo(family, fontSize, fontDescriptor, fontStyle),
            FontSizeContext = fontSizeContext,
            FontDescriptor = fontDescriptor,
            UnderlineStyle = propagatedUnderline && !ownsUnderline
                ? parent!.UnderlineStyle
                : (fontStyle & OfficeFontStyle.Underline) == OfficeFontStyle.Underline
                    ? decorationStyle
                    : OfficeTextDecorationStyle.None,
            StrikethroughStyle = (fontStyle & OfficeFontStyle.Strikethrough) == OfficeFontStyle.Strikethrough
                ? decorationStyle
                : OfficeTextDecorationStyle.None,
            Baseline = baselineOffset switch {
                < 0D => OfficeTextBaseline.Superscript,
                > 0D => OfficeTextBaseline.Subscript,
                _ => OfficeTextBaseline.Normal
            },
            BaselineLevel = baselineLevel,
            BaselineScale = 1D,
            BaselineOffset = baselineOffset + keywordShift,
            VerticalAlignShift = keywordShift,
            VerticalAlignParentFontSize = parent?.Font.Size ?? fontSize,
            LineRelativeAlign = lineRelativeAlign,
            // ::before and ::after share their originating element but are separate boxes, so each has its own group.
            LineRelativeAlignRoot = startsLineRelativeGroup ? pseudoElement ? (element, pseudoSemanticRole) : element
                : lineRelativeAlign.Length > 0 || atomicLineRelativeAlign.Length > 0 ? parent?.LineRelativeAlignRoot
                : null,
            AtomicLineRelativeAlign = atomicLineRelativeAlign,
            LineRelativeAlignOffset = startsLineRelativeGroup ? baselineOffset + keywordShift : parent?.LineRelativeAlignOffset ?? 0D,
            Color = color,
            DecorationColor = propagatedUnderline && !ownsUnderline
                ? parent!.DecorationColor
                : ResolveColor(element, computed.GetValue("text-decoration-color"), color, pseudoElement, "text-decoration-color"),
            Alignment = defaultCentered ? OfficeAlignment.Center : alignment,
            JustifyText = justifyText,
            TextAlignJustify = textAlignJustify,
            TextJustifyNone = textJustifyNone,
            ComputedTextAlignLast = computedTextAlignLast,
            LegacyBlockAlign = ResolveLegacyBlockAlign(computed.GetValue("text-align"), parent),
            TextAlignLast = textAlignLast,
            TextJustifyMode = textJustifyMode,
            TextIndent = ResolveTextIndent(element, computed, fontSize, parent),
            CharacterAdvance = _activeCharacterAdvance,
            LineHeight = lineHeight,
            UsesNaturalLineHeight = usesNaturalLineHeight,
            InlineAlignmentLineHeight = alignmentLineHeight,
            LetterSpacing = ResolveInheritableTextSpacing(computed, "letter-spacing", fontSize, parent?.LetterSpacing,
                parent?.LetterSpacingFontBasis ?? double.NaN, out double letterSpacingBasis),
            LetterSpacingFontBasis = letterSpacingBasis,
            WordSpacing = ResolveInheritableTextSpacing(computed, "word-spacing", fontSize, parent?.WordSpacing,
                parent?.WordSpacingFontBasis ?? double.NaN, out double wordSpacingBasis),
            WordSpacingFontBasis = wordSpacingBasis,
            SemanticRole = pseudoElement ? pseudoSemanticRole : ResolveSemanticRole(tag),
            PreserveWhitespace = whiteSpaceCollapse is "preserve" or "break-spaces" or "preserve-spaces",
            PreserveLineBreaks = whiteSpaceCollapse == "preserve-breaks",
            CollapseSegmentBreaks = whiteSpaceCollapse == "preserve-spaces",
            BreakSpaces = whiteSpaceCollapse == "break-spaces",
            WhiteSpaceCollapse = whiteSpaceCollapse,
            PreventTextWrapping = textWrapMode == "nowrap",
            TextWrapStyle = textWrapStyle,
            TextOverflow = ResolveTextOverflow(computed.GetValue("text-overflow")),
            LineClamp = ResolveLineClamp(computed),
            ListStyleType = ResolveListStyleType(computed),
            ListStylePosition = ResolveListStylePosition(computed),
            ListStyleImage = ResolveListStyleImage(computed),
            FontVariant = fontVariantCaps,
            TextFeatureSettings = textFeatureSettings,
            FontPalette = fontPalette,
            UnsynthesizedStyles = ResolveUnsynthesizedStyles(computed, parent),
            TextTransform = textTransform,
            ApproximateSmallCaps = approximateSmallCaps,
            Language = language,
            Direction = direction,
            UnicodeBidi = unicodeBidi,
            WritingMode = writingMode,
            TextOrientation = textOrientation,
            RubyPosition = ResolveRubyPosition(computed.GetValue("ruby-position"), parent?.RubyPosition),
            RubyAlign = ResolveRubyAlign(computed.GetValue("ruby-align"), parent?.RubyAlign),
            OverflowWrap = ResolveOverflowWrap(ResolveOverflowWrapDeclaration(computed), parent?.OverflowWrap),
            WordBreak = ResolveWordBreak(computed.GetValue("word-break"), parent?.WordBreak),
            Hyphens = ResolveHyphens(computed.GetValue("hyphens"), parent?.Hyphens),
            HyphenateCharacter = ResolveHyphenateCharacter(computed.GetValue("hyphenate-character"), parent?.HyphenateCharacter),
            HyphenateLimitLines = ResolveHyphenateLimitLines(computed.GetValue("hyphenate-limit-lines"), parent?.HyphenateLimitLines),
            HyphenateLimitLast = ResolveHyphenateLimitLast(computed.GetValue("hyphenate-limit-last"), parent?.HyphenateLimitLast),
            BorderBox = string.Equals(computed.GetValue("box-sizing"), "border-box", StringComparison.OrdinalIgnoreCase)
        };
        ResolveTabSize(
            computed.GetValue("tab-size"),
            computed.IsInheritedValue("tab-size"),
            computed.IsResetValue("tab-size"),
            parent?.TabSize ?? 8D,
            parent?.TabSizeIsLength ?? false,
            fontSize,
            out double tabSize,
            out bool tabSizeIsLength);
        style.TabSize = tabSize;
        style.TabSizeIsLength = tabSizeIsLength;
        ResolveHyphenateLimitChars(computed.GetValue("hyphenate-limit-chars"), parent, style);
        style.HyphenateLimitZone = ResolveHyphenateLimitZone(computed.GetValue("hyphenate-limit-zone"), containingWidth, fontSize, parent?.HyphenateLimitZone ?? 0D);
        style.ContainerType = ResolveContainerTypeValue(computed);
        style.ContainerUnitWidth = _activeContainerWidth;
        style.ContainerUnitHeight = _activeContainerHeight;

        HtmlComputedStyle physicalComputed = PhysicalizeLogicalProperties(computed, writingMode, direction);
        if (!pseudoElement) {
            ApplyDefaultMargins(tag, fontSize, style);
            // A list inside another list continues it, so it adds no space of its own.
            if (tag is "ul" or "ol" && IsNestedList(element)) style.MarginBottom = 0D;
            if (_options.UsesBrowserBlockSpacing) ApplyBrowserBlockSpacing(element, tag, fontSize, style);
            ApplyQuirksMargins(element, tag, fontSize, style);
        }
        if (!pseudoElement) ApplyTableDefaults(element, physicalComputed, parent, style);
        if (!pseudoElement && !style.BorderBox && !HasAuthoredValue(physicalComputed, "box-sizing")
            && UsesBorderBoxByDefault(element, tag)) style.BorderBox = true;
        if (!pseudoElement && tag == "img") ApplyLegacyImageSpacing(element, computed, style);
        ApplyBoxValues(physicalComputed, containingWidth, fontSize, style);
        if (!pseudoElement && tag == "body" && _options.FlowPlacement != null) {
            // The margins around a page belong to the document that the HTML is placed in.
            style.MarginTop = style.MarginRight = style.MarginBottom = style.MarginLeft = 0D;
            style.MarginLeftAuto = style.MarginRightAuto = false;
        }
        if (!pseudoElement && tag == "table" && !HasAuthoredValue(physicalComputed, "margin-bottom") && IsInsideTableCell(element)) style.MarginBottom = 0D;
        if (!pseudoElement && tag == "fieldset") ApplyFieldsetDefaults(physicalComputed, fontSize, style);
        if (!pseudoElement && tag == "legend") ApplyLegendDefaults(physicalComputed, style);
        if (!pseudoElement && tag == "table"
            && string.Equals(element.GetAttribute("align")?.Trim(), "center", StringComparison.OrdinalIgnoreCase)) {
            // Legacy table alignment is a presentational hint. Authored CSS margins win.
            if (!HasAuthoredValue(physicalComputed, "margin-left")) style.MarginLeftAuto = true;
            if (!HasAuthoredValue(physicalComputed, "margin-right")) style.MarginRightAuto = true;
        }
        ApplyDimensions(element, physicalComputed, containingWidth, fontSize, parent, style, !pseudoElement);
        ApplyReplacedElementValues(computed, fontSize, style);
        if (!pseudoElement) ApplyDefaultBackground(element, tag, computed, style);
        if (declarationFacts.HasPaintState || _options.MaxTextShadowLayers <= 0)
            ApplyPaint(element, computed, style, pseudoElement);
        ReportUnimplementedProperties(element, computed);
        if (!pseudoElement && tag == "hr") ApplyRuleDefaults(element, physicalComputed, style);
        if (!pseudoElement) ApplyLegacyTableBorders(element, tag, physicalComputed, parent, style);
        ApplyInheritedTextShadows(computed, style, parent);
        if (declarationFacts.HasPaintState) ApplyTextPaint(computed, style, parent);
        if (style.OutlineColorInvert) {
            OfficeColor backdrop = style.BackgroundColor ?? parent?.BackgroundColor ?? OfficeColor.White;
            style.OutlineColor = OfficeColor.FromRgba((byte)(255 - backdrop.R), (byte)(255 - backdrop.G), (byte)(255 - backdrop.B), backdrop.A);
        }
        ApplyOverflow(computed, style);
        ApplyFloat(computed, style);
        if (!pseudoElement) ApplyLegacyFloat(element, tag, computed, style);
        ApplyPositioning(physicalComputed, style);
        if (!pseudoElement && parent != null && parent.LegacyBlockAlign.Length > 0 && !display.StartsWith("inline", StringComparison.Ordinal)
            && IsBlockFlowContainer(parent.Display)
            && style.Position is not ("absolute" or "fixed") && style.FloatSide is "" or "none") {
            // A -webkit-center, -webkit-right or -webkit-left parent (div align) also aligns its child
            // blocks in normal flow, as HTML's legacy alignment does; flex and grid items keep their
            // own alignment. Authored horizontal margins win.
            bool authoredMargins = HasAuthoredValue(physicalComputed, "margin-left") || HasAuthoredValue(physicalComputed, "margin-right");
            if (!authoredMargins) {
                if (parent.LegacyBlockAlign is "center" or "right") style.MarginLeftAuto = true;
                if (parent.LegacyBlockAlign is "center" or "left") style.MarginRightAuto = true;
            }
        }
        style.StartsAtRight = parent is { Direction: "rtl", WritingMode: "horizontal-tb" } && !display.StartsWith("inline", StringComparison.Ordinal)
            && IsBlockFlowContainer(parent.Display)
            && style.Position is not ("absolute" or "fixed") && style.FloatSide is "" or "none";
        style.TransformAppliesToBox = IsTransformableBox(element, style, parent, pseudoElement);
        // Positioned layout temporarily uses a static clone; retain applicability here.
        style.Clip = style.Position is "absolute" or "fixed"
            ? NormalizeCssValue(computed.GetValue("clip"), "auto")
            : "auto";
        if (declarationFacts.HasOptionalLayoutGroups) {
            ApplyFlex(computed, containingWidth, fontSize, style);
            if (style.Display == "flex"
                && string.Equals(computed.GetValue("display").Trim(), "-webkit-box", StringComparison.OrdinalIgnoreCase)
                && string.Equals(computed.GetValue("-webkit-box-orient").Trim(), "vertical", StringComparison.OrdinalIgnoreCase)) {
                style.FlexDirection = "column";
            }
            ApplyColumns(computed, containingWidth, fontSize, style);
            ApplyGrid(computed, style);
        }
        ApplyTable(computed, style);
        if (computed.IsInheritedValue("border-spacing") && parent != null) {
            style.BorderSpacingX = parent.BorderSpacingX;
            style.BorderSpacingY = parent.BorderSpacingY;
            style.UnsupportedBorderSpacing = parent.UnsupportedBorderSpacing;
        }
        if (!pseudoElement && tag == "table" && !HasAuthoredValue(computed, "border-spacing")) {
            // The attribute or the browser default gives way to author CSS for this table, but not to spacing inherited from around it.
            style.BorderSpacingX = style.BorderSpacingY =
                HtmlLegacyAttributes.TryPixels(element.GetAttribute("cellspacing"), out double cellSpacing) ? cellSpacing : 2D;
            style.UnsupportedBorderSpacing = string.Empty;
        }
        if (!pseudoElement && tag == "table" && !HasAuthoredValue(computed, "border-collapse")
            && FindLegacyTableBorders(element) is { Rules.Length: > 0 }) style.BorderCollapse = "collapse";
        ApplyBreaks(computed, style);
        ApplyPdfSemanticTag(computed.GetValue("-officeimo-pdf-tag-type"), style);
        ApplyBookmark(computed, style);
        style.StringSet = computed.GetValue("string-set").Trim();
        CaptureIntrinsicSizes(element, physicalComputed, style, parent, pseudoElement, containingWidth, fontSize);
        ResolveTextDecorationGeometry(element, computed, style, parent, ownsUnderline);
        ReportUnsupportedIntrinsicDimensions(element, physicalComputed, style, parent, pseudoElement);
        ShareValuesOfSameDeclarations(computed, style);
        return style;
    }

    private static string ResolveContainerTypeValue(HtmlComputedStyle computed) {
        string value = computed.GetValue("container-type").Trim().ToLowerInvariant();
        if (value == "size" || value == "inline-size") return value;
        string shorthand = computed.GetValue("container");
        int slash = shorthand.IndexOf('/');
        if (slash >= 0) {
            value = shorthand.Substring(slash + 1).Trim().ToLowerInvariant();
            if (value == "size" || value == "inline-size") return value;
        }
        return "normal";
    }

    // word-wrap is the legacy name of overflow-wrap. As aliases, the declaration that wins the
    // cascade between them applies: the more important or specific one, then the later one.
    // A declaration that resets the property, such as initial or unset, also wins over the other
    // spelling and restores normal; an empty value without a declaration inherits.
    private static string ResolveOverflowWrapDeclaration(HtmlComputedStyle computed) {
        bool wordWrapDeclared = IsDeclared(computed, "word-wrap");
        bool overflowWrapDeclared = IsDeclared(computed, "overflow-wrap");
        string winner = !wordWrapDeclared ? "overflow-wrap"
            : !overflowWrapDeclared ? "word-wrap"
            : computed.TryGetCascadePriority("word-wrap", out HtmlCssCascadePriority wordWrapPriority)
                && computed.TryGetCascadePriority("overflow-wrap", out HtmlCssCascadePriority overflowWrapPriority)
                && wordWrapPriority.OutranksOrEquals(overflowWrapPriority)
                ? "word-wrap" : "overflow-wrap";
        if (computed.IsResetValue(winner)) return "normal";
        return computed.GetValue(winner);

        // Values copied from the parent are not declarations; with neither spelling declared the
        // parent's resolved wrapping is inherited.
        static bool IsDeclared(HtmlComputedStyle style, string property) =>
            !string.IsNullOrWhiteSpace(style.GetValue(property)) && !style.IsImplicitlyInheritedValue(property)
            || style.IsResetValue(property);
    }

    // Whether a declaration of property, including a reset such as initial, wins the cascade over
    // this element's text-align declaration.
    private static bool OutranksTextAlign(HtmlComputedStyle computed, string property) =>
        (!string.IsNullOrWhiteSpace(computed.GetValue(property)) || computed.IsResetValue(property))
        && !computed.IsImplicitlyInheritedValue(property)
        && computed.TryGetCascadePriority(property, out HtmlCssCascadePriority priority)
        && (!computed.TryGetCascadePriority("text-align", out HtmlCssCascadePriority textAlign)
            || computed.IsImplicitlyInheritedValue("text-align")
            || priority.OutranksOrEquals(textAlign));

    private static string ResolveOverflowWrap(string value, string? inherited) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited ?? "normal";
        if (normalized == "normal" || normalized == "break-word" || normalized == "anywhere") return normalized;
        return "normal";
    }

    private static string ResolveWordBreak(string value, string? inherited) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited ?? "normal";
        if (normalized == "normal" || normalized == "break-all" || normalized == "keep-all" || normalized == "break-word") return normalized;
        return "normal";
    }

    private static string ResolveHyphens(string value, string? inherited) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited ?? "manual";
        return normalized == "none" || normalized == "manual" || normalized == "auto" ? normalized : "manual";
    }

    private static string ResolveHyphenateCharacter(string value, string? inherited) {
        string normalized = value.Trim();
        if (normalized.Length == 0 || string.Equals(normalized, "inherit", StringComparison.OrdinalIgnoreCase) || string.Equals(normalized, "unset", StringComparison.OrdinalIgnoreCase)) return inherited ?? "-";
        if (string.Equals(normalized, "auto", StringComparison.OrdinalIgnoreCase)) return "-";
        if (normalized.Length >= 2 && (normalized[0] == '\'' && normalized[normalized.Length - 1] == '\'' || normalized[0] == '"' && normalized[normalized.Length - 1] == '"')) {
            string decoded = HtmlCssEscapeDecoder.Decode(normalized.Substring(1, normalized.Length - 2));
            return decoded.Length <= 8 ? decoded : inherited ?? "-";
        }
        return inherited ?? "-";
    }

    private static void ResolveHyphenateLimitChars(string value, HtmlRenderBoxStyle? parent, HtmlRenderBoxStyle style) {
        style.HyphenateMinimumWordLength = parent?.HyphenateMinimumWordLength ?? 5;
        style.HyphenateMinimumPrefixLength = parent?.HyphenateMinimumPrefixLength ?? 2;
        style.HyphenateMinimumSuffixLength = parent?.HyphenateMinimumSuffixLength ?? 2;
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return;
        string[] tokens = HtmlRenderCssValues.SplitWhitespace(normalized).ToArray();
        int[] values = tokens
            .Select((token, index) => token == "auto"
                ? index == 0 ? 5 : 2
                : int.TryParse(token, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed >= 1 ? parsed : -1)
            .ToArray();
        if (values.Length is < 1 or > 3 || values.Any(parsed => parsed < 1)) return;
        style.HyphenateMinimumWordLength = 5;
        style.HyphenateMinimumPrefixLength = 2;
        style.HyphenateMinimumSuffixLength = 2;
        style.HyphenateMinimumWordLength = Math.Min(values[0], 10000);
        if (values.Length >= 2) style.HyphenateMinimumPrefixLength = Math.Min(values[1], 10000);
        if (values.Length >= 3) style.HyphenateMinimumSuffixLength = Math.Min(values[2], 10000);
    }

    private static int? ResolveHyphenateLimitLines(string value, int? inherited) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited;
        if (normalized == "no-limit") return null;
        return int.TryParse(normalized, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed >= 1
            ? Math.Min(parsed, 10000)
            : inherited;
    }

    private static string ResolveHyphenateLimitLast(string value, string? inherited) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited ?? "none";
        return normalized == "none" || normalized == "always"
            ? normalized
            : inherited ?? "none";
    }

    private double ResolveHyphenateLimitZone(string value, double containingWidth, double fontSize, double inherited) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited;
        if (TryResolveLength(normalized, containingWidth, fontSize, _rootFontSize, out double parsed)) return Math.Max(0D, parsed);
        return 0D;
    }

    private void ResolveTabSize(
        string value,
        bool inheritsComputedValue,
        bool resetsToInitial,
        double inherited,
        bool inheritedIsLength,
        double fontSize,
        out double size,
        out bool isLength) {
        if (resetsToInitial) {
            size = 8D;
            isLength = false;
            return;
        }
        string normalized = value.Trim().ToLowerInvariant();
        if (inheritsComputedValue || normalized.Length == 0 || normalized == "inherit" || normalized == "unset") {
            size = inherited;
            isLength = inheritedIsLength;
            return;
        }
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
            && parsed >= 0D && !double.IsNaN(parsed) && !double.IsInfinity(parsed)
            ) {
            size = parsed;
            isLength = false;
            return;
        }
        if (HtmlRenderCssValues.HasExplicitLengthSyntax(normalized, allowPercentage: false, allowUnitlessZero: true)
            && TryResolveLength(normalized, fontSize, fontSize, _rootFontSize, out parsed)
            && parsed >= 0D && !double.IsNaN(parsed) && !double.IsInfinity(parsed)) {
            size = parsed;
            isLength = true;
            return;
        }
        size = 8D;
        isLength = false;
    }

    // Percentages, bare or inside calc(), min(), max() or clamp(), inherit as percentages and resolve
    // against each element's own font size. Font-relative lengths keep the font size of the element
    // that declared them, recorded as the basis; a value without a percentage inherits as resolved.
    private double ResolveInheritableTextSpacing(HtmlComputedStyle computed, string property, double fontSize,
        double? parentValue, double parentBasis, out double basis) {
        string value = computed.GetValue(property);
        if (parentValue.HasValue && computed.IsInheritedValue(property)) {
            basis = double.IsNaN(parentBasis) ? fontSize : parentBasis;
            return value.IndexOf('%') >= 0 ? ResolveTextSpacing(value, fontSize, parentValue.Value, basis) : parentValue.Value;
        }
        basis = fontSize;
        return computed.IsResetValue(property) ? 0D : ResolveTextSpacing(value, fontSize, parentValue ?? 0D);
    }

    private double ResolveTextSpacing(string value, double fontSize, double inherited, double? emFontSize = null) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return inherited;
        if (normalized == "normal") return 0D;
        return TryResolveLength(normalized, fontSize, emFontSize ?? fontSize, _rootFontSize, out double parsed)
            && !double.IsNaN(parsed) && !double.IsInfinity(parsed)
            ? parsed
            : 0D;
    }

    private static string ResolveTextOverflow(string value) {
        IReadOnlyList<string> values = HtmlRenderCssValues.SplitWhitespace(value.Trim().ToLowerInvariant());
        return values.Count > 0 && string.Equals(values[values.Count - 1], "ellipsis", StringComparison.Ordinal)
            ? "ellipsis"
            : "clip";
    }

    private static int? ResolveLineClamp(HtmlComputedStyle computed) {
        string value = computed.GetValue("line-clamp").Trim();
        if (value.Length == 0) value = computed.GetValue("-webkit-line-clamp").Trim();
        string token = HtmlRenderCssValues.SplitWhitespace(value).FirstOrDefault() ?? string.Empty;
        return int.TryParse(token, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int parsed)
            && parsed > 0
            ? Math.Min(parsed, 10000)
            : null;
    }

    private static bool ResolvePaintVisibility(string value, HtmlRenderBoxStyle? parent) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0 || normalized == "inherit" || normalized == "unset") return parent?.PaintVisible ?? true;
        return normalized != "hidden" && normalized != "collapse";
    }

    private void ApplyOverflow(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        string shorthand = computed.GetValue("overflow");
        IReadOnlyList<string> values = HtmlRenderCssValues.SplitWhitespace(shorthand);
        if (values.Count == 1) {
            SetOverflowX(style, values[0]);
            SetOverflowY(style, values[0]);
        } else if (values.Count == 2) {
            SetOverflowX(style, values[0]);
            SetOverflowY(style, values[1]);
        } else if (values.Count > 2) {
            style.UnsupportedOverflowX = shorthand.Trim();
            style.UnsupportedOverflowY = shorthand.Trim();
        }

        string overflowX = computed.GetValue("overflow-x");
        if (!string.IsNullOrWhiteSpace(overflowX)) {
            SetOverflowX(style, overflowX);
        }
        string overflowY = computed.GetValue("overflow-y");
        if (!string.IsNullOrWhiteSpace(overflowY)) {
            SetOverflowY(style, overflowY);
        }
        string overflowClipMargin = computed.GetValue("overflow-clip-margin");
        if (!string.IsNullOrWhiteSpace(overflowClipMargin)) {
            bool parsed = HtmlCssOverflowClipMarginParser.TryParse(
                overflowClipMargin,
                style.Font.Size,
                _rootFontSize,
                _viewportWidth,
                _viewportHeight,
                out string clipMarginBox,
                out double clipMargin, style.CharacterAdvance);
            style.OverflowClipMarginBox = clipMarginBox;
            style.OverflowClipMargin = clipMargin;
            if (!parsed) style.UnsupportedOverflowClipMargin = overflowClipMargin.Trim().ToLowerInvariant();
        }

        if (style.OverflowX == "visible" && style.OverflowY != "visible" && style.OverflowY != "clip") style.OverflowX = "auto";
        if (style.OverflowY == "visible" && style.OverflowX != "visible" && style.OverflowX != "clip") style.OverflowY = "auto";
        if (style.OverflowX == "clip" && style.OverflowY != "visible" && style.OverflowY != "clip") style.OverflowX = "hidden";
        if (style.OverflowY == "clip" && style.OverflowX != "visible" && style.OverflowX != "clip") style.OverflowY = "hidden";
    }

    private static string NormalizeOverflow(string value, out string unsupported) {
        unsupported = string.Empty;
        string normalized = string.IsNullOrWhiteSpace(value) ? "visible" : value.Trim().ToLowerInvariant();
        if (normalized == "visible" || normalized == "hidden" || normalized == "clip" || normalized == "auto" || normalized == "scroll") return normalized;
        unsupported = normalized;
        return "visible";
    }

    private void ApplyTable(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        string captionSide = computed.GetValue("caption-side").Trim().ToLowerInvariant();
        if (captionSide.Length == 0 || captionSide == "top") {
            style.CaptionSide = "top";
        } else if (captionSide == "bottom") {
            style.CaptionSide = "bottom";
        } else {
            style.UnsupportedCaptionSide = captionSide;
            style.CaptionSide = "top";
        }

        string tableLayout = computed.GetValue("table-layout").Trim().ToLowerInvariant();
        if (tableLayout.Length == 0 || tableLayout == "auto") {
            style.TableLayout = "auto";
        } else if (tableLayout == "fixed") {
            style.TableLayout = "fixed";
        } else {
            style.UnsupportedTableLayout = tableLayout;
            style.TableLayout = "auto";
        }

        string borderCollapse = computed.GetValue("border-collapse").Trim().ToLowerInvariant();
        if (borderCollapse.Length == 0 || borderCollapse == "separate") {
            style.BorderCollapse = "separate";
        } else if (borderCollapse == "collapse") {
            style.BorderCollapse = "collapse";
        } else {
            style.UnsupportedBorderCollapse = borderCollapse;
            style.BorderCollapse = "separate";
        }

        style.HidesEmptyCells = computed.GetValue("empty-cells").Trim().Equals("hide", StringComparison.OrdinalIgnoreCase);

        string borderSpacing = computed.GetValue("border-spacing");
        if (string.IsNullOrWhiteSpace(borderSpacing)) return;
        if (!HtmlCssTableParser.TryParseBorderSpacing(borderSpacing, style.Font.Size, _rootFontSize, _viewportWidth, _viewportHeight,
                out double spacingX, out double spacingY, style.CharacterAdvance)) {
            style.UnsupportedBorderSpacing = borderSpacing.Trim().ToLowerInvariant();
        }
        style.BorderSpacingX = spacingX;
        style.BorderSpacingY = spacingY;
    }

    private static void ApplyFloat(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        style.FloatSide = NormalizeFloatSide(computed.GetValue("float"), style.Direction, out string unsupportedFloat);
        style.UnsupportedFloat = unsupportedFloat;
        style.ClearSide = NormalizeClearSide(computed.GetValue("clear"), style.Direction, out string unsupportedClear);
        style.UnsupportedClear = unsupportedClear;
    }

    private static void SetOverflowX(HtmlRenderBoxStyle style, string value) {
        style.OverflowX = NormalizeOverflow(value, out string unsupported);
        style.UnsupportedOverflowX = unsupported;
    }

    private static void SetOverflowY(HtmlRenderBoxStyle style, string value) {
        style.OverflowY = NormalizeOverflow(value, out string unsupported);
        style.UnsupportedOverflowY = unsupported;
    }

    private static string NormalizeFloatSide(string value, string direction, out string unsupported) {
        unsupported = string.Empty;
        string normalized = string.IsNullOrWhiteSpace(value) ? "none" : value.Trim().ToLowerInvariant();
        if (normalized == "none" || normalized == "left" || normalized == "right" || normalized == "footnote") return normalized;
        if (normalized == "inline-start") return direction == "rtl" ? "right" : "left";
        if (normalized == "inline-end") return direction == "rtl" ? "left" : "right";
        unsupported = normalized;
        return "none";
    }

    private static string NormalizeClearSide(string value, string direction, out string unsupported) {
        unsupported = string.Empty;
        string normalized = string.IsNullOrWhiteSpace(value) ? "none" : value.Trim().ToLowerInvariant();
        if (normalized == "none" || normalized == "left" || normalized == "right" || normalized == "both") return normalized;
        if (normalized == "inline-start") return direction == "rtl" ? "right" : "left";
        if (normalized == "inline-end") return direction == "rtl" ? "left" : "right";
        unsupported = normalized;
        return "none";
    }

    private static string ResolveDirection(string value, string? inherited) {
        string normalized = string.IsNullOrWhiteSpace(value) ? inherited ?? "ltr" : value.Trim().ToLowerInvariant();
        return normalized == "rtl" ? "rtl" : "ltr";
    }

    private static string ResolveLanguage(IElement element, string? inherited) {
        string? language = element.GetAttribute("lang");
        if (language == null) language = element.GetAttribute("xml:lang");
        // An explicit empty language means unknown, rather than inheriting an ancestor's dictionary.
        return language == null ? inherited ?? string.Empty : language.Trim();
    }

    internal static bool IsBlockElement(IElement element, HtmlRenderBoxStyle style) {
        string display = style.Display;
        if (display == "none" || display == "contents") return false;
        if (display == "block" || display == "table" || display is "table-row" or "table-cell" or "table-row-group" or "table-header-group" or "table-footer-group" || display == "list-item" || display == "flex" || display == "grid" || display == "flow-root") return true;
        if (display == "inline" || display == "inline-table" || display == "inline-block" || display == "inline-flex" || display == "inline-grid") return false;
        return HtmlElementDisplay.IsDefaultBlockTag(element.TagName);
    }

    internal static string DescribeSource(IElement element) {
        if (HtmlRenderSourceIdentity.TryGet(element, out string identity)) return identity;
        string tag = LowerTagName(element);
        if (!string.IsNullOrWhiteSpace(element.Id)) return tag + "#" + element.Id;
        string? className = element.GetAttribute("class");
        if (!string.IsNullOrWhiteSpace(className)) return tag + "." + className!.Trim().Replace(' ', '.');
        return tag;
    }

    // Layout labels every painted box with its source, so this runs for each table cell. An unprefixed
    // ASCII lowercase local name already is the lowercased tag name; only other names need a new string.
    private static string LowerTagName(IElement element) {
        string localName = element.LocalName;
        if (element.Prefix == null && localName.Length > 0) {
            bool lower = true;
            foreach (char character in localName) {
                if (character > 0x7F || character >= 'A' && character <= 'Z') {
                    lower = false;
                    break;
                }
            }
            if (lower) return localName;
        }
        return element.TagName.ToLowerInvariant();
    }

    /// <summary>The largest font size in CSS pixels, as browsers limit it.</summary>
    private const double MaximumFontSize = 10_000D;

    internal double ResolveFontSize(string value, double parentFontSize, double rootFontSize) {
        if (string.IsNullOrWhiteSpace(value)) return parentFontSize;
        string normalized = value.Trim().ToLowerInvariant();
        if (HtmlRenderCssValues.TryResolveFontSizeKeyword(
                normalized, parentFontSize, _options.DefaultFontSize, out double keywordSize)) {
            return keywordSize;
        }

        return TryResolveLength(normalized, parentFontSize, parentFontSize, rootFontSize, out double size, out bool calculated) &&
            !double.IsNaN(size) && !double.IsInfinity(size) && (size >= 0D || calculated)
            // A size that rounds to nothing in the output formats is no size.
            ? size < 0.001D ? 0D : Math.Min(MaximumFontSize, size)
            : parentFontSize;
    }

    private static OfficeFontStyle ResolveTextDecorations(string tag, HtmlComputedStyle computed) {
        OfficeFontStyle result = OfficeFontStyle.Regular;
        string decoration = computed.GetValue("text-decoration-line");
        // The u, ins, s, strike and del decorations are user-agent defaults; authored text-decoration replaces them.
        bool tagDefault = !HasAuthoredValue(computed, "text-decoration-line") && !HasAuthoredValue(computed, "text-decoration");
        if (tagDefault && tag is "u" or "ins" || decoration.IndexOf("underline", StringComparison.OrdinalIgnoreCase) >= 0) result |= OfficeFontStyle.Underline;
        if (tagDefault && (tag == "s" || tag == "strike" || tag == "del") || decoration.IndexOf("line-through", StringComparison.OrdinalIgnoreCase) >= 0) result |= OfficeFontStyle.Strikethrough;
        return result;
    }

    private static bool HasAuthoredValue(HtmlComputedStyle computed, string property) =>
        !computed.IsOriginRevertedValue(property)
        && (computed.IsSpecifiedValue(property)
            || computed.IsResetValue(property)
            || computed.IsInheritedValue(property) && !computed.IsImplicitlyInheritedValue(property));

    private static OfficeTextDecorationStyle ResolveTextDecorationStyle(string value) => value.Trim().ToLowerInvariant() switch {
        "double" => OfficeTextDecorationStyle.Double,
        "dotted" => OfficeTextDecorationStyle.Dotted,
        "dashed" => OfficeTextDecorationStyle.Dashed,
        "wavy" => OfficeTextDecorationStyle.Wavy,
        _ => OfficeTextDecorationStyle.Single
    };


    private static double ResolveDefaultTagFontSize(string tag, double inherited) =>
        HtmlFontSizePolicy.ResolveHtmlDefault(tag, new HtmlFontSizeContext(inherited, true, string.Empty, false)).Pixels;

    internal static string ResolveDisplay(IElement element, string value, string webkitBoxOrient = "", bool hasLineClamp = false) {
        string tag = element.TagName.ToLowerInvariant();
        if (tag == "dialog" && !element.HasAttribute("open") && string.IsNullOrWhiteSpace(value)) return "none";
        if (string.Equals(value.Trim(), "-webkit-box", StringComparison.OrdinalIgnoreCase)) {
            // A vertical box with one text item uses inline line layout for clamping;
            // boxes with multiple child items retain their vertical flex stacking.
            return hasLineClamp
                && element.Children.Length <= 1
                && string.Equals(webkitBoxOrient.Trim(), "vertical", StringComparison.OrdinalIgnoreCase)
                ? "block"
                : "flex";
        }
        if (!string.IsNullOrWhiteSpace(value)) return ResolveReplacedInternalDisplay(element, value.Trim().ToLowerInvariant());
        if (tag == "math" && string.Equals(element.GetAttribute("display"), "block", StringComparison.OrdinalIgnoreCase)) return "block";
        if (tag == "li") return "list-item";
        if (tag == "table") return "table";
        if (tag == "caption") return "table-caption";
        if (tag == "colgroup") return "table-column-group";
        if (tag == "col") return "table-column";
        if (tag == "thead") return "table-header-group";
        if (tag == "tbody") return "table-row-group";
        if (tag == "tfoot") return "table-footer-group";
        if (tag == "tr") return "table-row";
        if (tag == "td" || tag == "th") return "table-cell";
        return HtmlElementDisplay.GetDefaultValue(element);
    }

    private static string ResolvePseudoDisplay(string value) =>
        string.IsNullOrWhiteSpace(value) ? "inline" : value.Trim().ToLowerInvariant();

    private static string ResolveListStyleType(HtmlComputedStyle computed) {
        string type = computed.GetValue("list-style-type").Trim();
        if (type.Length > 0) return type;
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(computed.GetValue("list-style"))) {
            if (string.Equals(token, "none", StringComparison.OrdinalIgnoreCase)) return "none";
            if (!string.Equals(token, "inside", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(token, "outside", StringComparison.OrdinalIgnoreCase)
                && !token.StartsWith("url(", StringComparison.OrdinalIgnoreCase)) return token;
        }

        return string.Empty;
    }

    private static string ResolveListStylePosition(HtmlComputedStyle computed) {
        string position = computed.GetValue("list-style-position").Trim().ToLowerInvariant();
        if (position == "inside" || position == "outside") return position;
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(computed.GetValue("list-style"))) {
            if (string.Equals(token, "inside", StringComparison.OrdinalIgnoreCase)
                || string.Equals(token, "outside", StringComparison.OrdinalIgnoreCase)) return token.ToLowerInvariant();
        }
        return "outside";
    }

    private static string ResolveListStyleImage(HtmlComputedStyle computed) {
        string image = computed.GetValue("list-style-image").Trim();
        if (image.Length > 0) return image;
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(computed.GetValue("list-style"))) {
            if (token.StartsWith("url(", StringComparison.OrdinalIgnoreCase)) return token;
        }
        return "none";
    }

    internal static bool IsDefaultBlockElement(IElement element) => HtmlElementDisplay.IsDefaultBlockTag(element.TagName);

    private OfficeColor ResolveColor(IElement element, string value, OfficeColor fallback, bool pseudoElement, string property) {
        string normalized = value.Trim();
        if (normalized.Length == 0 || string.Equals(normalized, "currentcolor", StringComparison.OrdinalIgnoreCase)) return fallback;
        if (HtmlRenderCssValues.TryColor(normalized, out OfficeColor color)) return color;
        ReportUnsupportedColor(element, pseudoElement, property, normalized);
        return fallback;
    }

    private void ReportUnsupportedColor(IElement element, bool pseudoElement, string property, string value) {
        string key = (pseudoElement ? "pseudo:" : string.Empty) + property;
        if (!_reportedUnsupportedColors.TryGetValue(element, out HashSet<string>? properties)) {
            properties = new HashSet<string>(StringComparer.Ordinal);
            _reportedUnsupportedColors[element] = properties;
        }
        if (!properties.Add(key)) return;
        string source = DescribeSource(element) + (pseudoElement ? "::generated" : string.Empty);
        ReportUnsupportedColor(source, property, value);
    }

    private void ReportUnsupportedColor(string source, string property, string value) {
        _diagnostics.Add(
            "OfficeIMO.Html.Renderer",
            HtmlRenderDiagnosticCodes.ColorValueUnsupported,
            "A CSS color value outside the static color contract used its property fallback.",
            OfficeDiagnosticSeverity.Warning,
            source,
            property + "=" + value,
            OfficeConversionLossKind.Approximation);
    }

    private static OfficeAlignment ResolveAlignment(
        string value,
        string direction,
        HtmlRenderBoxStyle? parent,
        out bool justify,
        out bool justifyAll) {
        justify = false;
        justifyAll = false;
        bool rightToLeft = string.Equals(direction, "rtl", StringComparison.Ordinal);
        OfficeAlignment start = rightToLeft ? OfficeAlignment.Right : OfficeAlignment.Left;
        switch (value.Trim().ToLowerInvariant()) {
            case "center":
            case "-webkit-center":
            case "-moz-center":
                return OfficeAlignment.Center;
            case "right":
            case "-webkit-right":
            case "-moz-right":
                return OfficeAlignment.Right;
            case "left":
            case "-webkit-left":
            case "-moz-left":
                return OfficeAlignment.Left;
            case "end":
                return rightToLeft ? OfficeAlignment.Left : OfficeAlignment.Right;
            case "justify":
                // Lines that are not justified, such as the last line, align to start.
                justify = true;
                return start;
            case "justify-all":
                justify = true;
                justifyAll = true;
                return start;
            case "match-parent" when parent != null:
                // The parent's start and end are already resolved against its own direction. Its
                // text-align value is matched; this element's own text-justify then applies.
                // Justified text keeps justify, so its automatic last line aligns to this element's start.
                justify = parent.TextAlignJustify;
                justifyAll = parent.TextAlignJustify && parent.ComputedTextAlignLast == OfficeAlignment.Justify;
                return parent.TextAlignJustify ? start : parent.Alignment;
            default:
                return start;
        }
    }

    private static string ResolveLegacyBlockAlign(string value, HtmlRenderBoxStyle? parent) =>
        value.Trim().ToLowerInvariant() switch {
            "-webkit-center" or "-moz-center" => "center",
            "-webkit-right" or "-moz-right" => "right",
            "-webkit-left" or "-moz-left" => "left",
            "match-parent" => parent?.LegacyBlockAlign ?? string.Empty,
            _ => string.Empty
        };

    // text-align-last applies to the last line of a block and to lines ending in a
    // forced break. Null keeps auto: the line follows text-align, and justified
    // text falls back to start.
    private static OfficeAlignment? ResolveTextAlignLast(
        string value,
        string direction,
        HtmlRenderBoxStyle? parent) {
        bool rightToLeft = string.Equals(direction, "rtl", StringComparison.Ordinal);
        switch (value.Trim().ToLowerInvariant()) {
            case "left": return OfficeAlignment.Left;
            case "right": return OfficeAlignment.Right;
            case "center": return OfficeAlignment.Center;
            case "justify": return OfficeAlignment.Justify;
            case "start": return rightToLeft ? OfficeAlignment.Right : OfficeAlignment.Left;
            case "end": return rightToLeft ? OfficeAlignment.Left : OfficeAlignment.Right;
            // The parent's computed value; this element's own text-justify then applies. inherit
            // stays as a keyword when the parent's value came from justify-all.
            case "match-parent":
            case "inherit":
                return parent?.ComputedTextAlignLast;
            default: return null;
        }
    }

    // CSS Text 3 text-justify, with the legacy distribute value as inter-character.
    // none turns justification off.
    private static string ResolveTextJustifyMode(string value) => value.Trim().ToLowerInvariant() switch {
        "none" => "none",
        "inter-word" => "inter-word",
        "inter-character" or "distribute" => "inter-character",
        _ => "auto"
    };

    private static string ResolveSemanticRole(string tag) {
        if (tag.Length == 2 && tag[0] == 'h' && tag[1] >= '1' && tag[1] <= '6') return "heading-" + tag[1];
        if (tag == "p") return "paragraph";
        if (tag == "li") return "list-item";
        if (tag == "th") return "table-header";
        if (tag == "td") return "table-cell";
        if (tag == "figcaption") return "caption";
        return tag;
    }

    // white-space is a shorthand for white-space-collapse and text-wrap-mode, and text-wrap for
    // text-wrap-mode and text-wrap-style. For each part, the declaration that wins the cascade
    // among the shorthand and its longhands applies, as if the shorthand had been expanded.
    // Only this element's own declarations compete: a part none of them sets inherits the
    // parent's resolved longhand, so a parent's losing declaration never reaches its children.
    private static void ResolveWhiteSpace(HtmlComputedStyle computed, HtmlRenderBoxStyle? parent,
        out string collapse, out string wrapMode, out string wrapStyle) {
        string whiteSpace = computed.GetValue("white-space").Trim().ToLowerInvariant();
        string? shorthandCollapse = null, shorthandMode = null;
        string parentMode = parent == null ? "wrap" : parent.PreventTextWrapping ? "nowrap" : "wrap";
        if (IsExplicitInheritance(computed, "white-space", whiteSpace)) {
            // An explicit inherit sets every longhand it covers to the parent's resolved value.
            shorthandCollapse = parent?.WhiteSpaceCollapse ?? "collapse";
            shorthandMode = parentMode;
        } else if (whiteSpace.Length > 0 && HtmlComputedStyleEngine.TryExpandWhiteSpace(whiteSpace, out string expandedCollapse, out string expandedMode)) {
            shorthandCollapse = expandedCollapse;
            shorthandMode = expandedMode;
        }
        string textWrap = computed.GetValue("text-wrap").Trim().ToLowerInvariant();
        string? textWrapMode = null, textWrapStyle = null;
        if (IsExplicitInheritance(computed, "text-wrap", textWrap)) {
            textWrapMode = parentMode;
            textWrapStyle = parent?.TextWrapStyle ?? "auto";
        } else if (textWrap.Length > 0 && HtmlComputedStyleEngine.TryExpandTextWrap(textWrap, out string expandedWrapMode, out string expandedWrapStyle)) {
            textWrapMode = expandedWrapMode;
            textWrapStyle = expandedWrapStyle;
        }
        collapse = PickCascadeWinner(computed, parent?.WhiteSpaceCollapse, "collapse",
            ("white-space", shorthandCollapse), ("white-space-collapse", computed.GetValue("white-space-collapse")));
        wrapMode = PickCascadeWinner(computed, parent == null ? null : parent.PreventTextWrapping ? "nowrap" : "wrap", "wrap",
            ("white-space", shorthandMode), ("text-wrap", textWrapMode), ("text-wrap-mode", computed.GetValue("text-wrap-mode")));
        wrapStyle = PickCascadeWinner(computed, parent?.TextWrapStyle, "auto",
            ("text-wrap", textWrapStyle), ("text-wrap-style", computed.GetValue("text-wrap-style")));
    }

    private static bool IsExplicitInheritance(HtmlComputedStyle computed, string property, string value) =>
        value is "inherit" or "unset"
        || computed.IsInheritedValue(property) && !computed.IsImplicitlyInheritedValue(property);

    private static bool IsBlockFlowContainer(string display) =>
        display is "block" or "flow-root" or "list-item" or "inline-block" or "table-cell" or "table-caption";

    private static string PickCascadeWinner(HtmlComputedStyle computed, string? parentValue, string fallback,
        params ReadOnlySpan<(string Property, string? Value)> candidates) {
        string? winner = null;
        bool winnerInherited = false;
        HtmlCssCascadePriority? winnerPriority = null;
        foreach ((string property, string? value) in candidates) {
            string normalized = value?.Trim().ToLowerInvariant() ?? string.Empty;
            // initial resets every longhand the declaration sets to its initial value.
            if (normalized.Length == 0 && computed.IsResetValue(property)) normalized = fallback;
            if (normalized.Length == 0) continue;
            if (normalized is "inherit" or "unset") normalized = parentValue ?? fallback;
            bool inherited = computed.IsImplicitlyInheritedValue(property);
            // With a parent, an inherited value is the parent's resolved part rather than its raw
            // declaration, which may have lost to a competing shorthand or longhand there.
            if (parentValue != null && computed.IsInheritedValue(property)) {
                if (inherited) continue;
                normalized = parentValue;
            }
            // A value of this element beats an inherited one; then cascade priority; then the longhand.
            HtmlCssCascadePriority? priority = computed.TryGetCascadePriority(property, out HtmlCssCascadePriority found)
                ? found : null;
            bool wins = winner == null
                || inherited != winnerInherited ? !inherited || winner == null
                : priority.HasValue && winnerPriority.HasValue ? priority.Value.OutranksOrEqualsAsDeclaration(winnerPriority.Value)
                : true;
            if (!wins) continue;
            winner = normalized;
            winnerInherited = inherited;
            winnerPriority = priority;
        }
        return winner ?? parentValue ?? fallback;
    }

    private void ApplyDefaultMargins(string tag, double fontSize, HtmlRenderBoxStyle style) {
        if (tag == "body" && (_options.UserAgentStyles == HtmlRenderUserAgentStyleMode.Browser || _options.UsesBrowserBodyMargin)) {
            style.MarginTop = 8D;
            style.MarginRight = 8D;
            style.MarginBottom = 8D;
            style.MarginLeft = 8D;
        }
        if (tag == "p") {
            // Paragraphs take the browser default of one em above and below; adjacent margins collapse, so
            // HTML written for browsers keeps its spacing, such as the gap after an inline badge.
            style.MarginTop = fontSize;
            style.MarginBottom = fontSize;
        } else if (tag == "pre" || tag == "blockquote" || tag == "figure" || tag == "ul" || tag == "ol"
            || tag == "table" && _options.UserAgentStyles == HtmlRenderUserAgentStyleMode.Document && !_options.UsesBrowserBlockSpacing) {
            style.MarginBottom = fontSize;
        } else if (tag.Length == 2 && tag[0] == 'h' && tag[1] >= '1' && tag[1] <= '6') {
            style.MarginTop = fontSize * 0.67D;
            style.MarginBottom = fontSize * 0.67D;
        } else if (tag == "li" && style.Display == "list-item" && style.ListStyleType != "none") {
            // The gap separates bulleted or numbered entries. A list used as plain layout keeps its items together.
            style.MarginBottom = fontSize * 0.25D;
        } else if (tag == "hr") {
            style.MarginTop = fontSize * 0.5D;
            style.MarginBottom = fontSize * 0.5D;
        } else if (tag == "dd") {
            // Without its indent a description reads as another term.
            if (string.Equals(style.Direction, "rtl", StringComparison.OrdinalIgnoreCase)) style.MarginRight = fontSize * 2.5D;
            else style.MarginLeft = fontSize * 2.5D;
        }

        if (tag == "blockquote") {
            style.MarginLeft = fontSize * 2D;
            style.MarginRight = fontSize * 2D;
        }
        if (tag == "ul" || tag == "ol") {
            if (string.Equals(style.Direction, "rtl", StringComparison.OrdinalIgnoreCase)) {
                style.PaddingRight = fontSize * 2.5D;
            } else {
                style.PaddingLeft = fontSize * 2.5D;
            }
        }
        if (tag != "body" && style.WritingMode != "horizontal-tb") TurnDefaultSpacing(style);
    }

    /// <summary>The default spacing separates blocks and indents lines, which are other sides in vertical text.</summary>
    private static void TurnDefaultSpacing(HtmlRenderBoxStyle style) {
        double before = style.MarginTop, after = style.MarginBottom, left = style.MarginLeft, right = style.MarginRight;
        bool rightToLeft = style.WritingMode is "vertical-rl" or "sideways-rl", upwards = style.WritingMode == "sideways-lr";
        style.MarginRight = rightToLeft ? before : after;
        style.MarginLeft = rightToLeft ? after : before;
        style.MarginTop = upwards ? right : left;
        style.MarginBottom = upwards ? left : right;
        left = style.PaddingLeft;
        right = style.PaddingRight;
        style.PaddingLeft = style.PaddingRight = 0D;
        style.PaddingTop = upwards ? right : left;
        style.PaddingBottom = upwards ? left : right;
    }

    /// <summary>Spacing of headings, lists, quotes and figures in the HTML Standard's default style sheet.</summary>
    private static void ApplyBrowserBlockSpacing(IElement element, string tag, double fontSize, HtmlRenderBoxStyle style) {
        const double Indent = 40D;
        double? block = tag switch {
            "h1" => 0.67D,
            "h2" => 0.83D,
            "h3" => 1D,
            "h4" => 1.33D,
            "h5" => 1.67D,
            "h6" => 2.33D,
            "ul" or "ol" or "dl" => IsInsideList(element) ? 0D : 1D,
            "blockquote" or "figure" => 1D,
            "dd" or "li" => 0D,
            _ => null
        };
        if (!block.HasValue) return;

        ResolveLogicalSides(style.WritingMode, style.Direction, out string inlineStart, out string inlineEnd,
            out string blockStart, out string blockEnd);
        double quoted = tag is "blockquote" or "figure" ? Indent : 0D;
        SetMargin(blockStart, fontSize * block.Value);
        SetMargin(blockEnd, fontSize * block.Value);
        SetMargin(inlineStart, tag == "dd" ? Indent : quoted);
        SetMargin(inlineEnd, quoted);
        if (tag is "ul" or "ol") {
            style.PaddingTop = inlineStart == "top" ? Indent : 0D;
            style.PaddingRight = inlineStart == "right" ? Indent : 0D;
            style.PaddingBottom = inlineStart == "bottom" ? Indent : 0D;
            style.PaddingLeft = inlineStart == "left" ? Indent : 0D;
        }

        void SetMargin(string side, double value) {
            if (side == "top") style.MarginTop = value;
            else if (side == "right") style.MarginRight = value;
            else if (side == "bottom") style.MarginBottom = value;
            else style.MarginLeft = value;
        }
    }

    private void ApplyBoxValues(HtmlComputedStyle computed, double reference, double fontSize, HtmlRenderBoxStyle style) {
        ApplyAutoMargins(computed, style);
        style.MarginTop = ResetUserAgentSpace(computed, "margin-top", style.MarginTop);
        style.MarginRight = ResetUserAgentSpace(computed, "margin-right", style.MarginRight);
        style.MarginBottom = ResetUserAgentSpace(computed, "margin-bottom", style.MarginBottom);
        style.MarginLeft = ResetUserAgentSpace(computed, "margin-left", style.MarginLeft);
        style.MarginTop = ApplyMarginLength(computed.GetValue("margin-top"), reference, fontSize, style.MarginTop);
        style.MarginRight = ApplyMarginLength(computed.GetValue("margin-right"), reference, fontSize, style.MarginRight);
        style.MarginBottom = ApplyMarginLength(computed.GetValue("margin-bottom"), reference, fontSize, style.MarginBottom);
        style.MarginLeft = ApplyMarginLength(computed.GetValue("margin-left"), reference, fontSize, style.MarginLeft);

        style.PaddingTop = ResetUserAgentSpace(computed, "padding-top", style.PaddingTop);
        style.PaddingRight = ResetUserAgentSpace(computed, "padding-right", style.PaddingRight);
        style.PaddingBottom = ResetUserAgentSpace(computed, "padding-bottom", style.PaddingBottom);
        style.PaddingLeft = ResetUserAgentSpace(computed, "padding-left", style.PaddingLeft);
        style.PaddingTop = ApplyLength(computed.GetValue("padding-top"), reference, fontSize, style.PaddingTop);
        style.PaddingRight = ApplyLength(computed.GetValue("padding-right"), reference, fontSize, style.PaddingRight);
        style.PaddingBottom = ApplyLength(computed.GetValue("padding-bottom"), reference, fontSize, style.PaddingBottom);
        style.PaddingLeft = ApplyLength(computed.GetValue("padding-left"), reference, fontSize, style.PaddingLeft);

        ApplyBorderAndOutlinePaint(computed, reference, fontSize, style);
    }

    private static double ResetUserAgentSpace(HtmlComputedStyle computed, string property, double current) =>
        computed.IsResetValue(property) && !computed.IsOriginRevertedValue(property) ? 0D : current;

    private static void ApplyAutoMargins(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        style.MarginTopAuto = false;
        style.MarginRightAuto = false;
        style.MarginBottomAuto = false;
        style.MarginLeftAuto = false;
        style.MarginTopAuto = OverrideAutoMargin(computed.GetValue("margin-top"), style.MarginTopAuto);
        style.MarginRightAuto = OverrideAutoMargin(computed.GetValue("margin-right"), style.MarginRightAuto);
        style.MarginBottomAuto = OverrideAutoMargin(computed.GetValue("margin-bottom"), style.MarginBottomAuto);
        style.MarginLeftAuto = OverrideAutoMargin(computed.GetValue("margin-left"), style.MarginLeftAuto);
        // An automatic margin also replaces the default margin of the element.
        if (style.MarginTopAuto) style.MarginTop = 0D;
        if (style.MarginRightAuto) style.MarginRight = 0D;
        if (style.MarginBottomAuto) style.MarginBottom = 0D;
        if (style.MarginLeftAuto) style.MarginLeft = 0D;
    }

    private static bool OverrideAutoMargin(string value, bool current) =>
        string.IsNullOrWhiteSpace(value) ? current : string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase);

    private void ApplyDimensions(
        IElement element,
        HtmlComputedStyle computed,
        double reference,
        double fontSize,
        HtmlRenderBoxStyle? parent,
        HtmlRenderBoxStyle style,
        bool includeAttributes) {
        string cssWidth = ResolveTableInternalDimension(ResolveStretchSize(computed.GetValue("width"), style, vertical: false), style);
        IElement dimensionSource = includeAttributes ? ResolveDimensionAttributeSource(element) : element;
        string? attributeWidth = includeAttributes ? dimensionSource.GetAttribute("width") : null;
        // A table or a cell with the attribute width="0" has an automatic width.
        if (attributeWidth != null && (dimensionSource.LocalName is "table" or "td" or "th")
            && HtmlLegacyAttributes.IsZero(attributeWidth)) attributeWidth = null;
        style.ExplicitWidth = ReadLength(cssWidth, attributeWidth, reference, fontSize);
        style.ExplicitWidthUsesPercentage = (cssWidth?.IndexOf('%') ?? -1) >= 0
            || (attributeWidth?.IndexOf('%') ?? -1) >= 0;
        double? parentContentHeight = ResolveDefiniteContentHeight(parent);
        string cssHeight = ResolveTableInternalDimension(ResolveStretchSize(computed.GetValue("height"), style, vertical: true), style);
        string? attributeHeight = includeAttributes ? dimensionSource.GetAttribute("height") : null;
        style.ExplicitHeight = ReadVerticalLength(cssHeight, attributeHeight, parentContentHeight, fontSize);
        CaptureTablePercentageHeight(cssHeight, attributeHeight, style);
        string cssMinWidth = ResolveStretchSize(computed.GetValue("min-width"), style, vertical: false);
        style.MinWidth = ReadLength(cssMinWidth, null, reference, fontSize);
        style.MinWidthWithIndefiniteReference = cssMinWidth.IndexOf('%') >= 0
            ? ReadLength(cssMinWidth, null, 0D, fontSize)
            : null;
        string cssMaxWidth = ResolveStretchSize(computed.GetValue("max-width"), style, vertical: false);
        style.MaxWidth = ReadLength(cssMaxWidth, null, reference, fontSize);
        style.MaxWidthUsesPercentage = cssMaxWidth.IndexOf('%') >= 0;
        style.MinHeight = ReadVerticalLength(ResolveStretchSize(computed.GetValue("min-height"), style, vertical: true), null, parentContentHeight, fontSize);
        style.MaxHeight = ReadVerticalLength(ResolveStretchSize(computed.GetValue("max-height"), style, vertical: true), null, parentContentHeight, fontSize);
    }

    private void ApplyPaint(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style, bool pseudoElement) {
        string backgroundShorthand = computed.GetValue("background");
        if (TryResolveBackgroundColor(computed, style.Color, out OfficeColor? backgroundColor)) {
            style.BackgroundColor = backgroundColor ?? style.BackgroundColor;
        } else if (computed.GetValue("background-color").Length > 0) {
            ReportUnsupportedColor(element, pseudoElement, "background-color", computed.GetValue("background-color"));
        }
        ApplyBackgroundLayers(computed, style, backgroundShorthand);
        ApplyBorderImage(computed, style);
        ApplyOpacity(computed.GetValue("opacity"), style);
        style.Transform = NormalizeCssValue(computed.GetValue("transform"), "none");
        if (HtmlCssTransformParser.TryParseIndividualScale(computed.GetValue("scale"), out string scale)
            && scale.Length > 0) {
            style.IndividualScale = scale;
            style.Transform = style.Transform == "none" ? scale : scale + " " + style.Transform;
        }
        // CSS applies translate, then rotate, then scale, before the transform list.
        if (HtmlCssTransformParser.TryParseIndividualRotate(computed.GetValue("rotate"), out string rotate) && rotate.Length > 0)
            style.Transform = style.Transform == "none" ? rotate : rotate + " " + style.Transform;
        if (HtmlCssTransformParser.TryParseIndividualTranslate(computed.GetValue("translate"), out string translate) && translate.Length > 0)
            style.Transform = style.Transform == "none" ? translate : translate + " " + style.Transform;
        ApplyBoxEffects(computed, style);
        style.TransformOrigin = NormalizeCssValue(computed.GetValue("transform-origin"), "50% 50%");
        style.ClipPath = NormalizeCssValue(computed.GetValue("clip-path"), "none");
        style.BoxDecorationBreak = NormalizeCssValue(computed.GetValue("box-decoration-break"), "slice");
        string boxShadow = NormalizeCssValue(computed.GetValue("box-shadow"), "none");
        if (!HtmlCssBoxShadowParser.TryParse(boxShadow, style.Font.Size, _rootFontSize, _viewportWidth, _viewportHeight, _activeContainerWidth, _activeContainerHeight, style.Color, out IReadOnlyList<HtmlCssBoxShadow> shadows, style.CharacterAdvance, _activeUprightVerticalText)) {
            style.UnsupportedBoxShadow = boxShadow;
        } else {
            style.BoxShadowLayerCount = shadows.Count;
            style.BoxShadows = shadows.Count == 0 ? Array.Empty<HtmlCssBoxShadow>()
                : shadows.Take(_options.MaxBoxShadowLayers).ToArray();
        }
        string textShadow = NormalizeCssValue(computed.GetValue("text-shadow"), "none");
        if (!HtmlCssTextShadowParser.TryParse(textShadow, style.Font.Size, _rootFontSize, _viewportWidth, _viewportHeight, _activeContainerWidth, _activeContainerHeight, style.Color, _options.MaxTextShadowLayers, out IReadOnlyList<HtmlCssTextShadow> textShadows, out int textShadowLayerCount, style.CharacterAdvance)) {
            style.UnsupportedTextShadow = textShadow.Length <= 256 ? textShadow : textShadow.Substring(0, 256);
        } else {
            style.TextShadowLayerCount = textShadowLayerCount;
            style.TextShadows = textShadows;
        }
    }

    private static void ApplyOpacity(string value, HtmlRenderBoxStyle style) {
        if (string.IsNullOrWhiteSpace(value)) return;
        style.OpacityWasSpecified = true;
        string normalized = value.Trim().ToLowerInvariant();
        bool percentage = normalized.EndsWith("%", StringComparison.Ordinal);
        string numberText = percentage ? normalized.Substring(0, normalized.Length - 1) : normalized;
        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(numberText, NumberStyles.Float, CultureInfo.InvariantCulture, out double opacity)
            || double.IsNaN(opacity) || double.IsInfinity(opacity)) {
            style.UnsupportedOpacity = normalized;
            return;
        }
        if (percentage) opacity /= 100D;
        style.Opacity = Math.Max(0D, Math.Min(1D, opacity));
    }

    private void ApplyBackgroundLayers(HtmlComputedStyle computed, HtmlRenderBoxStyle style, string backgroundShorthand) {
        string backgroundImage = computed.GetValue("background-image");
        string sourceValue = backgroundImage.Length > 0 ? backgroundImage : backgroundShorthand;
        IReadOnlyList<string> sourceLayers = HtmlRenderCssValues.SplitTopLevelCommas(sourceValue);
        IReadOnlyList<string> positionLayers = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("background-position"));
        IReadOnlyList<string> repeatLayers = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("background-repeat"));
        IReadOnlyList<string> sizeLayers = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("background-size"));
        IReadOnlyList<string> originLayers = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("background-origin"));
        IReadOnlyList<string> clipLayers = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("background-clip"));
        IReadOnlyList<string> attachmentLayers = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("background-attachment"));
        (string shorthandOrigin, string shorthandClip) = ExtractBackgroundBoxes(backgroundShorthand);
        style.BackgroundColorClip = ResolveSolidBackgroundClip(computed, backgroundShorthand, sourceLayers.Count, out _);
        var layers = new List<HtmlRenderBackgroundLayer>();
        int declaredLayerCount = 0;
        bool hasDeclaredBackgroundImage = false;
        int unsupportedLayerCount = 0;
        int gradientStopLimitExceededCount = 0;
        var textClipLayers = new List<string>();
        for (int index = 0; index < sourceLayers.Count; index++) {
            string sourceLayer = sourceLayers[index];
            IReadOnlyList<string> urls = HtmlResourcePipeline.ExtractCssUrls(sourceLayer);
            bool isNone = string.Equals(sourceLayer.Trim(), "none", StringComparison.OrdinalIgnoreCase);
            bool hasGradientFunction = urls.Count == 0
                && sourceLayer.IndexOf("gradient(", StringComparison.OrdinalIgnoreCase) >= 0;
            if (urls.Count == 0 && !hasGradientFunction && !isNone) continue;

            declaredLayerCount++;
            if (!isNone) hasDeclaredBackgroundImage = true;
            if (declaredLayerCount > _options.MaxBackgroundImageLayers) continue;
            if (isNone) continue;
            string position = GetLayerValue(positionLayers, index, ExtractBackgroundPosition(sourceLayer), "0% 0%");
            string repeat = GetLayerValue(repeatLayers, index, ExtractBackgroundRepeat(sourceLayer), "repeat");
            string size = GetLayerValue(sizeLayers, index, ExtractBackgroundSize(sourceLayer), "auto");
            string origin = GetLayerValue(originLayers, index, shorthandOrigin, "padding-box");
            string clip = GetLayerValue(clipLayers, index, shorthandClip, "border-box");
            string attachment = GetLayerValue(attachmentLayers, index, ExtractBackgroundAttachment(sourceLayer), "scroll");
            if (string.Equals(clip.Trim(), "text", StringComparison.OrdinalIgnoreCase)) {
                textClipLayers.Add(sourceLayer);
                continue;
            }
            if (urls.Count == 0) {
                if (HtmlCssLinearGradientParser.TryParse(sourceLayer, _options.MaxGradientStops, out HtmlCssLinearGradientDefinition? linearGradient, out bool linearStopLimitExceeded)
                    && linearGradient != null) {
                    layers.Add(new HtmlRenderBackgroundLayer(linearGradient, position, repeat, size, origin, clip, attachment) { AuthoredIndex = index });
                    continue;
                }

                if (HtmlCssRadialGradientParser.TryParse(sourceLayer, _options.MaxGradientStops, out HtmlCssRadialGradientDefinition? radialGradient, out bool radialStopLimitExceeded)
                    && radialGradient != null) {
                    layers.Add(new HtmlRenderBackgroundLayer(radialGradient, position, repeat, size, origin, clip, attachment) { AuthoredIndex = index });
                    continue;
                }

                if (HtmlCssConicGradientParser.TryParse(sourceLayer, _options.MaxGradientStops, out HtmlCssConicGradientDefinition? conicGradient, out bool conicStopLimitExceeded)
                    && conicGradient != null) {
                    layers.Add(new HtmlRenderBackgroundLayer(conicGradient, position, repeat, size, origin, clip, attachment) { AuthoredIndex = index });
                    continue;
                }

                if (linearStopLimitExceeded || radialStopLimitExceeded || conicStopLimitExceeded) {
                    gradientStopLimitExceededCount++;
                } else {
                    unsupportedLayerCount++;
                }

                continue;
            }

            layers.Add(new HtmlRenderBackgroundLayer(urls[0], position, repeat, size, origin, clip, attachment) { AuthoredIndex = index });
        }

        style.BackgroundImageLayerCount = declaredLayerCount;
        style.HasDeclaredBackgroundImage = hasDeclaredBackgroundImage;
        style.UnsupportedBackgroundImageLayerCount = unsupportedLayerCount;
        style.GradientStopLimitExceededCount = gradientStopLimitExceededCount;
        style.BackgroundImageLayers = layers.Count == 0 ? Array.Empty<HtmlRenderBackgroundLayer>() : layers.AsReadOnly();
        ApplyBackgroundClipText(computed, style, textClipLayers);
    }

    // Text cannot yet clip a paint server, so it takes the gradient's mean color rather than
    // leaving a filled bar over transparent text.
    private void ApplyBackgroundClipText(HtmlComputedStyle computed, HtmlRenderBoxStyle style, IReadOnlyList<string> layers) {
        bool clipsSolidColor = layers.Count == 0 && style.BackgroundColor.HasValue
            && computed.GetValue("background-clip").IndexOf("text", StringComparison.OrdinalIgnoreCase) >= 0;
        if (layers.Count == 0 && !clipsSolidColor) return;
        OfficeColor? fill = clipsSolidColor ? style.BackgroundColor : TryCreateGradientLayer(layers[0])?.MeanGradientColor;
        if (clipsSolidColor) style.BackgroundColor = null;
        string textFill = computed.GetValue("-webkit-text-fill-color").Trim();
        if (fill.HasValue && (style.Color.A == 0 || string.Equals(textFill, "transparent", StringComparison.OrdinalIgnoreCase))) {
            if (style.Color.A == 0) style.Color = fill.Value;
            style.TextPaint = new HtmlRenderTextPaint { Fill = fill.Value };
        }
        _diagnostics.Add("OfficeIMO.Html", HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
            "background-clip:text is approximated: text takes the gradient's mean color, and other backgrounds are omitted.",
            OfficeDiagnosticSeverity.Warning, "background-clip", "background-clip=" + computed.GetValue("background-clip"), OfficeConversionLossKind.Approximation);
    }

    // Gradient sources paint across the whole border area. Slicing and url() sources are not implemented.
    private void ApplyBorderImage(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        string source = computed.GetValue("border-image-source");
        if (source.Length == 0) source = computed.GetValue("border-image");
        string trimmed = source.Trim();
        if (trimmed.Length == 0 || trimmed.Equals("none", StringComparison.OrdinalIgnoreCase)
            || trimmed.Equals("initial", StringComparison.OrdinalIgnoreCase)) return;
        int start = trimmed.IndexOf("gradient(", StringComparison.OrdinalIgnoreCase);
        if (start >= 0) {
            while (start > 0 && (char.IsLetter(trimmed[start - 1]) || trimmed[start - 1] == '-')) start--;
            int depth = 0;
            for (int index = start; index < trimmed.Length; index++) {
                if (trimmed[index] == '(') depth++;
                if (trimmed[index] == ')' && --depth == 0) {
                    style.BorderImageLayer = TryCreateGradientLayer(trimmed.Substring(start, index - start + 1));
                    break;
                }
            }
        }
        if (style.BorderImageLayer == null) {
            _diagnostics.Add("OfficeIMO.Html", HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
                "A border-image source is not supported; the ordinary border was painted instead.",
                OfficeDiagnosticSeverity.Warning, "border-image", "border-image=" + source, OfficeConversionLossKind.Omission);
        }
    }

    private static readonly string[] UnimplementedProperties = {
        "shape-outside"
    };

    private void ReportUnimplementedProperties(IElement element, HtmlComputedStyle computed) {
        foreach (string property in UnimplementedProperties) {
            string value = computed.GetValue(property).Trim();
            if (value.Length > 0 && !value.Equals("none", StringComparison.OrdinalIgnoreCase))
                ReportUnsupportedDeclaration(element, computed, property, value, "is not implemented and had no effect.");
        }
        if (computed.IgnoredDeclarations == null) return;
        foreach (KeyValuePair<string, string> declaration in computed.IgnoredDeclarations) {
            ReportUnsupportedDeclaration(element, computed, declaration.Key, declaration.Value,
                HtmlComputedStyleEngine.IsSupportedProperty(declaration.Key)
                    ? "has a value that is not supported. The declaration had no effect."
                    : "is not implemented and had no effect.");
        }
    }

    private const int MaximumReportedProperties = 128;

    /// <summary>Reports a declaration that is not drawn, once for each property.</summary>
    private void ReportUnsupportedDeclaration(IElement element, HtmlComputedStyle computed, string property, string value, string reason) {
        if (_reportedUnimplementedProperties.Count >= MaximumReportedProperties
            || computed.GetValue("display").Trim().Equals("none", StringComparison.OrdinalIgnoreCase)
            || !_reportedUnimplementedProperties.Add(property)) return;
        _diagnostics.Add("OfficeIMO.Html", HtmlRenderDiagnosticCodes.CssPropertyUnsupported, "The CSS property " + property + " " + reason,
            OfficeDiagnosticSeverity.Warning, DescribeSource(element), property + "=" + value, OfficeConversionLossKind.Omission);
    }

    private readonly HashSet<string> _reportedUnimplementedProperties = new(StringComparer.Ordinal);

    private HtmlRenderBackgroundLayer? TryCreateGradientLayer(string value) =>
        TryCreateImageLayer(value, "0% 0%", "no-repeat", "100% 100%", "border-box", "border-box");

    private static string GetLayerValue(IReadOnlyList<string> values, int index, string shorthandValue, string fallback) {
        if (values.Count > 0) {
            string value = values[index % values.Count].Trim();
            if (value.Length > 0) return value;
        }

        return shorthandValue.Length > 0 ? shorthandValue : fallback;
    }

    private static string ExtractBackgroundRepeat(string shorthand) {
        var values = new List<string>();
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(shorthand)) {
            string value = token.Trim().ToLowerInvariant();
            if (value == "repeat-x" || value == "repeat-y") {
                return value;
            }

            if (value == "repeat" || value == "no-repeat" || value == "space" || value == "round") {
                values.Add(value);
                if (values.Count == 2) break;
            }
        }

        return string.Join(" ", values);
    }

    private static string ExtractBackgroundAttachment(string shorthand) {
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(shorthand)) {
            string value = token.Trim().TrimEnd(',').ToLowerInvariant();
            if (value == "scroll" || value == "fixed" || value == "local") return value;
        }
        return string.Empty;
    }

    private static (string Origin, string Clip) ExtractBackgroundBoxes(string shorthand) {
        var boxes = new List<string>(2);
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(shorthand)) {
            string value = token.Trim().TrimEnd(',').ToLowerInvariant();
            if (value == "border-box" || value == "padding-box" || value == "content-box") {
                boxes.Add(value);
                if (boxes.Count == 2) break;
            }
        }

        if (boxes.Count == 0) return ("padding-box", "border-box");
        return boxes.Count == 1 ? (boxes[0], boxes[0]) : (boxes[0], boxes[1]);
    }

    private static string ExtractBackgroundSize(string shorthand) {
        int slash = FindTopLevelCharacter(shorthand, '/');
        if (slash < 0 || slash + 1 >= shorthand.Length) {
            return string.Empty;
        }

        var values = new List<string>();
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(shorthand.Substring(slash + 1))) {
            string value = token.Trim().TrimEnd(',');
            if (value == "cover" || value == "contain" || value == "auto" || LooksLikeBackgroundLength(value)) {
                values.Add(value);
                if (values.Count == 2) break;
            } else if (values.Count > 0) {
                break;
            }
        }

        return string.Join(" ", values);
    }

    private static string ExtractBackgroundPosition(string shorthand) {
        string beforeSize = shorthand;
        int slash = FindTopLevelCharacter(beforeSize, '/');
        if (slash >= 0) beforeSize = beforeSize.Substring(0, slash);
        var values = new List<string>();
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(beforeSize)) {
            string value = token.Trim().TrimEnd(',').ToLowerInvariant();
            if (value == "left" || value == "right" || value == "top" || value == "bottom" || value == "center" || LooksLikeBackgroundLength(value)) {
                values.Add(value);
                if (values.Count == 2) break;
            }
        }

        return string.Join(" ", values);
    }

    private static bool LooksLikeBackgroundLength(string value) =>
        value.EndsWith("%", StringComparison.Ordinal)
        || value.EndsWith("px", StringComparison.OrdinalIgnoreCase)
        || value.EndsWith("pt", StringComparison.OrdinalIgnoreCase)
        || value.EndsWith("in", StringComparison.OrdinalIgnoreCase)
        || value.EndsWith("cm", StringComparison.OrdinalIgnoreCase)
        || value.EndsWith("mm", StringComparison.OrdinalIgnoreCase)
        || value == "0";

    private static int FindTopLevelCharacter(string value, char target) {
        int depth = 0;
        char quote = '\0';
        for (int index = 0; index < value.Length; index++) {
            char current = value[index];
            if (quote != '\0') {
                if (current == quote && (index == 0 || value[index - 1] != '\\')) quote = '\0';
                continue;
            }

            if (current == '\'' || current == '"') {
                quote = current;
            } else if (current == '(') {
                depth++;
            } else if (current == ')' && depth > 0) {
                depth--;
            } else if (current == target && depth == 0) {
                return index;
            }
        }

        return -1;
    }

    private static void ApplyBreaks(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        string before = FirstNonEmpty(computed.GetValue("break-before"), computed.GetValue("page-break-before"));
        string after = FirstNonEmpty(computed.GetValue("break-after"), computed.GetValue("page-break-after"));
        string inside = FirstNonEmpty(computed.GetValue("break-inside"), computed.GetValue("page-break-inside"));
        style.BreakBefore = ResolvePageBreakTarget(before);
        style.BreakAfter = ResolvePageBreakTarget(after);
        style.AvoidBreakBefore = IsAvoidPageBreak(before);
        style.AvoidBreakAfter = IsAvoidPageBreak(after);
        style.AvoidBreakBeforeScope = ResolveAvoidBreakScope(before);
        style.AvoidBreakAfterScope = ResolveAvoidBreakScope(after);
        style.AvoidBreakInsideScope = ResolveAvoidBreakScope(inside);
        if (before is "column" or "avoid-column") style.UnsupportedColumnBreaks = "break-before=" + before;
        if (after is "column" or "avoid-column") style.UnsupportedColumnBreaks += ";break-after=" + after;
        if (string.Equals(inside, "avoid-column", StringComparison.OrdinalIgnoreCase))
            style.UnsupportedColumnBreaks += ";break-inside=avoid-column";
        style.AvoidBreakInside = string.Equals(inside, "avoid", StringComparison.OrdinalIgnoreCase)
            || string.Equals(inside, "avoid-page", StringComparison.OrdinalIgnoreCase);
        style.Orphans = ReadPositiveInteger(computed.GetValue("orphans"), style.Orphans);
        style.Widows = ReadPositiveInteger(computed.GetValue("widows"), style.Widows);
        style.PageName = ResolvePageName(computed.GetValue("page"));
    }

    private static bool IsAvoidPageBreak(string value) =>
        string.Equals(value, "avoid", StringComparison.OrdinalIgnoreCase)
        || string.Equals(value, "avoid-page", StringComparison.OrdinalIgnoreCase);

    /// <summary>Keeps page-specific and column-specific avoid values distinct during layout.</summary>
    private static HtmlFragmentationScope ResolveAvoidBreakScope(string value) => value.Trim().ToLowerInvariant() switch {
        "avoid" => HtmlFragmentationScope.All,
        "avoid-page" => HtmlFragmentationScope.Page,
        "avoid-column" => HtmlFragmentationScope.Column,
        _ => HtmlFragmentationScope.None
    };

    private static void ApplyPositioning(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        string position = computed.GetValue("position");
        style.Position = HtmlCssRunningElementParser.TryParsePosition(position, out _)
            ? position.Trim()
            : NormalizeCssValue(position, "static");
        style.Top = NormalizeCssValue(computed.GetValue("top"), "auto");
        style.Right = NormalizeCssValue(computed.GetValue("right"), "auto");
        style.Bottom = NormalizeCssValue(computed.GetValue("bottom"), "auto");
        style.Left = NormalizeCssValue(computed.GetValue("left"), "auto");
        style.ZIndex = NormalizeCssValue(computed.GetValue("z-index"), "auto");
    }

    private void ApplyFlex(HtmlComputedStyle computed, double reference, double fontSize, HtmlRenderBoxStyle style) {
        style.FlexDirection = NormalizeCssValue(computed.GetValue("flex-direction"), "row");
        style.FlexWrap = NormalizeCssValue(computed.GetValue("flex-wrap"), "nowrap");
        ApplyFlexFlow(computed.GetValue("flex-flow"), style);
        style.JustifyContent = NormalizeCssValue(computed.GetValue("justify-content"), "normal");
        style.AlignItems = NormalizeCssValue(computed.GetValue("align-items"), "normal");
        style.AlignContent = NormalizeCssValue(computed.GetValue("align-content"), "normal");
        style.AlignSelf = NormalizeCssValue(computed.GetValue("align-self"), "auto");
        ApplyFlexShorthand(computed.GetValue("flex"), style);
        if (computed.ShouldOverride("flex-grow", "flex")
            && TryNonNegativeNumber(computed.GetValue("flex-grow"), out double grow)) style.FlexGrow = grow;
        if (computed.ShouldOverride("flex-shrink", "flex")
            && TryNonNegativeNumber(computed.GetValue("flex-shrink"), out double shrink)) style.FlexShrink = shrink;
        string basis = computed.GetValue("flex-basis");
        if (computed.ShouldOverride("flex-basis", "flex") && !string.IsNullOrWhiteSpace(basis))
            style.FlexBasis = basis.Trim().ToLowerInvariant();
        if (int.TryParse(computed.GetValue("order"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int order)) style.Order = order;
        ApplyGap(computed, reference, fontSize, style);
    }

    private void ApplyColumns(HtmlComputedStyle computed, double reference, double fontSize, HtmlRenderBoxStyle style) {
        string shorthand = computed.GetValue("columns");
        if (!string.IsNullOrWhiteSpace(shorthand)) {
            style.ColumnCount = null;
            style.ColumnWidth = null;
            foreach (string token in HtmlRenderCssValues.SplitWhitespace(shorthand)) {
                string normalized = token.Trim().ToLowerInvariant();
                if (normalized == "auto") continue;
                if (int.TryParse(normalized, NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) && count > 0 && !style.ColumnCount.HasValue) {
                    style.ColumnCount = count;
                } else if (TryResolveColumnWidth(normalized, reference, fontSize, out double width) && !style.ColumnWidth.HasValue) {
                    style.ColumnWidth = width;
                } else {
                    style.UnsupportedColumns = shorthand.Trim();
                }
            }
        }

        string countValue = computed.GetValue("column-count");
        if (!string.IsNullOrWhiteSpace(countValue)) {
            string normalized = countValue.Trim().ToLowerInvariant();
            if (normalized == "auto") style.ColumnCount = null;
            else if (int.TryParse(normalized, NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) && count > 0) style.ColumnCount = count;
            else style.UnsupportedColumns = "column-count=" + normalized;
        }
        string widthValue = computed.GetValue("column-width");
        if (!string.IsNullOrWhiteSpace(widthValue)) {
            string normalized = widthValue.Trim().ToLowerInvariant();
            if (normalized == "auto") style.ColumnWidth = null;
            else if (TryResolveColumnWidth(normalized, reference, fontSize, out double width)) style.ColumnWidth = width;
            else style.UnsupportedColumns = "column-width=" + normalized;
        }

        string fill = NormalizeCssValue(computed.GetValue("column-fill"), "balance");
        if (fill == "auto" || fill == "balance") style.ColumnFill = fill;
        else style.UnsupportedColumnFill = fill;
        string span = NormalizeCssValue(computed.GetValue("column-span"), "none");
        if (span == "none" || span == "all") style.ColumnSpan = span;
        else style.UnsupportedColumnSpan = span;
        ApplyColumnRule(computed, reference, fontSize, style);
    }

    private void ApplyColumnRule(HtmlComputedStyle computed, double reference, double fontSize, HtmlRenderBoxStyle style) {
        string shorthand = computed.GetValue("column-rule");
        if (!string.IsNullOrWhiteSpace(shorthand)) {
            foreach (string token in HtmlRenderCssValues.SplitWhitespace(shorthand)) {
                if (TryResolveColumnRuleWidth(token, reference, fontSize, out double width)) {
                    style.ColumnRuleWidth = width;
                } else if (TryResolveColumnRuleStyle(token, out string ruleStyle)) {
                    style.ColumnRuleStyle = ruleStyle;
                } else if (TryResolveColumnRuleColor(token, style.Color, out OfficeColor color)) {
                    style.ColumnRuleColor = color;
                } else {
                    style.UnsupportedColumnRule = shorthand.Trim();
                }
            }
        }

        string widthValue = computed.GetValue("column-rule-width");
        if (!string.IsNullOrWhiteSpace(widthValue)) {
            if (TryResolveColumnRuleWidth(widthValue, reference, fontSize, out double width)) style.ColumnRuleWidth = width;
            else style.UnsupportedColumnRule = "column-rule-width=" + widthValue.Trim();
        }
        string styleValue = computed.GetValue("column-rule-style");
        if (!string.IsNullOrWhiteSpace(styleValue)) {
            if (TryResolveColumnRuleStyle(styleValue, out string ruleStyle)) style.ColumnRuleStyle = ruleStyle;
            else style.UnsupportedColumnRule = "column-rule-style=" + styleValue.Trim();
        }
        string colorValue = computed.GetValue("column-rule-color");
        if (!string.IsNullOrWhiteSpace(colorValue)) {
            if (TryResolveColumnRuleColor(colorValue, style.Color, out OfficeColor color)) style.ColumnRuleColor = color;
            else style.UnsupportedColumnRule = "column-rule-color=" + colorValue.Trim();
        }
    }

    private bool TryResolveColumnRuleWidth(string value, double reference, double fontSize, out double width) {
        width = 0D;
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized == "thin") {
            width = 1D;
            return true;
        }
        if (normalized == "medium") {
            width = 3D;
            return true;
        }
        if (normalized == "thick") {
            width = 5D;
            return true;
        }
        return HtmlRenderCssValues.HasExplicitLengthSyntax(normalized, allowPercentage: false, allowUnitlessZero: true)
            && TryResolveLength(normalized, reference, fontSize, _rootFontSize, out width)
            && width >= 0D;
    }

    private static bool TryResolveColumnRuleStyle(string value, out string style) {
        style = value.Trim().ToLowerInvariant();
        return style == "none" || style == "hidden" || style == "solid" || style == "dashed" || style == "dotted" || style == "double";
    }

    private static bool TryResolveColumnRuleColor(string value, OfficeColor currentColor, out OfficeColor color) {
        if (string.Equals(value.Trim(), "currentcolor", StringComparison.OrdinalIgnoreCase)) {
            color = currentColor;
            return true;
        }
        return HtmlRenderCssValues.TryColor(value, out color);
    }

    private bool TryResolveColumnWidth(string value, double reference, double fontSize, out double width) {
        width = 0D;
        return HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: false, allowUnitlessZero: false)
            && TryResolveLength(value, reference, fontSize, _rootFontSize, out width)
            && width > 0D;
    }

    private static void ApplyGrid(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        style.GridTemplateColumns = NormalizeCssValue(computed.GetValue("grid-template-columns"), "none");
        style.GridTemplateRows = NormalizeCssValue(computed.GetValue("grid-template-rows"), "none");
        style.GridTemplateAreas = NormalizeCssValue(computed.GetValue("grid-template-areas"), "none");
        style.GridAutoColumns = NormalizeCssValue(computed.GetValue("grid-auto-columns"), "auto");
        style.GridAutoRows = NormalizeCssValue(computed.GetValue("grid-auto-rows"), "auto");
        style.GridAutoFlow = NormalizeCssValue(computed.GetValue("grid-auto-flow"), "row");
        style.JustifyItems = NormalizeCssValue(computed.GetValue("justify-items"), "normal");
        style.JustifySelf = NormalizeCssValue(computed.GetValue("justify-self"), "auto");
        style.GridColumnStart = NormalizeCssValue(computed.GetValue("grid-column-start"), "auto");
        style.GridColumnEnd = NormalizeCssValue(computed.GetValue("grid-column-end"), "auto");
        style.GridRowStart = NormalizeCssValue(computed.GetValue("grid-row-start"), "auto");
        style.GridRowEnd = NormalizeCssValue(computed.GetValue("grid-row-end"), "auto");
    }

    private static void ApplyFlexFlow(string value, HtmlRenderBoxStyle style) {
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(value)) {
            string normalized = token.Trim().ToLowerInvariant();
            if (normalized == "row" || normalized == "row-reverse" || normalized == "column" || normalized == "column-reverse") style.FlexDirection = normalized;
            else if (normalized == "nowrap" || normalized == "wrap" || normalized == "wrap-reverse") style.FlexWrap = normalized;
        }
    }

    private static void ApplyFlexShorthand(string value, HtmlRenderBoxStyle style) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized.Length == 0) return;
        if (normalized == "none") {
            style.FlexGrow = 0D;
            style.FlexShrink = 0D;
            style.FlexBasis = "auto";
            return;
        }

        if (normalized == "auto") {
            style.FlexGrow = 1D;
            style.FlexShrink = 1D;
            style.FlexBasis = "auto";
            return;
        }

        if (normalized == "initial") return;
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(normalized);
        if (parts.Count == 0 || !TryNonNegativeNumber(parts[0], out double grow)) return;
        style.FlexGrow = grow;
        style.FlexBasis = "0%";
        if (parts.Count == 1) return;
        if (TryNonNegativeNumber(parts[1], out double shrink)) {
            style.FlexShrink = shrink;
            if (parts.Count > 2) style.FlexBasis = parts[2];
        } else {
            style.FlexBasis = parts[1];
        }
    }

    private void ApplyGap(HtmlComputedStyle computed, double reference, double fontSize, HtmlRenderBoxStyle style) {
        string row = computed.GetValue("row-gap");
        string column = computed.GetValue("column-gap");
        style.ColumnGapWasSpecified = !string.IsNullOrWhiteSpace(column) && !string.Equals(column.Trim(), "normal", StringComparison.OrdinalIgnoreCase);
        style.RowGapWasSpecified = !string.IsNullOrWhiteSpace(row) && !string.Equals(row.Trim(), "normal", StringComparison.OrdinalIgnoreCase);
        style.RowGap = ResolveGap(row, reference, fontSize, out bool rowUnsupported);
        style.ColumnGap = ResolveGap(column, reference, fontSize, out bool columnUnsupported);
        if (rowUnsupported) style.UnsupportedRowGap = row.Trim();
        if (columnUnsupported) style.UnsupportedColumnGap = column.Trim();
    }

    private double ResolveGap(string value, double reference, double fontSize, out bool unsupported) {
        unsupported = false;
        if (string.IsNullOrWhiteSpace(value) || string.Equals(value, "normal", StringComparison.OrdinalIgnoreCase)) return 0D;
        if (TryResolveLength(value, reference, fontSize, _rootFontSize, out double resolved) && resolved >= 0D) return resolved;
        unsupported = true;
        return 0D;
    }

    private static bool TryNonNegativeNumber(string value, out double result) =>
        OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result)
        && !double.IsNaN(result)
        && !double.IsInfinity(result)
        && result >= 0D;

    private static string NormalizeCssValue(string value, string fallback) =>
        string.IsNullOrWhiteSpace(value) ? fallback : value.Trim().ToLowerInvariant();

    private static string? ResolvePageName(string value) {
        string normalized = value.Trim();
        return normalized.Length == 0 || string.Equals(normalized, "auto", StringComparison.OrdinalIgnoreCase)
            ? null
            : normalized;
    }

    private static int ReadPositiveInteger(string value, int fallback) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed > 0
            ? parsed
            : fallback;

    private double ApplyLength(string value, double reference, double fontSize, double current) =>
        TryResolveLength(value, reference, fontSize, _rootFontSize, out double parsed) ? Math.Max(0D, parsed) : current;

    private double ApplyMarginLength(string value, double reference, double fontSize, double current) =>
        TryResolveLength(value, reference, fontSize, _rootFontSize, out double parsed) ? parsed : current;

    private double? ReadLength(string cssValue, string? attributeValue, double reference, double fontSize) {
        string value = cssValue.Length > 0 ? cssValue : NormalizeHtmlDimensionAttribute(attributeValue);
        if (!TryResolveLength(value, reference, fontSize, _rootFontSize,
                out double parsed, out bool isCalculated)) return null;
        if (parsed >= 0D) return parsed;
        return cssValue.Length > 0 && isCalculated ? 0D : null;
    }

    private double? ReadVerticalLength(
        string cssValue,
        string? attributeValue,
        double? parentContentHeight,
        double fontSize) {
        string value = cssValue.Length > 0 ? cssValue : NormalizeHtmlDimensionAttribute(attributeValue);
        if (!TryResolveLength(value, parentContentHeight ?? double.NaN, fontSize, _rootFontSize,
                out double parsed, out bool isCalculated)) return null;
        if (parsed >= 0D) return parsed;
        return cssValue.Length > 0 && isCalculated ? 0D : null;
    }

    private static string NormalizeHtmlDimensionAttribute(string? value) {
        string normalized = (value ?? string.Empty).Trim();
        if (normalized.Length == 0 || normalized.EndsWith("%", StringComparison.Ordinal)) return normalized;
        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            && !double.IsNaN(number) && !double.IsInfinity(number)
            ? normalized + "px"
            : normalized;
    }

    private static double? ResolveDefiniteContentHeight(HtmlRenderBoxStyle? style) => style?.DefiniteContentHeight;

    private static HtmlPageBreakTarget ResolvePageBreakTarget(string value) {
        if (value == "column") return HtmlPageBreakTarget.Column;
        if (value == "left" || value == "verso") return HtmlPageBreakTarget.Left;
        if (value == "right" || value == "recto") return HtmlPageBreakTarget.Right;
        if (value == "page" || value == "always") return HtmlPageBreakTarget.Page;
        return HtmlPageBreakTarget.None;
    }

    private static string FirstNonEmpty(string first, string second) => first.Length > 0 ? first.Trim().ToLowerInvariant() : second.Trim().ToLowerInvariant();

    private static string FirstNonEmpty(string first, string second, string third) =>
        FirstNonEmpty(first, FirstNonEmpty(second, third));
}
