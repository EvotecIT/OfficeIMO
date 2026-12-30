using AngleSharp.Dom;
using OfficeIMO.Drawing;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool TryLayoutMath(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        string? inheritedLink,
        bool shrinkToFit,
        out HtmlRenderFlowBlock block,
        out double baseline) {
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        HtmlMathMlSource? mathMlSource = null;
        XElement? mathLayoutRoot = null;
        try {
            mathMlSource = HtmlMathMlSource.Create(element, Math.Min(_options.MaxLayoutDepth, OfficeMathMarkup.DefaultMaxParseDepth),
                _options.MaxHtmlNodes, _cancellationToken, out mathLayoutRoot);
        } catch (Exception exception) when (exception is OfficeLimitExceededException or XmlException || exception is ArgumentException || exception is InvalidDataException) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MathMlSourceUnavailable,
                "The formula was painted, but its DOM could not be retained as bounded MathML XML.",
                OfficeDiagnosticSeverity.Warning, source, exception.GetType().Name, OfficeConversionLossKind.Approximation);
        }
        OfficeMathExpression expression;
        var tokenPaint = new Dictionary<OfficeMathExpression, string>(MathTokenIdentityComparer.Instance);
        try {
            int maximumDepth = Math.Min(_options.MaxLayoutDepth, OfficeMathMarkup.DefaultMaxParseDepth);
            expression = mathMlSource == null
                ? OfficeMathMarkup.FromMathMl(element.OuterHtml, maximumDepth)
                : OfficeMathMarkup.FromMathMl(mathLayoutRoot!, (token, parsed) => {
                    IElement? owner = token.Annotation<IElement>();
                    if (owner == null) return;
                    string painted = ResolveMathTokenPaint(owner, element, style, containingWidth);
                    if (!string.Equals(painted, parsed.Text, StringComparison.Ordinal)) tokenPaint[parsed] = painted;
                });
        } catch (Exception exception) when (exception is FormatException || exception is ArgumentException || exception is OfficeMathParseException) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.MathMlContentUnsupported,
                "MathML content used its text-content fallback because it could not be represented by the shared mathematical expression model.",
                OfficeDiagnosticSeverity.Warning,
                source,
                exception.GetType().Name,
                OfficeConversionLossKind.Approximation);
            block = null!;
            baseline = 0D;
            return false;
        }

        CheckCancellation();
        if (TryFindUnsupportedMathMlElement(element, out string unsupportedElement)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.MathMlContentUnsupported,
                "MathML presentation outside the bounded subset used a deterministic approximation.",
                OfficeDiagnosticSeverity.Warning,
                source,
                unsupportedElement,
                OfficeConversionLossKind.Approximation);
        }
        var mathOptions = new OfficeMathRenderOptions {
            Font = _fonts.TryResolveFaceForText("x", style.Font.FamilyName, out OfficeFontFace? face, style.FontDescriptor) && face != null
                ? style.Font.WithStyle(style.Font.Style & ~(style.UnsynthesizedStyles & ~face.Style)) : style.Font,
            Color = style.Color,
            Padding = 0D,
            RuleGap = Math.Max(0.75D, style.Font.Size / 16D),
            RuleThickness = Math.Max(0.75D, style.Font.Size / 16D),
            MatrixGap = Math.Max(4D, style.Font.Size * 0.5D),
            // CSS sizes are already drawing units, so no point-to-pixel conversion is applied here.
            Scale = 1D,
            MathMlPixelScale = 1D,
            DisplayStyle = !shrinkToFit,
            Fonts = _fonts,
            TokenPaintText = token => tokenPaint.TryGetValue(token, out string? painted) ? painted : null
        };
        if (bool.TryParse(element.GetAttribute("displaystyle"), out bool authoredDisplayStyle)) {
            mathOptions.DisplayStyle = authoredDisplayStyle;
        }
        OfficeMathLayoutMetrics metrics = OfficeMathRenderer.Measure(expression, mathOptions, _cancellationToken);
        OfficeDrawing drawing = OfficeMathRenderer.Render(expression, mathOptions, _cancellationToken);
        double intrinsicWidth = drawing.Width;
        // What a smash draws past its line takes no height.
        double overhang = metrics.OverhangTop + metrics.OverhangBottom;
        double intrinsicHeight = overhang > 0D ? Math.Max(1D, drawing.Height - overhang) : drawing.Height;
        // Math owns a natural drawing canvas and baseline. Preserve those raw
        // dimensions while using the shared authored-size/constraint solver.
        ReplacedContentSize contentSize = ResolveReplacedContentSize(style, intrinsicWidth, intrinsicHeight,
            hasIntrinsicSize: true, useLayoutUnits: false);
        double boxWidth = contentSize.Width + style.HorizontalInsets;
        double boxHeight = contentSize.Height + style.VerticalInsets;
        EnsureReplacedBoxSize(boxWidth, boxHeight);

        var visuals = new List<HtmlRenderVisual>();
        var mathVisuals = new List<HtmlRenderVisual>();
        double alignmentSpace = !shrinkToFit && !style.ExplicitWidth.HasValue
            ? Math.Max(0D, containingWidth - style.MarginLeft - style.MarginRight - boxWidth) : 0D;
        double alignmentOffset = style.Alignment == OfficeAlignment.Center ? alignmentSpace / 2D
            : style.Alignment == OfficeAlignment.Right ? alignmentSpace : 0D;
        double boxX = style.MarginLeft + alignmentOffset;
        AddBoxPaint(visuals, style, boxX, style.MarginTop, boxWidth, boxHeight, element);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft + alignmentOffset;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        double scaleY = contentSize.Height / intrinsicHeight;
        double paintY = contentY - metrics.OverhangTop * scaleY;
        double paintHeight = overhang > 0D ? drawing.Height * scaleY : contentSize.Height;
        // HTML-syntax MathML (no xmlns, named entities, edited DOM) is serialized from the
        // current DOM. The painted formula and the retained MathML still describe the same
        // formula, so this is informational: nothing is lost, only the lexical form differs.
        if (mathMlSource != null && !mathMlSource.IsOriginalMarkup) _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MathMlSourceNormalized,
                "The formula was rendered completely. Its retained MathML source is serialized from the current DOM because the original markup is HTML syntax or no longer matches the document.",
                OfficeDiagnosticSeverity.Information, source, "Retained MathML is namespace-aware XML equivalent to the rendered formula.", OfficeConversionLossKind.None);
        string logicalText = expression.ToPlainText();
        string alternativeText = ResolveMathAlternativeText(element, logicalText);
        string? link = inheritedLink ?? (element.ParentElement != null && string.Equals(element.ParentElement.TagName, "a", StringComparison.OrdinalIgnoreCase)
            ? ResolveSafeLink(element.ParentElement.GetAttribute("href"), element.ParentElement)
            : null);
        var drawingVisual = new HtmlRenderDrawing(
            drawing,
            contentX,
            paintY,
            contentSize.Width,
            paintHeight,
            0,
            alternativeText,
            link,
            source);
        var logicalVisual = new HtmlRenderLogicalTextGroup(
            logicalText,
            contentX,
            paintY,
            contentSize.Width,
            paintHeight,
            new[] { drawingVisual },
            0,
            source);
        mathVisuals.Add(new HtmlRenderSemanticGroup(
            HtmlRenderSemanticGroupRole.Formula, contentX, paintY, contentSize.Width, paintHeight,
            new[] { logicalVisual }, 0, source, altText: alternativeText, mathMlSource: mathMlSource,
            logicalOrder: GetSemanticSourceOrder(element)));

        HtmlResolvedBorderRadii outerRadii = ResolveBoxRadii(style, boxWidth, boxHeight, element, source);
        HtmlResolvedBorderRadii contentRadii = outerRadii.Inset(
            style.BorderLeftWidth + style.PaddingLeft,
            style.BorderTopWidth + style.PaddingTop,
            style.BorderRightWidth + style.PaddingRight,
            style.BorderBottomWidth + style.PaddingBottom,
            contentSize.Width,
            contentSize.Height);
        // What a smash draws past its line stays visible unless the element hides its overflow.
        bool showsOverhang = overhang > 0D && style.OverflowX == "visible" && style.OverflowY == "visible";
        AddBoxClipVisuals(
            visuals,
            mathVisuals,
            contentX,
            showsOverhang ? paintY : contentY,
            contentSize.Width,
            showsOverhang ? paintHeight : contentSize.Height,
            showsOverhang ? default : contentRadii,
            source + ":content-clip");
        ReportReplacedElementFallbacks(style, element);
        AddBoxOutlinePaint(visuals, style, boxX, style.MarginTop, boxWidth, boxHeight, element);
        if (!style.PaintVisible) visuals.Clear();

        baseline = style.MarginTop
            + style.BorderTopWidth
            + style.PaddingTop
            + (mathOptions.Padding + metrics.Baseline - metrics.OverhangTop) * scaleY;
        double outerHeight = style.MarginTop + boxHeight + style.MarginBottom;
        baseline = Math.Min(outerHeight, Math.Max(0D, baseline));
        double flowWidth = shrinkToFit
            ? style.MarginLeft + boxWidth + style.MarginRight
            : containingWidth;
        block = new HtmlRenderFlowBlock(
            Math.Max(0.01D, flowWidth),
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            source,
            pageName: style.PageName);
        return true;
    }

    private bool TryAddInlineMathRun(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        string? link,
        double paintOffsetX,
        double paintOffsetY,
        ICollection<HtmlInlineRun> runs) {
        if (!TryLayoutMath(element, containingWidth, style, link, shrinkToFit: true, out HtmlRenderFlowBlock atomic, out double baseline)) return false;
        runs.Add(new HtmlInlineRun(
            atomic,
            style,
            null,
            HtmlRenderStyleResolver.DescribeSource(element),
            paintOffsetX,
            paintOffsetY,
            element,
            isReplacedImage: true,
            atomicBaseline: baseline));
        return true;
    }

    private static string ResolveMathAlternativeText(IElement element, string logicalText) {
        string accessibleName = HtmlAccessibilitySemantics.GetAccessibleName(element);
        if (accessibleName.Length > 0) return accessibleName;
        string? altText = element.GetAttribute("alttext");
        return string.IsNullOrWhiteSpace(altText) ? logicalText : altText!.Trim();
    }

    private static bool TryFindUnsupportedMathMlElement(IElement math, out string localName) {
        foreach (IElement element in EnumerateMathMlPresentation(math)) {
            string candidate = element.LocalName.ToLowerInvariant();
            if (candidate == "mstyle" && TryFindIgnoredMathMlPresentationAttribute(element, out string attribute)) {
                localName = "mstyle[" + attribute + "]";
                return true;
            }
            if (candidate == "mo") {
                foreach (string spacing in new[] { "lspace", "rspace" }) {
                    string? value = element.GetAttribute(spacing);
                    if (value == null || OfficeMathOperatorSpacing.NormalizeLength(value) != null) continue;
                    localName = "mo[" + spacing + "]";
                    return true;
                }
                bool hasOverrides = OfficeMathOperatorSpacing.NormalizeForm(element.GetAttribute("form")) != null
                    || element.HasAttribute("lspace") || element.HasAttribute("rspace");
                IElement? spacingOwner = element.ParentElement;
                while (spacingOwner != null && spacingOwner.LocalName.ToLowerInvariant() is "mrow" or "mstyle" or "semantics") {
                    int children = MathMlPresentationChildren(spacingOwner).Count();
                    if (children != 1) break;
                    spacingOwner = spacingOwner.ParentElement;
                }
                string? parent = spacingOwner?.LocalName.ToLowerInvariant();
                if (hasOverrides && parent is not ("math" or "mrow" or "mstyle")
                    && !(parent is "msqrt" or "mtd" or "mphantom" or "mpadded" or "menclose"
                        && MathMlPresentationChildren(spacingOwner!).Count() > 1)) {
                    localName = "mo[operator-spacing-in-" + parent + "]";
                    return true;
                }
            }
            if (candidate == "menclose") {
                string notation = element.GetAttribute("notation")?.Trim() ?? string.Empty;
                if (!OfficeMathForms.TryReadNotation(notation, out _, out _, out _)) {
                    localName = notation.Length == 0 ? "menclose[notation=longdiv]" : "menclose[notation=" + notation + "]";
                    return true;
                }
            }
            if (candidate == "mpadded") {
                IElement content = element;
                // The parser reads a row of one child as the child.
                do {
                    IElement[] children = MathMlPresentationChildren(content).Take(2).ToArray();
                    if (children.Length != 1) break;
                    content = children[0];
                } while (content.LocalName.ToLowerInvariant() is "mrow" or "mstyle" or "semantics");
                bool hidden = string.Equals(content.LocalName, "mphantom", StringComparison.OrdinalIgnoreCase);
                OfficeMathForms.ReadPadding(element.GetAttribute, hidden, out string? padding);
                if (padding != null) {
                    localName = "mpadded[" + padding + "]";
                    return true;
                }
            }
            if (IsSupportedMathMlElement(candidate)) continue;
            localName = candidate;
            return true;
        }
        localName = string.Empty;
        return false;
    }

    // Match the shared parser: annotations are inert and semantics selects one presentation child.
    private static IEnumerable<IElement> MathMlPresentationChildren(IElement element) {
        IEnumerable<IElement> children = element.Children.Where(child =>
            !string.Equals(child.LocalName, "annotation", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(child.LocalName, "annotation-xml", StringComparison.OrdinalIgnoreCase));
        return string.Equals(element.LocalName, "semantics", StringComparison.OrdinalIgnoreCase)
            ? children.Take(1) : children;
    }

    private static IEnumerable<IElement> EnumerateMathMlPresentation(IElement root) {
        var pending = new Stack<IElement>(MathMlPresentationChildren(root).Reverse());
        while (pending.Count > 0) {
            IElement element = pending.Pop();
            yield return element;
            foreach (IElement child in MathMlPresentationChildren(element).Reverse()) pending.Push(child);
        }
    }

    private static bool TryFindIgnoredMathMlPresentationAttribute(IElement element, out string attribute) {
        string[] presentationAttributes = {
            "dir",
            "displaystyle",
            "mathbackground",
            "mathcolor",
            "mathsize",
            "scriptlevel",
            "scriptminsize",
            "scriptsizemultiplier",
            "style"
        };
        foreach (string name in presentationAttributes) {
            if (string.IsNullOrWhiteSpace(element.GetAttribute(name))) continue;
            attribute = name;
            return true;
        }
        attribute = string.Empty;
        return false;
    }

    private static bool IsSupportedMathMlElement(string localName) => localName == "mstyle"
        || localName == "semantics"
        || localName == "annotation"
        || localName == "annotation-xml"
        || localName == "mrow"
        || localName == "mtext"
        || localName == "mi"
        || localName == "mn"
        || localName == "mo"
        || localName == "mfrac"
        || localName == "msqrt"
        || localName == "mroot"
        || localName == "msup"
        || localName == "msub"
        || localName == "msubsup"
        || localName == "mmultiscripts"
        || localName == "mprescripts"
        || localName == "none"
        || localName == "mfenced"
        || localName == "mtable"
        || localName == "mtr"
        || localName == "mtd"
        || localName == "menclose"
        || localName == "mphantom"
        || localName == "mpadded"
        || localName == "mover"
        || localName == "munder"
        || localName == "munderover";
}
