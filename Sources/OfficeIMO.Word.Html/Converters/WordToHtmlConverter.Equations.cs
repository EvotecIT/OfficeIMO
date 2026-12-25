using OfficeIMO.OpenXml.Internal;
using AngleSharp.Dom;
using AngleSharp.Html;
using AngleSharp.Html.Dom;
using AngleSharp.Html.Parser;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // One parser per exported document: creating one builds a new AngleSharp browsing context and configuration.
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<IDocument, HtmlParser> FragmentParsers =
            new System.Runtime.CompilerServices.ConditionalWeakTable<IDocument, HtmlParser>();

        private static HtmlParser FragmentParser(IDocument owner) => FragmentParsers.GetValue(owner, _ => new HtmlParser());

        private static IElement? CreateEquationNode(
            IHtmlDocument htmlDocument,
            IElement context,
            WordEquation equation,
            WordHtmlExportOptions options) {
            string label;
            string mathMl;
            try {
                long labelRemaining = GetRemainingOutputCharacters(htmlDocument);
                try {
                    label = equation.GetText(labelRemaining, options.MaxEquationNestingDepth);
                } catch (OfficeMathOutputLimitExceededException exception) {
                    ThrowExportLimitExceeded(
                        options,
                        "word-html-output-limit-exceeded",
                        "Generated equation accessibility text exceeds the configured HTML output-character limit before materialization.",
                        "EquationAriaLabel",
                        GetCumulativeOutputCharacters(options, exception),
                        options.MaxOutputCharacters);
                    return null;
                }
                if (equation.Representation == WordEquationRepresentation.EquationField) {
                    // InspectExport charged the cached field result as ordinary Word text. The
                    // MathML projection replaces that source text, so release it before charging
                    // the generated mtext and accessibility label that actually reach the output.
                    ReleaseOutputCharacters(
                        htmlDocument,
                        GetHtmlEncodedLength(label, attributeValue: false));
                }
                ReserveOutputCharacters(
                    htmlDocument,
                    " aria-label=\"\"".Length + GetHtmlEncodedLength(label, attributeValue: true),
                    "Generated equation accessibility metadata exceeds the configured HTML output-character limit before DOM construction.",
                    "EquationAriaLabel");
                long remaining = GetRemainingOutputCharacters(htmlDocument);
                // MathML text projection uses XML text escaping only. Bound the complete parser
                // input by the remaining HTML budget before AngleSharp allocates a fragment DOM.
                mathMl = equation.ToMathMl(remaining, options.MaxEquationNestingDepth);
            } catch (OfficeMathOutputLimitExceededException exception) {
                ThrowExportLimitExceeded(
                    options,
                    "word-html-output-limit-exceeded",
                    "Generated MathML exceeds the configured HTML output-character limit before DOM construction.",
                    "EquationMathMl",
                    GetCumulativeOutputCharacters(options, exception),
                    options.MaxOutputCharacters);
                return null;
            } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException { LimitName: not nameof(WordHtmlExportOptions.MaxOutputCharacters) }) {
                ThrowExportLimitExceeded(
                    options,
                    "word-equation-depth-limit-exceeded",
                    exception.Message,
                    "EquationOmml",
                    SaturatingAdd(options.MaxEquationNestingDepth, 1),
                    options.MaxEquationNestingDepth);
                return null;
            }
            IElement? mathNode = FragmentParser(htmlDocument)
                .ParseFragment(mathMl, context)
                .OfType<IElement>()
                .FirstOrDefault();
            if (mathNode == null) return null;
            using var countingWriter = new CountingHtmlWriter();
            mathNode.ToHtml(countingWriter, HtmlMarkupFormatter.Instance);
            ReserveOutputCharacters(
                htmlDocument,
                countingWriter.CharacterCount,
                "Generated MathML exceeds the configured HTML output-character limit before DOM construction.",
                "EquationMathMl");
            // The complete serialized aria-label attribute was reserved before materializing
            // either the MathML fragment DOM or the attribute value.
            mathNode.SetAttribute("aria-label", label);
            return mathNode;
        }

        private static long GetCumulativeOutputCharacters(
            WordHtmlExportOptions options,
            OfficeMathOutputLimitExceededException exception) {
            long consumedBeforeProjection = Math.Max(0, options.MaxOutputCharacters - exception.Limit);
            return SaturatingAdd(consumedBeforeProjection, exception.Actual);
        }

        private INode CreateEquationAdjacentTextNode(
            IHtmlDocument htmlDocument,
            WordDocument document,
            WordParagraph run,
            string text,
            WordHtmlExportOptions options,
            string? documentLanguage,
            ISet<string> runStyles,
            string? font,
            bool includeHyperlink = true) {
            bool isHtmlDeletedText = string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.DeletedText, StringComparison.Ordinal);
            bool isHtmlInsertedText = string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.InsertedText, StringComparison.Ordinal);
            bool isHtmlMarkedText = string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.MarkedText, StringComparison.Ordinal);
            INode node = htmlDocument.CreateTextNode(text);
            if (run.Bold) {
                var strong = CreateOutputElement(htmlDocument, "strong");
                strong.AppendChild(node);
                node = strong;
            }
            if (run.Italic) {
                var emphasis = CreateOutputElement(htmlDocument, "em");
                emphasis.AppendChild(node);
                node = emphasis;
            }
            node = ApplyWordTextDecorations(
                htmlDocument,
                run,
                node,
                options,
                suppressUnderline: isHtmlInsertedText,
                suppressStrikethrough: isHtmlDeletedText,
                source: "word:equation-run");
            if (run.VerticalTextAlignment == WordVerticalTextPosition.Superscript) {
                var superscript = CreateOutputElement(htmlDocument, "sup");
                superscript.AppendChild(node);
                node = superscript;
            } else if (run.VerticalTextAlignment == WordVerticalTextPosition.Subscript) {
                var subscript = CreateOutputElement(htmlDocument, "sub");
                subscript.AppendChild(node);
                node = subscript;
            }
            if (includeHyperlink && run.IsHyperlink && run.Hyperlink != null) {
                IElement? anchor = CreateEquationHyperlinkNode(htmlDocument, run.Hyperlink, options);
                if (anchor != null) {
                    anchor.AppendChild(node);
                    node = anchor;
                }
            }
            node = ApplyHtmlSemanticCharacterStyle(
                htmlDocument,
                run,
                text,
                node,
                options.IncludeRunHighlightStyles,
                out bool handledHtmlStyle);
            // The caller resolves the font as for any other run, so a font body carries is not repeated.
            if (!string.IsNullOrEmpty(font)) {
                var span = CreateOutputElement(htmlDocument, "span");
                SetOutputAttribute(
                    htmlDocument,
                    span,
                    "style",
                    $"font-family:{FontFamilyCss(font!)}",
                    "EquationRunFontStyle");
                span.AppendChild(node);
                node = span;
            }
            var typographyStyles = new List<string>();
            if (run.CapsStyle == WordCapsStyle.SmallCaps) typographyStyles.Add("font-variant:small-caps");
            else if (run.CapsStyle == WordCapsStyle.Caps) typographyStyles.Add("text-transform:uppercase");
            if (IsExplicitlyDisabled(run.RunPropertiesNode().WChild("smallCaps"))) typographyStyles.Add("font-variant:normal");
            if (IsExplicitlyDisabled(run.RunPropertiesNode().WChild("caps"))) typographyStyles.Add("text-transform:none");
            if (GetRunKerningCss(htmlDocument, run, writingText: true) is { } kerningCss) typographyStyles.Add(kerningCss);
            if (typographyStyles.Count > 0) {
                var span = CreateOutputElement(htmlDocument, "span");
                SetOutputAttribute(
                    span,
                    "style",
                    string.Join(";", typographyStyles),
                    "EquationRunFormatting:caps");
                span.AppendChild(node);
                node = span;
            }
            List<string> effectStyles = GetTextEffectStyles(htmlDocument, run, options);
            if (effectStyles.Count > 0) {
                var span = CreateOutputElement(htmlDocument, "span");
                SetOutputAttribute(span, "style", string.Join(";", effectStyles), "EquationRunFormatting:effects");
                span.AppendChild(node);
                node = span;
            }
            // The effects' em lengths resolve against the run's own size, so its font size goes outside them.
            if (run.FontSize != null) {
                var span = CreateOutputElement(htmlDocument, "span");
                SetOutputAttribute(span, "style", $"font-size:{run.FontSize.Value.ToString("pt")}", "EquationRunFormatting:font-size");
                span.AppendChild(node);
                node = span;
            }
            if (options.IncludeRunColorStyles || options.IncludeRunHighlightStyles) {
                var styles = new List<string>();
                if (options.IncludeRunColorStyles &&
                    !string.IsNullOrEmpty(run.RunColorValue) &&
                    !string.Equals(run.RunColorValue, "auto", StringComparison.OrdinalIgnoreCase)) {
                    string? normalized = NormalizeSixDigitHexColor(run.RunColorValue);
                    if (normalized != null) styles.Add($"color:#{normalized}");
                }
                if (options.IncludeRunHighlightStyles && !isHtmlMarkedText) {
                    string? normalizedRunBackground = NormalizeSixDigitHexColor(
                        WordRunFormatting.ResolveRunShadingFillColorHex(run));
                    string? highlight = GetHighlightCss(
                        WordConverterNodes.ResolveRunHighlightToken(run));
                    if (!string.IsNullOrEmpty(highlight) &&
                        (!isHtmlMarkedText || normalizedRunBackground != null)) {
                        styles.Add($"background-color:{highlight}");
                    } else if (normalizedRunBackground != null) {
                        styles.Add($"background-color:#{normalizedRunBackground}");
                    }
                }
                if (styles.Count > 0) {
                    var span = CreateOutputElement(htmlDocument, "span");
                    SetOutputAttribute(span, "style", string.Join(";", styles), "EquationRunFormatting:color-highlight");
                    span.AppendChild(node);
                    node = span;
                }
            }
            if (options.IncludeRunClasses && !string.IsNullOrEmpty(run.CharacterStyleId) && !handledHtmlStyle) {
                var span = CreateOutputElement(htmlDocument, "span");
                SetOutputAttribute(span, "class", GetSafeStyleClassName(run.CharacterStyleId), "EquationRunFormatting:class");
                span.AppendChild(ApplyStyleDefinitionTextDecorations(
                    document,
                    htmlDocument,
                    run.CharacterStyleId,
                    node,
                    "EquationRunStyleFormatting",
                    suppressUnderline: run.RunPropertiesNode().WChild("u").WVal() == "none",
                    suppressStrike: IsExplicitlyDisabled(run.RunPropertiesNode().WChild("strike")),
                    suppressDoubleStrike: IsExplicitlyDisabled(run.RunPropertiesNode().WChild("dstrike")),
                    suppressVerticalPosition: run.RunPropertiesNode().WChild("vertAlign").WVal() != null));
                node = span;
                runStyles.Add(run.CharacterStyleId!);
            }
            if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(run.StyleId)) {
                node = ApplyStyleDefinitionTextDecorations(
                    document,
                    htmlDocument,
                    run.StyleId,
                    node,
                    "EquationParagraphStyleFormatting",
                    suppressUnderline: run.RunPropertiesNode().WChild("u").WVal() == "none",
                    suppressStrike: IsExplicitlyDisabled(run.RunPropertiesNode().WChild("strike")),
                    suppressDoubleStrike: IsExplicitlyDisabled(run.RunPropertiesNode().WChild("dstrike")),
                    suppressVerticalPosition: run.RunPropertiesNode().WChild("vertAlign").WVal() != null);
            }
            string? language = NormalizeRunLanguage(run.Language, documentLanguage);
            if (!string.IsNullOrEmpty(language)) {
                var span = CreateOutputElement(htmlDocument, "span");
                SetOutputAttribute(span, "lang", language!, "EquationRunFormatting:language");
                span.AppendChild(node);
                node = span;
            }
            return node;
        }

        private INode ApplyHtmlSemanticCharacterStyle(
            IHtmlDocument htmlDocument,
            WordParagraph run,
            string text,
            INode node,
            bool includeRunHighlightStyles,
            out bool handled) {
            handled = true;
            IElement semanticNode;
            if (string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.DeletedText, StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "del");
            } else if (string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.InsertedText, StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "ins");
            } else if (string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.MarkedText, StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "mark");
                string? normalizedRunBackground = includeRunHighlightStyles
                    ? NormalizeSixDigitHexColor(WordRunFormatting.ResolveRunShadingFillColorHex(run))
                    : null;
                string? resolvedHighlight = WordConverterNodes.ResolveRunHighlightToken(run);
                string? highlightCss = includeRunHighlightStyles ? GetHighlightCss(resolvedHighlight) : null;
                bool isDefaultMarkHighlight = string.Equals(
                    highlightCss,
                    "#ffff00",
                    StringComparison.OrdinalIgnoreCase);
                if (!string.IsNullOrEmpty(highlightCss) &&
                    (normalizedRunBackground != null || !isDefaultMarkHighlight)) {
                    SetOutputAttribute(semanticNode, "style", $"background-color:{highlightCss}", "EquationSemanticFormatting:highlight");
                } else if (normalizedRunBackground != null) {
                    SetOutputAttribute(semanticNode, "style", $"background-color:#{normalizedRunBackground}", "EquationSemanticFormatting:highlight");
                } else if (resolvedHighlight == "none") {
                    SetOutputAttribute(semanticNode, "style", "background-color:transparent", "EquationSemanticFormatting:highlight");
                }
            } else if (string.Equals(run.CharacterStyleId, "HtmlCite", StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "cite");
            } else if (string.Equals(run.CharacterStyleId, "HtmlDfn", StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "dfn");
            } else if (string.Equals(run.CharacterStyleId, "HtmlTime", StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "time");
                bool hasImportedDateTime = HtmlSemanticMetadata.TryGetTimeDateTime(run, out string dateTime);
                if (!hasImportedDateTime) {
                    dateTime = text;
                }
                SetOutputAttribute(semanticNode, "datetime", dateTime, "EquationSemanticFormatting:datetime");
            } else if (string.Equals(run.CharacterStyleId, "HtmlCode", StringComparison.Ordinal)) {
                semanticNode = CreateOutputElement(htmlDocument, "code");
            } else {
                handled = false;
                return node;
            }

            semanticNode.AppendChild(node);
            return semanticNode;
        }

        private static IElement? CreateEquationHyperlinkNode(IHtmlDocument htmlDocument, WordHyperlink hyperlink, WordHtmlExportOptions options) {
            string? href = hyperlink.Uri?.ToString();
            if (string.IsNullOrEmpty(href) && !string.IsNullOrEmpty(hyperlink.Anchor)) {
                href = "#" + hyperlink.Anchor;
            }
            if (!IsExportableLink(href, options, "EquationHyperlink")) {
                return null;
            }

            IElement anchor = CreateOutputElement(htmlDocument, "a");
            SetOutputAttribute(htmlDocument, anchor, "href", href!, "EquationHyperlink:href");
            // A relative link such as #name stays in this page, so it follows a renamed bookmark.
            if (hyperlink.Uri == null || !hyperlink.Uri.IsAbsoluteUri) MarkBookmarkLink(anchor);
            if (!string.IsNullOrEmpty(hyperlink.Tooltip)) {
                SetOutputAttribute(htmlDocument, anchor, "title", hyperlink.Tooltip!, "EquationHyperlink:title");
            }
            string? targetFrame = hyperlink.ElementNode.WAttr("tgtFrame");
            if (!string.IsNullOrEmpty(targetFrame)) {
                SetOutputAttribute(htmlDocument, anchor, "target", targetFrame!, "EquationHyperlink:target");
            }
            return anchor;
        }
    }
}
