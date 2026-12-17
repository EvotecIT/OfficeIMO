using AngleSharp.Css;
using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using AngleSharp.Css.Values;
using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text.RegularExpressions;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private enum TextTransform {
            None,
            Uppercase,
            Lowercase,
            Capitalize,
        }

        private struct TextFormatting {
            internal TextFormatting(bool? bold = null, bool? italic = null, bool? underline = null, string? colorHex = null, string? fontFamily = null, double? fontSize = null, bool superscript = false, bool subscript = false, bool? strike = null, WordHighlightColor? highlight = null, string? backgroundColorHex = null, int? letterSpacing = null, TextTransform transform = TextTransform.None, WhiteSpaceMode? whiteSpace = null, string? language = null) {
                Bold = bold;
                Italic = italic;
                Underline = underline;
                UnderlineStyle = underline == true ? WordUnderlineStyle.Single : null;
                Strike = strike;
                DoubleStrike = null;
                Superscript = superscript;
                Subscript = subscript;
                ColorHex = colorHex;
                FontFamily = fontFamily;
                FontSize = fontSize;
                Highlight = highlight;
                BackgroundColorHex = backgroundColorHex;
                Caps = null;
                LetterSpacing = letterSpacing;
                Transform = transform;
                WhiteSpace = whiteSpace;
                Language = language;
            }

            // Unset preserves native style inheritance; false is an explicit CSS reset.
            internal bool? Bold { get; set; }
            internal bool? Italic { get; set; }
            internal bool? Underline { get; set; }
            internal WordUnderlineStyle? UnderlineStyle { get; set; }
            internal bool? Strike { get; set; }
            internal bool? DoubleStrike { get; set; }
            internal bool Superscript { get; set; }
            internal bool Subscript { get; set; }
            internal string? ColorHex { get; set; }
            internal string? FontFamily { get; set; }
            internal double? FontSize { get; set; }
            internal WordHighlightColor? Highlight { get; set; }
            internal string? BackgroundColorHex { get; set; }
            internal string? BackgroundBackdropColorHex { get; set; }
            internal bool PreserveHighlightOverBackground { get; set; }
            internal bool Marked { get; set; }
            internal WordCapsStyle? Caps { get; set; }
            internal int? LetterSpacing { get; set; }
            internal TextTransform Transform { get; set; }
            internal WhiteSpaceMode? WhiteSpace { get; set; }
            internal string? Language { get; set; }
        }

        private static readonly DefaultRenderDevice _renderDevice = new() { FontSize = 16 };
        private static readonly CssParser _inlineParser = new();
        private static readonly Dictionary<string, int> _namedFontSizes = new(StringComparer.OrdinalIgnoreCase) {
            { "xx-small", 9 },
            { "x-small", 10 },
            { "small", 13 },
            { "medium", 16 },
            { "large", 18 },
            { "x-large", 24 },
            { "xx-large", 32 },
        };

        private static ICssStyleDeclaration ParseInlineDeclaration(string? styleText) {
            try {
                var declaration = _inlineParser.ParseDeclaration(styleText ?? string.Empty);
                if (declaration != null) {
                    return declaration;
                }
            } catch (Exception) {
            }

            return _inlineParser.ParseDeclaration(string.Empty)
                ?? throw new InvalidOperationException("Unable to create an empty CSS declaration.");
        }

        private static string GetInlinePropertyValue(ICssStyleDeclaration declaration, string? styleText, string propertyName) {
            var value = declaration.GetPropertyValue(propertyName);
            if (!string.IsNullOrWhiteSpace(value)) {
                return value;
            }

            return TryGetInlineProperty(styleText, propertyName, out var fallback) ? fallback : string.Empty;
        }

        private static ICssValue? GetInlinePropertyRawValue(ICssStyleDeclaration declaration, string? styleText, string propertyName) {
            var value = declaration.GetProperty(propertyName)?.RawValue;
            if (value != null) {
                return value;
            }

            if (!TryGetInlineProperty(styleText, propertyName, out var fallback)) {
                return null;
            }

            var fallbackDeclaration = ParseInlineDeclaration($"{propertyName}:{fallback}");
            return fallbackDeclaration.GetProperty(propertyName)?.RawValue;
        }

        private static bool TryGetInlineProperty(string? styleText, string propertyName, out string value) =>
            TryGetInlineProperty(styleText, propertyName, isValid: null, out value);

        // The winning declaration: important before normal, later before earlier, skipping values isValid rejects,
        // as a browser drops an invalid declaration before the cascade.
        private static bool TryGetInlineProperty(string? styleText, string propertyName, Func<string, bool>? isValid, out string value) {
            value = string.Empty;
            if (string.IsNullOrWhiteSpace(styleText)) {
                return false;
            }

            bool found = false;
            for (int priorityPass = 0; priorityPass < 2; priorityPass++) {
                bool important = priorityPass == 1;
                foreach (string part in styleText!.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                    if (CssStyleMapper.TryParseDeclaration(
                            part,
                            out string name,
                            out string candidate,
                            out bool declarationIsImportant) &&
                        declarationIsImportant == important &&
                        string.Equals(name, propertyName, StringComparison.OrdinalIgnoreCase) &&
                        (isValid == null || isValid(candidate))) {
                        value = candidate;
                        found = true;
                    }
                }
            }

            return found;
        }

        /// <summary>
        /// Parses a CSS font size into points, rounded to Word's half-point grid. CSS pixels are
        /// 1/96 inch, so 16px is 12pt; named sizes and percentages resolve against the 16px default.
        /// </summary>
        private static bool TryParseFontSize(string? text, out double size) {
            size = 0;
            if (string.IsNullOrWhiteSpace(text)) {
                return false;
            }
            text = (text ?? string.Empty).Trim().ToLowerInvariant();
            if (text.EndsWith("pt") && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Substring(0, text.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double pt)) {
                size = RoundToHalfPoint(pt);
                return size > 0;
            }
            if (text.EndsWith("px") && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Substring(0, text.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double px)) {
                size = RoundToHalfPoint(px * 0.75d);
                return size > 0;
            }
            if (_namedFontSizes.TryGetValue(text, out int named)) {
                size = RoundToHalfPoint(named * 0.75d);
                return true;
            }
            if (text.EndsWith("%") && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Substring(0, text.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent)) {
                size = RoundToHalfPoint(_renderDevice.FontSize * 0.75d * (percent / 100d));
                return size > 0;
            }
            return false;
        }

        private static double RoundToHalfPoint(double points) =>
            double.IsNaN(points) || double.IsInfinity(points) ? 0d : Math.Min(1638d, Math.Round(points * 2d, MidpointRounding.AwayFromZero) / 2d);

        private static void SetRunFontSizePoints(WordParagraph run, double points) {
            if (points > 0d) {
                run.FontSize = OfficeLength.Points(points);
            }
        }

        private static bool TryConvertToTwip(ICssValue? value, out int twips) {
            twips = 0;
            if (value is CssLengthValue length) {
                try {
                    double px = length.ToPixel(_renderDevice);
                    twips = (int)Math.Round(px * 15);
                    return twips > 0;
                } catch { }
            }
            return false;
        }

        private static bool TryConvertToTwipAllowNegative(ICssValue? value, out int twips) {
            twips = 0;
            if (value is CssLengthValue length) {
                try {
                    double px = length.ToPixel(_renderDevice);
                    twips = (int)Math.Round(px * 15);
                    return true;
                } catch { }
            }
            return false;
        }

        private static TextTransform? ParseTextTransform(string? value) =>
            value?.Trim().ToLowerInvariant() switch {
                "uppercase" => TextTransform.Uppercase,
                "lowercase" => TextTransform.Lowercase,
                "capitalize" => TextTransform.Capitalize,
                _ => null,
            };

        private static string ApplyTextTransform(string text, TextTransform? transform) {
            if (transform == null || transform == TextTransform.None || string.IsNullOrEmpty(text)) {
                return text;
            }
            return transform.Value switch {
                TextTransform.Uppercase => text.ToUpperInvariant(),
                TextTransform.Lowercase => text.ToLowerInvariant(),
                TextTransform.Capitalize => CultureInfo.CurrentCulture.TextInfo.ToTitleCase(text.ToLowerInvariant()),
                _ => text,
            };
        }

        private static string? ResolveFontFamily(string? family) {
            if (string.IsNullOrWhiteSpace(family)) {
                return null;
            }
            foreach (var part in (family ?? string.Empty).Split(',')) {
                var trimmed = part.Trim('"', '\'', ' ');
                if (string.IsNullOrEmpty(trimmed)) {
                    continue;
                }
                // The first family the document can name, as authored; a generic family becomes its portable
                // Office font. Neither depends on the fonts installed where the document is generated.
                var documentFont = WordFontResolver.ToDocumentFont(trimmed);
                if (!string.IsNullOrEmpty(documentFont)) {
                    return documentFont;
                }
            }
            return null;
        }

        private CssStyleMapper.CssProperties ApplyParagraphStyleFromCss(
            WordParagraph paragraph,
            IElement element,
            bool applyVerticalBoxSpacing = true) {
            string? styleAttribute = element.GetAttribute("style");
            var style = CssStyleMapper.MapParagraphStyle(styleAttribute);
            if (style.HasValue) {
                paragraph.Style = style.Value;
            }

            var parsed = ParseElementBoxStyles(element);
            var declaration = ParseInlineDeclaration(styleAttribute);
            int? marginLeft = parsed.MarginLeft, marginRight = parsed.MarginRight, marginTop = parsed.MarginTop, marginBottom = parsed.MarginBottom;
            int? paddingLeft = parsed.PaddingLeft, paddingRight = parsed.PaddingRight, paddingTop = parsed.PaddingTop, paddingBottom = parsed.PaddingBottom;
            WordParagraphAlignment? alignment = null;

            var colorVal = NormalizeColor(GetInlinePropertyValue(declaration, styleAttribute, "color"));
            if (colorVal != null) {
                paragraph.Color(OfficeIMO.OfficeColor.Parse(colorVal));
            }

            string? paragraphBackground = ResolveParagraphBackground(element, parsed);
            if (!string.IsNullOrEmpty(paragraphBackground)) {
                paragraph.ShadingFillValue = paragraphBackground!;
            }

            ApplyParagraphLineHeight(paragraph, parsed);

            if (TryParseFontSize(GetInlinePropertyValue(declaration, styleAttribute, "font-size"), out double fontSize)) {
                SetRunFontSizePoints(paragraph, fontSize);
            }

            if (TryConvertToTwipAllowNegative(GetInlinePropertyRawValue(declaration, styleAttribute, "letter-spacing"), out int lsParagraph)) {
                paragraph.CharacterSpacing(OfficeLength.Emus((long)lsParagraph * 635));
            }

            if (StyleRequestsPageBreakBefore(declaration, styleAttribute) || StyleTextRequestsPageBreak(styleAttribute, "break-before", "page-break-before")) {
                paragraph.PageBreakBefore = true;
            }

            var paragraphTransform = ParseTextTransform(GetInlinePropertyValue(declaration, styleAttribute, "text-transform"));
            if (paragraphTransform.HasValue && !string.IsNullOrEmpty(paragraph.Text)) {
                paragraph.Text(ApplyTextTransform(paragraph.Text, paragraphTransform.Value));
            }

            var align = GetInlinePropertyValue(declaration, styleAttribute, "text-align")?.Trim();
            // A value a container copied into this element's style is inherited, so the element's
            // own align attribute still outranks it.
            if (!string.IsNullOrWhiteSpace(align) && IsInjectedInheritedProperty(element, "text-align")
                && IsLegacyAlignedBlock(element) && !string.IsNullOrWhiteSpace(element.GetAttribute("align"))) {
                align = null;
            }
            // inherit and unset take the container's or cell's alignment, so they do not own one.
            if (!string.IsNullOrWhiteSpace(align) && !IsInjectedInheritedProperty(element, "text-align") && !InheritsTextAlign(align)) {
                _ownAlignmentParagraphs.Add(paragraph.Node());
            }
            WordParagraphAlignment mappedAlignment;
            if (!string.IsNullOrWhiteSpace(align) && IsInjectedInheritedProperty(element, "text-align")
                && TryResolveInheritedTextAlign(element, out mappedAlignment)) {
                // A copied value comes from an outer container; a nearer div align between the two wins.
                alignment = mappedAlignment;
            } else if (TryMapTextAlign(align, GetBidiFromDir(element), out mappedAlignment)) {
                alignment = mappedAlignment;
            } else if (string.IsNullOrWhiteSpace(align) && IsLegacyAlignedBlock(element)
                && TryMapTextAlign(element.GetAttribute("align"), GetBidiFromDir(element), out mappedAlignment)) {
                // The align attribute is a presentational hint below authored CSS, including
                // resets such as initial or unset, so it applies only without a text-align declaration.
                alignment = mappedAlignment;
            } else if ((string.IsNullOrWhiteSpace(align) || InheritsTextAlign(align))
                && TryResolveInheritedTextAlign(element, out mappedAlignment)) {
                // text-align is inherited: body, list and other container alignment reaches
                // descendants that are converted to their own paragraphs.
                alignment = mappedAlignment;
            }

            var floatVal = GetInlinePropertyValue(declaration, styleAttribute, "float")?.Trim();
            if (floatVal != null) {
                var f = floatVal.ToLowerInvariant();
                alignment = f switch {
                    "left" => WordParagraphAlignment.Left,
                    "right" => WordParagraphAlignment.Right,
                    _ => alignment
                };
            }

            if (!paddingLeft.HasValue && TryConvertToTwip(GetInlinePropertyRawValue(declaration, styleAttribute, "padding-left"), out int pl)) paddingLeft = pl;
            if (!paddingRight.HasValue && TryConvertToTwip(GetInlinePropertyRawValue(declaration, styleAttribute, "padding-right"), out int pr)) paddingRight = pr;
            if (!paddingTop.HasValue && TryConvertToTwip(GetInlinePropertyRawValue(declaration, styleAttribute, "padding-top"), out int pt)) paddingTop = pt;
            if (!paddingBottom.HasValue && TryConvertToTwip(GetInlinePropertyRawValue(declaration, styleAttribute, "padding-bottom"), out int pb)) paddingBottom = pb;

            if (TryConvertToTwipAllowNegative(GetInlinePropertyRawValue(declaration, styleAttribute, "text-indent"), out int indent)) {
                if (indent > 0) {
                    paragraph.FirstLineIndent = global::OfficeIMO.OfficeLength.Points((indent) / 20D);
                    paragraph.HangingIndent= null;
                } else if (indent < 0) {
                    paragraph.HangingIndent = global::OfficeIMO.OfficeLength.Points((-indent) / 20D);
                    paragraph.FirstLineIndent= null;
                } else {
                    paragraph.FirstLineIndent= null;
                    paragraph.HangingIndent= null;
                }
            }

            if (alignment.HasValue) {
                paragraph.Justification = alignment.Value;
            }
            // Padding beside a border is the border's w:space; Word draws a side border outside the
            // text, so the indent keeps the border's width as well as the padding. Without vertical box
            // spacing the paragraph is one of several the element frames, and the frame gives the top
            // and bottom space to its first and last paragraph once their borders are in place.
            var borderBox = ApplyParagraphBorderSpacing(
                element,
                new[] { paragraph },
                paddingLeft ?? 0,
                paddingRight ?? 0,
                applyVerticalBoxSpacing ? paddingTop ?? 0 : 0,
                applyVerticalBoxSpacing ? paddingBottom ?? 0 : 0);
            if (applyVerticalBoxSpacing) {
                int before = (marginTop ?? 0) + (borderBox.HasTop ? 0 : paddingTop ?? 0);
                if (before > 0) {
                    paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Points((before) / 20D);
                }
                int after = (marginBottom ?? 0) + (borderBox.HasBottom ? 0 : paddingBottom ?? 0);
                if (after > 0) {
                    paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Points((after) / 20D);
                }
            }
            // Parts that cancel out still give an explicit zero indent, which overrides a style's indent.
            int left = (marginLeft ?? 0) + (paddingLeft ?? 0) + borderBox.LeftWidthTwips;
            if (left != 0 || (marginLeft ?? 0) != 0 || (paddingLeft ?? 0) != 0 || borderBox.LeftWidthTwips != 0) {
                paragraph.IndentStart = global::OfficeIMO.OfficeLength.Points((left) / 20D);
            }
            int right = (marginRight ?? 0) + (paddingRight ?? 0) + borderBox.RightWidthTwips;
            if (right != 0 || (marginRight ?? 0) != 0 || (paddingRight ?? 0) != 0 || borderBox.RightWidthTwips != 0) {
                paragraph.IndentEnd = global::OfficeIMO.OfficeLength.Points((right) / 20D);
            }
            return parsed;
        }

        private string? ResolveParagraphBackground(
            IElement element,
            CssStyleMapper.CssProperties parsed) {
            if (string.IsNullOrEmpty(parsed.BackgroundColor)) {
                return null;
            }

            double alpha = parsed.BackgroundColorAlpha ?? 1d;
            if (alpha <= 0d) {
                return null;
            }

            string? backdrop = null;
            var ancestors = new Stack<IElement>();
            for (IElement? ancestor = element.ParentElement; ancestor != null; ancestor = ancestor.ParentElement) {
                ancestors.Push(ancestor);
            }
            while (ancestors.Count > 0) {
                IElement ancestor = ancestors.Pop();
                CssStyleMapper.CssProperties ancestorStyle =
                    ParseInlineStyles(ancestor);
                if (string.IsNullOrEmpty(ancestorStyle.BackgroundColor)) {
                    continue;
                }
                double ancestorAlpha = ancestorStyle.BackgroundColorAlpha ?? 1d;
                if (ancestorAlpha > 0d) {
                    backdrop = ResolveOpaqueTextBackground(
                        ancestorStyle.BackgroundColor!,
                        ancestorAlpha,
                        backdrop);
                }
            }

            return ResolveOpaqueTextBackground(parsed.BackgroundColor!, alpha, backdrop);
        }

        private CssStyleMapper.CssProperties ParseInlineStyles(IElement element) {
            if (_inlineStyles.TryGetValue(
                    element,
                    out CssStyleMapper.CssProperties? cached)) {
                return cached;
            }

            CssStyleMapper.CssProperties parsed = CssStyleMapper.ParseStyles(
                element.GetAttribute("style"));
            InlineStyleParseCount++;
            _inlineStyles[element] = parsed;
            return parsed;
        }

        // A container's text-align, or its legacy align attribute, reaches the paragraphs it produced,
        // including its own bare text; paragraphs that set their own alignment keep it.
        private void ApplyContainerAlignment(IElement element, IReadOnlyList<WordParagraph> paragraphs) {
            if (paragraphs.Count == 0) return;
            string? styleAttribute = element.GetAttribute("style");
            string? align = string.IsNullOrWhiteSpace(styleAttribute) ? null
                : GetInlinePropertyValue(ParseInlineDeclaration(styleAttribute), styleAttribute, "text-align")?.Trim();
            // A value copied from an outer container is inherited, so this element's align attribute outranks it.
            if (!string.IsNullOrWhiteSpace(align) && IsInjectedInheritedProperty(element, "text-align")
                && IsLegacyAlignedBlock(element) && !string.IsNullOrWhiteSpace(element.GetAttribute("align"))) {
                align = null;
            }
            bool? bidi = GetBidiFromDir(element);
            if (!TryMapTextAlign(align, bidi, out WordParagraphAlignment alignment)
                && !(string.IsNullOrWhiteSpace(align) && IsLegacyAlignedBlock(element)
                    && TryMapTextAlign(element.GetAttribute("align"), bidi, out alignment))) {
                // A reset such as initial keeps outer containers from aligning this element's text.
                if (!string.IsNullOrWhiteSpace(align) && !InheritsTextAlign(align) && !IsInjectedInheritedProperty(element, "text-align")) {
                    foreach (WordParagraph paragraph in paragraphs) _ownAlignmentParagraphs.Add(paragraph.Node());
                }
                return;
            }
            foreach (WordParagraph paragraph in paragraphs) {
                if (!_ownAlignmentParagraphs.Contains(paragraph.Node())) paragraph.Justification ??= alignment;
            }
        }

        // Paragraphs whose element declared text-align, including a reset such as initial; a
        // container or table cell alignment does not replace it.
        private readonly HashSet<OfficeXmlNode> _ownAlignmentParagraphs = new();

        private static bool InheritsTextAlign(string? value) =>
            string.Equals(value, "inherit", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "unset", StringComparison.OrdinalIgnoreCase);

        private bool IsInjectedInheritedProperty(IElement element, string property) =>
            _injectedInheritedCssProperties.TryGetValue(element, out HashSet<string>? injected) && injected.Contains(property);

        // The nearest ancestor's text-align declaration, or its legacy align attribute. start and
        // end resolve against this element's own direction, as an inherited keyword does in CSS.
        // inherit and unset defer to the next ancestor. Values copied down from a container are
        // skipped, so an align attribute between the copy and its source still applies; a copy that
        // differs from the declaration found above it came from a nearer stylesheet rule and wins.
        private bool TryResolveInheritedTextAlign(IElement element, out WordParagraphAlignment alignment) {
            alignment = WordParagraphAlignment.Left;
            bool? bidi = GetBidiFromDir(element);
            string? copied = null;
            for (IElement? ancestor = element.ParentElement; ancestor != null; ancestor = ancestor.ParentElement) {
                string? styleAttribute = ancestor.GetAttribute("style");
                string? value = string.IsNullOrWhiteSpace(styleAttribute) ? null
                    : GetInlinePropertyValue(ParseInlineDeclaration(styleAttribute), styleAttribute, "text-align")?.Trim();
                bool injected = !string.IsNullOrWhiteSpace(value) && IsInjectedInheritedProperty(ancestor, "text-align");
                if ((string.IsNullOrWhiteSpace(value) || injected) && IsLegacyAlignedBlock(ancestor)
                    && TryMapTextAlign(ancestor.GetAttribute("align"), bidi, out alignment)) return true;
                if (injected) {
                    copied ??= value;
                } else if (!string.IsNullOrWhiteSpace(value) && !InheritsTextAlign(value)) {
                    return TryMapTextAlign(copied != null && !string.Equals(copied, value, StringComparison.OrdinalIgnoreCase)
                        ? copied : value, bidi, out alignment);
                }
                if (ancestor.LocalName is "td" or "th" or "table") break;
            }
            return TryMapTextAlign(copied, bidi, out alignment);
        }

        private static bool IsLegacyAlignedBlock(IElement element) =>
            element.LocalName is "p" or "div" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6";

        private static bool TryMapTextAlign(string? value, bool? bidi, out WordParagraphAlignment alignment) {
            alignment = WordParagraphAlignment.Left;
            if (string.IsNullOrWhiteSpace(value)) {
                return false;
            }

            switch (value!.Trim().ToLowerInvariant()) {
                case "center":
                case "-webkit-center":
                case "-moz-center":
                    alignment = WordParagraphAlignment.Center;
                    return true;
                case "right":
                case "-webkit-right":
                case "-moz-right":
                    alignment = WordParagraphAlignment.Right;
                    return true;
                case "justify":
                // Word justifies every line except the last; the last-line part of justify-all is reported.
                case "justify-all":
                    alignment = WordParagraphAlignment.Both;
                    return true;
                case "left":
                case "-webkit-left":
                case "-moz-left":
                    alignment = WordParagraphAlignment.Left;
                    return true;
                case "start":
                    alignment = bidi == true ? WordParagraphAlignment.Right : WordParagraphAlignment.Left;
                    return true;
                case "end":
                    alignment = bidi == true ? WordParagraphAlignment.Left : WordParagraphAlignment.Right;
                    return true;
                default:
                    return false;
            }
        }

        private static readonly Regex _urlRegex = new(@"((?:https?|ftp)://[^\s]+)", RegexOptions.IgnoreCase);
        private static readonly Regex _collapseWhitespaceRegex = new(@"\s+", RegexOptions.Compiled);

        private void AddTextRun(WordParagraph paragraph, string text, TextFormatting formatting, HtmlWordExportOptions options) {
            text = ApplyWhiteSpace(text, formatting.WhiteSpace);
            if (string.IsNullOrEmpty(text)) {
                return;
            }

            if (_suppressAutoLinksDepth > 0) {
                var segment = ApplyTextTransform(text, formatting.Transform);
                if (string.IsNullOrEmpty(segment)) {
                    return;
                }
                AddFormattedSegment(paragraph, segment, formatting, options);
                return;
            }

            int lastIndex = 0;
            foreach (Match match in _urlRegex.Matches(text)) {
                if (match.Index > lastIndex) {
                    var segment = text.Substring(lastIndex, match.Index - lastIndex);
                    segment = ApplyTextTransform(segment, formatting.Transform);
                    AddFormattedSegment(paragraph, segment, formatting, options);
                }
                var display = ApplyTextTransform(match.Value, formatting.Transform);
                if (!Uri.TryCreate(match.Value, UriKind.Absolute, out var uri) || IsInvalidResolvedHref(uri, options)) {
                    AddFormattedSegment(paragraph, display, formatting, options);
                } else {
                    var linkRun = paragraph.AddHyperlink(display, uri).Paragraph;
                    ApplyFormatting(linkRun, formatting, options);
                }
                lastIndex = match.Index + match.Length;
            }
            if (lastIndex < text.Length) {
                var segment = text.Substring(lastIndex);
                segment = ApplyTextTransform(segment, formatting.Transform);
                AddFormattedSegment(paragraph, segment, formatting, options);
            }
        }

        private void AddFormattedSegment(WordParagraph paragraph, string text, TextFormatting formatting, HtmlWordExportOptions options) {
            int start = 0;
            for (int index = 0; index < text.Length; index++) {
                if (text[index] != '\n') continue;

                int end = index > start && text[index - 1] == '\r' ? index - 1 : index;
                if (end > start) {
                    var textRun = AppendTextSegment(paragraph, text.Substring(start, end - start));
                    ApplyFormatting(textRun, formatting, options);
                }

                var breakRun = paragraph.AddBreak();
                ApplyFormatting(breakRun, formatting, options);
                start = index + 1;
            }

            if (start < text.Length || text.Length == 0) {
                var textRun = AppendTextSegment(paragraph, text.Substring(start));
                ApplyFormatting(textRun, formatting, options);
            }
        }

        private static WordParagraph AppendTextSegment(WordParagraph paragraph, string text) {
            if (GetReusableInitialRun(paragraph).Exists) {
                paragraph.CopyRunFormattingToParagraphMark();
                paragraph.Text = text;
                return paragraph;
            }
            return paragraph.AddText(text);
        }

        private static OfficeXmlNode GetReusableInitialRun(WordParagraph paragraph) {
            OfficeXmlNode initialRun = paragraph.RunNode();
            OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
            return initialRun.Exists && initialRun.Parent == paragraphNode && !initialRun.HasAttributes &&
                initialRun.Children().ToList().All(child => child.IsW("rPr")) &&
                paragraphNode.Children().ToList().All(child => child.IsW("pPr") || child == initialRun)
                ? initialRun : default;
        }

        // Semantic wrappers capture this before processing children. The first text may reuse
        // the formatting-only run instead of adding a run, so count it only after it receives content.
        private static (int Count, bool HadReusableRun) CaptureTextRunStart(WordParagraph paragraph) =>
            (paragraph.GetRuns().Count(), GetReusableInitialRun(paragraph).Exists);

        private static int FirstEmittedTextRunIndex((int Count, bool HadReusableRun) start, IReadOnlyList<WordParagraph> runs) {
            int initialIndex = start.Count - 1;
            if (!start.HadReusableRun || initialIndex < 0 || initialIndex >= runs.Count) return start.Count;
            return runs[initialIndex].RunNode().Children().ToList().Any(child => !child.IsW("rPr")) ? initialIndex : start.Count;
        }

        private static string ApplyWhiteSpace(string text, WhiteSpaceMode? mode) {
            if (!mode.HasValue) {
                return text;
            }
            return mode.Value switch {
                WhiteSpaceMode.Normal => CollapseWhiteSpace(text, false),
                WhiteSpaceMode.NoWrap => CollapseWhiteSpace(text, true),
                WhiteSpaceMode.Pre => text.Replace(" ", " "),
                WhiteSpaceMode.PreWrap => text,
                _ => text,
            };
        }

        private static string CollapseWhiteSpace(string text, bool noWrap) {
            var collapsed = _collapseWhitespaceRegex.Replace(text, " ");
            if (noWrap) {
                collapsed = collapsed.Replace(" ", " ");
            }
            return collapsed;
        }

        private void ApplyFormatting(WordParagraph run, TextFormatting formatting, HtmlWordExportOptions options) {
            if (formatting.Bold.HasValue) run.Bold(formatting.Bold.Value);
            if (formatting.Italic.HasValue) run.Italic(formatting.Italic.Value);
            if (formatting.Underline.HasValue) run.SetUnderline((formatting.Underline.Value
                ? GetUnderlineValue(formatting) ?? WordUnderlineStyle.Single : WordUnderlineStyle.None));
            if (formatting.Strike.HasValue) {
                run.Strikethrough(formatting.Strike.Value);
                if (!formatting.Strike.Value) WordXmlEdits.ReplaceChild(run.ScopedRunPropertiesNode(), "strike", WRPrView.Order, "false");
            }
            if (formatting.DoubleStrike.HasValue) {
                if (formatting.DoubleStrike.Value) run.StrikethroughStyle = OfficeTextDecorationStyle.Double;
                if (!formatting.DoubleStrike.Value) WordXmlEdits.ReplaceChild(run.ScopedRunPropertiesNode(), "dstrike", WRPrView.Order, "false");
            }
            if (formatting.Superscript) run.Superscript();
            if (formatting.Subscript) run.Subscript();
            if (!string.IsNullOrEmpty(formatting.ColorHex)) run.Color(OfficeIMO.OfficeColor.Parse(formatting.ColorHex!));
            if (formatting.Highlight.HasValue) run.Highlight(formatting.Highlight.Value);
            ApplyTextBackground(run, formatting, options);
            if (formatting.FontSize.HasValue) SetRunFontSizePoints(run, formatting.FontSize.Value);
            if (formatting.Caps.HasValue) run.SetCapsStyle(formatting.Caps.Value);
            if (formatting.LetterSpacing.HasValue) run.CharacterSpacing(OfficeLength.Emus((long)formatting.LetterSpacing.Value * 635));
            if (!string.IsNullOrWhiteSpace(formatting.Language)) run.Language(formatting.Language!);
            if (!string.IsNullOrEmpty(formatting.FontFamily)) {
                var font = ResolveFontFamily(formatting.FontFamily);
                if (!string.IsNullOrEmpty(font)) {
                    run.FontFamily(font!);
                }
            } else if (GetRunFontFamilyOption(options) is { } optionFont) {
                var font = ResolveFontFamily(optionFont);
                if (!string.IsNullOrEmpty(font)) {
                    run.FontFamily(font!);
                }
            }
        }

        private static WordUnderlineStyle? GetUnderlineValue(TextFormatting formatting) =>
            formatting.Underline == true ? formatting.UnderlineStyle ?? WordUnderlineStyle.Single : null;

        /// <summary>The text-decoration style CSS gave, as a Word underline style.</summary>
        private static WordUnderlineStyle? CssUnderlineStyle(CssStyleMapper.CssProperties parsed) =>
            UnderlineStyleFromToken(parsed.UnderlineStyle);

        /// <summary>The underline style an <c>ST_Underline</c> token names, or null for an unknown token.</summary>
        private static WordUnderlineStyle? UnderlineStyleFromToken(string? token) => token switch {
            "single" => WordUnderlineStyle.Single,
            "words" => WordUnderlineStyle.Words,
            "double" => WordUnderlineStyle.Double,
            "thick" => WordUnderlineStyle.Thick,
            "dotted" => WordUnderlineStyle.Dotted,
            "dottedHeavy" => WordUnderlineStyle.DottedHeavy,
            "dash" => WordUnderlineStyle.Dash,
            "dashedHeavy" => WordUnderlineStyle.DashedHeavy,
            "dashLong" => WordUnderlineStyle.DashLong,
            "dashLongHeavy" => WordUnderlineStyle.DashLongHeavy,
            "dotDash" => WordUnderlineStyle.DotDash,
            "dashDotHeavy" => WordUnderlineStyle.DashDotHeavy,
            "dotDotDash" => WordUnderlineStyle.DotDotDash,
            "dashDotDotHeavy" => WordUnderlineStyle.DashDotDotHeavy,
            "wave" => WordUnderlineStyle.Wave,
            "wavyHeavy" => WordUnderlineStyle.WavyHeavy,
            "wavyDouble" => WordUnderlineStyle.WavyDouble,
            "none" => WordUnderlineStyle.None,
            _ => null
        };

        /// <summary>The <c>ST_Underline</c> token of an underline style.</summary>
        private static string UnderlineStyleToken(WordUnderlineStyle style) => style switch {
            WordUnderlineStyle.Single => "single",
            WordUnderlineStyle.Words => "words",
            WordUnderlineStyle.Double => "double",
            WordUnderlineStyle.Thick => "thick",
            WordUnderlineStyle.Dotted => "dotted",
            WordUnderlineStyle.DottedHeavy => "dottedHeavy",
            WordUnderlineStyle.Dash => "dash",
            WordUnderlineStyle.DashedHeavy => "dashedHeavy",
            WordUnderlineStyle.DashLong => "dashLong",
            WordUnderlineStyle.DashLongHeavy => "dashLongHeavy",
            WordUnderlineStyle.DotDash => "dotDash",
            WordUnderlineStyle.DashDotHeavy => "dashDotHeavy",
            WordUnderlineStyle.DotDotDash => "dotDotDash",
            WordUnderlineStyle.DashDotDotHeavy => "dashDotDotHeavy",
            WordUnderlineStyle.Wave => "wave",
            WordUnderlineStyle.WavyHeavy => "wavyHeavy",
            WordUnderlineStyle.WavyDouble => "wavyDouble",
            WordUnderlineStyle.None => "none",
            _ => throw new ArgumentOutOfRangeException(nameof(style), style, "Unsupported underline style.")
        };

        private static void ApplySpanStyles(IElement element, ref TextFormatting formatting) {
            var styleText = element.GetAttribute("style") ?? string.Empty;
            var parsed = CssStyleMapper.ParseStyles(styleText);
            WordUnderlineStyle? parsedUnderlineStyle = CssUnderlineStyle(parsed);
            var declaration = ParseInlineDeclaration(styleText);
            string exactUnderline = element.GetAttribute("data-officeimo-word-underline") ?? string.Empty;
            string exactDoubleStrike = element.GetAttribute("data-officeimo-word-double-strike") ?? string.Empty;
            var language = GetElementLanguage(element);
            if (!string.IsNullOrWhiteSpace(language)) {
                formatting.Language = language;
            }
            if (string.IsNullOrWhiteSpace(styleText) && declaration.Length == 0 && parsed.BackgroundColor == null && !parsed.Underline.HasValue && !parsed.Strike.HasValue && !parsedUnderlineStyle.HasValue && string.IsNullOrWhiteSpace(exactUnderline) && string.IsNullOrWhiteSpace(exactDoubleStrike)) {
                return;
            }

            if (Enum.TryParse(exactUnderline, ignoreCase: true, out WordUnderlineStyle wordUnderline)
                && Enum.IsDefined(typeof(WordUnderlineStyle), wordUnderline)
                && wordUnderline != WordUnderlineStyle.None) {
                formatting.Underline = true;
                formatting.UnderlineStyle = wordUnderline;
            }
            if (bool.TryParse(exactDoubleStrike, out bool doubleStrike) && doubleStrike) {
                formatting.Strike = false;
                formatting.DoubleStrike = true;
            }

            var fontShorthand = GetInlinePropertyValue(declaration, styleText, "font");
            if (!string.IsNullOrWhiteSpace(fontShorthand)) {
                ApplyFontShorthand(fontShorthand, ref formatting);
            }

            var color = NormalizeColor(GetInlinePropertyValue(declaration, styleText, "color"));
            if (color != null) {
                formatting.ColorHex = color;
            }

            var family = GetInlinePropertyValue(declaration, styleText, "font-family");
            if (!string.IsNullOrWhiteSpace(family)) {
                var resolved = ResolveFontFamily(family);
                if (!string.IsNullOrEmpty(resolved)) {
                    formatting.FontFamily = resolved;
                }
            }

            if (TryParseFontSize(GetInlinePropertyValue(declaration, styleText, "font-size"), out double size)) {
                formatting.FontSize = size;
            }

            var weight = GetInlinePropertyValue(declaration, styleText, "font-weight");
            if (!string.IsNullOrEmpty(weight)) {
                if (int.TryParse(weight, out int w)) {
                    formatting.Bold = w >= 600;
                } else if (string.Equals(weight, "bold", StringComparison.OrdinalIgnoreCase)) {
                    formatting.Bold = true;
                } else if (string.Equals(weight, "normal", StringComparison.OrdinalIgnoreCase)) {
                    formatting.Bold = false;
                }
            }

            var fontStyle = GetInlinePropertyValue(declaration, styleText, "font-style").ToLowerInvariant();
            if (fontStyle == "italic" || fontStyle == "oblique") {
                formatting.Italic = true;
            } else if (fontStyle == "normal") {
                formatting.Italic = false;
            }

            var fontVariant = GetInlinePropertyValue(declaration, styleText, "font-variant").ToLowerInvariant();
            if (fontVariant == "small-caps") {
                formatting.Caps = WordCapsStyle.SmallCaps;
            } else if (fontVariant == "normal") {
                formatting.Caps = WordCapsStyle.None;
            }

            var va = GetInlinePropertyValue(declaration, styleText, "vertical-align").ToLowerInvariant();
            if (va == "super" || va == "sup") {
                formatting.Superscript = true;
                formatting.Subscript = false;
            } else if (va == "sub") {
                formatting.Subscript = true;
                formatting.Superscript = false;
            } else if (va == "baseline") {
                formatting.Superscript = false;
                formatting.Subscript = false;
            }

            if (TryConvertToTwipAllowNegative(GetInlinePropertyRawValue(declaration, styleText, "letter-spacing"), out int ls)) {
                formatting.LetterSpacing = ls;
            }

            var transform = ParseTextTransform(GetInlinePropertyValue(declaration, styleText, "text-transform"));
            if (transform.HasValue) {
                formatting.Transform = transform.Value;
            }

            if (parsed.Underline.HasValue) {
                formatting.Underline = parsed.Underline.Value;
            }
            if (parsedUnderlineStyle.HasValue && (parsed.Underline == true || parsed.Strike != true)) {
                formatting.UnderlineStyle = parsedUnderlineStyle.Value;
            } else if (formatting.Underline == true && !formatting.UnderlineStyle.HasValue) {
                formatting.UnderlineStyle = WordUnderlineStyle.Single;
            }
            if (parsed.Strike.HasValue) {
                formatting.Strike = parsed.Strike.Value;
                if (!parsed.Strike.Value) formatting.DoubleStrike = false;
            }
            if (parsed.Strike == true && parsedUnderlineStyle == WordUnderlineStyle.Double) {
                formatting.Strike = false;
                formatting.DoubleStrike = true;
            }
            if (Enum.TryParse(exactUnderline, ignoreCase: true, out WordUnderlineStyle retainedUnderline)
                && Enum.IsDefined(typeof(WordUnderlineStyle), retainedUnderline)
                && retainedUnderline != WordUnderlineStyle.None) {
                formatting.Underline = true;
                formatting.UnderlineStyle = retainedUnderline;
            }
            if (bool.TryParse(exactDoubleStrike, out bool retainedDoubleStrike) && retainedDoubleStrike) {
                formatting.Strike = false;
                formatting.DoubleStrike = true;
            }
            if (!string.IsNullOrEmpty(parsed.BackgroundColor)) {
                double alpha = parsed.BackgroundColorAlpha ?? 1d;
                if (alpha > 0d) {
                    formatting.BackgroundColorHex = ResolveOpaqueTextBackground(
                        parsed.BackgroundColor!,
                        alpha,
                        formatting.BackgroundColorHex ?? formatting.BackgroundBackdropColorHex);
                    formatting.PreserveHighlightOverBackground = false;
                } else {
                    formatting.BackgroundColorHex = null;
                    formatting.Highlight = WordHighlightColor.None;
                    formatting.PreserveHighlightOverBackground = false;
                }
            }
            if (parsed.WhiteSpace.HasValue) {
                formatting.WhiteSpace = parsed.WhiteSpace.Value;
            }
        }

        private static void PreserveBlockBackgroundAsTextBackdrop(
            ref TextFormatting formatting,
            TextFormatting inheritedFormatting) {
            string? blockBackground = formatting.BackgroundColorHex;
            formatting.BackgroundColorHex = inheritedFormatting.BackgroundColorHex;
            formatting.BackgroundBackdropColorHex =
                blockBackground ??
                inheritedFormatting.BackgroundColorHex ??
                inheritedFormatting.BackgroundBackdropColorHex;
        }

        private static void ApplyFontShorthand(string font, ref TextFormatting formatting) {
            var tokens = TokenizeFontShorthand(font);
            if (tokens.Count == 0) {
                return;
            }

            int sizeIndex = -1;
            double? parsedSize = null;
            for (int i = 0; i < tokens.Count; i++) {
                var token = tokens[i];
                var sizeToken = token;
                var slashIndex = token.IndexOf('/');
                if (slashIndex >= 0) {
                    sizeToken = token.Substring(0, slashIndex);
                }
                if (TryParseFontSize(sizeToken, out double size)) {
                    sizeIndex = i;
                    parsedSize = size;
                    break;
                }
            }

            if (sizeIndex < 0) {
                return;
            }

            for (int i = 0; i < sizeIndex; i++) {
                var t = tokens[i].Trim().ToLowerInvariant();
                if (t == "italic" || t == "oblique") {
                    formatting.Italic = true;
                } else if (t == "small-caps") {
                    formatting.Caps = WordCapsStyle.SmallCaps;
                } else if (t == "bold" || t == "bolder") {
                    formatting.Bold = true;
                } else if (int.TryParse(t, out int weight)) {
                    formatting.Bold = weight >= 600;
                }
            }

            if (parsedSize.HasValue) {
                formatting.FontSize = parsedSize.Value;
            }

            if (sizeIndex + 1 < tokens.Count) {
                var familyText = string.Join(" ", tokens.Skip(sizeIndex + 1));
                var resolved = ResolveFontFamily(familyText);
                if (!string.IsNullOrEmpty(resolved)) {
                    formatting.FontFamily = resolved;
                }
            }
        }

        private static List<string> TokenizeFontShorthand(string font) {
            var tokens = new List<string>();
            if (string.IsNullOrWhiteSpace(font)) {
                return tokens;
            }
            var sb = new StringBuilder();
            char quote = '\0';
            foreach (var ch in font) {
                if (quote == '\0' && (ch == '"' || ch == '\'')) {
                    quote = ch;
                    sb.Append(ch);
                    continue;
                }
                if (quote != '\0' && ch == quote) {
                    quote = '\0';
                    sb.Append(ch);
                    continue;
                }
                if (char.IsWhiteSpace(ch) && quote == '\0') {
                    if (sb.Length > 0) {
                        tokens.Add(sb.ToString());
                        sb.Clear();
                    }
                } else {
                    sb.Append(ch);
                }
            }
            if (sb.Length > 0) {
                tokens.Add(sb.ToString());
            }
            return tokens;
        }

        private static bool TryParseHtmlFontSize(string? value, out double size) {
            size = 0;
            if (TryParseFontSize(value, out size)) {
                return true;
            }
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numeric)) {
                size = numeric switch {
                    1 => 8,
                    2 => 10,
                    3 => 12,
                    4 => 14,
                    5 => 18,
                    6 => 24,
                    7 => 36,
                    _ => 0
                };
                return size > 0;
            }
            return false;
        }

        private static void ApplyFontStyles(IElement element, ref TextFormatting formatting) {
            ApplySpanStyles(element, ref formatting);

            var colorAttr = NormalizeColor(element.GetAttribute("color"));
            if (colorAttr != null) {
                formatting.ColorHex = colorAttr;
            }

            if (TryParseHtmlFontSize(element.GetAttribute("size"), out double size)) {
                formatting.FontSize = size;
            }
        }

        private string MergeStyles(string? parentStyle, IElement childElement) {
            var parent = ParseInlineDeclaration(parentStyle);
            var child = ParseInlineDeclaration(childElement.GetAttribute("style"));
            Dictionary<string, (string Value, Priority Specificity, bool Important, int Order)> direct =
                CollectCssDeclarations(childElement, inheritedOnly: false);
            if (_injectedInheritedCssProperties.TryGetValue(childElement, out HashSet<string>? existingInjected)) {
                foreach (string propertyName in existingInjected) direct.Remove(propertyName);
            }
            foreach (var prop in parent) {
                if (IsPageBreakProperty(prop.Name) ||
                    IsContainerBoxProperty(prop.Name) ||
                    prop.Name.Equals("direction", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }
                if (!direct.ContainsKey(prop.Name) && string.IsNullOrEmpty(child.GetPropertyValue(prop.Name))) {
                    child.SetProperty(prop.Name, prop.Value);
                    if (!_injectedInheritedCssProperties.TryGetValue(childElement, out HashSet<string>? injected)) {
                        injected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        _injectedInheritedCssProperties[childElement] = injected;
                    }
                    injected.Add(prop.Name);
                }
            }
            return child.CssText;
        }

        private static bool IsContainerBoxProperty(string propertyName) =>
            propertyName.Equals("background", StringComparison.OrdinalIgnoreCase) ||
            propertyName.Equals("background-color", StringComparison.OrdinalIgnoreCase) ||
            propertyName.StartsWith("border", StringComparison.OrdinalIgnoreCase) ||
            propertyName.StartsWith("margin", StringComparison.OrdinalIgnoreCase) ||
            propertyName.StartsWith("padding", StringComparison.OrdinalIgnoreCase);

        private static bool TryParseHsl(string text, out byte r, out byte g, out byte b) {
            r = g = b = 0;
            int start = text.IndexOf('(');
            int end = text.LastIndexOf(')');
            if (start < 0 || end <= start) {
                return false;
            }
            var content = text.Substring(start + 1, end - start - 1);
            var slashIndex = content.IndexOf('/');
            if (slashIndex >= 0) {
                content = content.Substring(0, slashIndex);
            }
            var parts = content.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 3) {
                return false;
            }
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(parts[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double h)) {
                return false;
            }
            if (!TryParsePercent(parts[1], out var s) || !TryParsePercent(parts[2], out var l)) {
                return false;
            }
            return HslToRgb(h, s, l, out r, out g, out b);
        }

        private static bool TryParsePercent(string text, out double value) {
            value = 0;
            var t = text.Trim();
            if (t.EndsWith("%", StringComparison.Ordinal)) {
                t = t.Substring(0, t.Length - 1);
            }
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)) {
                return false;
            }
            value = parsed / 100d;
            return true;
        }

        private static bool HslToRgb(double h, double s, double l, out byte r, out byte g, out byte b) {
            r = g = b = 0;
            h = h % 360;
            if (h < 0) h += 360;
            s = s < 0 ? 0 : s > 1 ? 1 : s;
            l = l < 0 ? 0 : l > 1 ? 1 : l;

            double c = (1 - Math.Abs(2 * l - 1)) * s;
            double x = c * (1 - Math.Abs((h / 60d) % 2 - 1));
            double m = l - c / 2;

            double r1, g1, b1;
            if (h < 60) {
                r1 = c; g1 = x; b1 = 0;
            } else if (h < 120) {
                r1 = x; g1 = c; b1 = 0;
            } else if (h < 180) {
                r1 = 0; g1 = c; b1 = x;
            } else if (h < 240) {
                r1 = 0; g1 = x; b1 = c;
            } else if (h < 300) {
                r1 = x; g1 = 0; b1 = c;
            } else {
                r1 = c; g1 = 0; b1 = x;
            }

            r = (byte)Math.Round((r1 + m) * 255);
            g = (byte)Math.Round((g1 + m) * 255);
            b = (byte)Math.Round((b1 + m) * 255);
            return true;
        }

    }
}
