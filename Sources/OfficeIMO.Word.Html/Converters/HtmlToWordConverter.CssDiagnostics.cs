using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private static readonly HashSet<string> _supportedCssDiagnosticProperties = new(StringComparer.OrdinalIgnoreCase) {
            "background-color",
            "border",
            "border-collapse",
            "border-spacing",
            "break-after",
            "break-before",
            "color",
            "direction",
            "float",
            "font",
            "font-family",
            "font-size",
            "font-style",
            "font-variant",
            "font-weight",
            "height",
            "letter-spacing",
            "line-height",
            "list-style",
            "list-style-type",
            "page-break-after",
            "page-break-before",
            "text-align",
            "text-decoration",
            "text-decoration-line",
            "text-decoration-style",
            "text-indent",
            "text-transform",
            "vertical-align",
            "white-space",
            "width",
        };

        private static readonly HashSet<string> _blockSpacingCssDiagnosticProperties = new(StringComparer.OrdinalIgnoreCase) {
            "margin",
            "margin-bottom",
            "margin-block",
            "margin-block-end",
            "margin-block-start",
            "margin-inline",
            "margin-inline-end",
            "margin-inline-start",
            "margin-left",
            "margin-right",
            "margin-top",
            "padding",
            "padding-bottom",
            "padding-block",
            "padding-block-end",
            "padding-block-start",
            "padding-inline",
            "padding-inline-end",
            "padding-inline-start",
            "padding-left",
            "padding-right",
            "padding-top",
        };

        private static readonly HashSet<string> _tableSpacingCssDiagnosticProperties = new(StringComparer.OrdinalIgnoreCase) {
            "margin",
            "margin-left",
            "margin-right",
            "padding",
            "padding-bottom",
            "padding-left",
            "padding-right",
            "padding-top",
        };

        private void ReportUnsupportedInlineCssDiagnostics(IElement element, ISet<string>? admittedCustomProperties = null) {
            var style = element.GetAttribute("style");
            if (string.IsNullOrWhiteSpace(style)) {
                return;
            }

            var declarations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var rawPropertyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var importantPropertyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var pair in ParseCssDeclarationPairs(style!)) {
                rawPropertyNames.Add(pair.Key);
                // The canonical cascade consumes admitted variable definitions; their
                // resolved uses still pass through the normal declaration diagnostics.
                if (pair.Key.StartsWith("--", StringComparison.Ordinal) && admittedCustomProperties?.Contains(pair.Key) == true) continue;
                // Check the declaration that wins, as import applies it: an important one over a later normal one,
                // and a valid one over a later invalid one.
                bool valid = IsValidCssDiagnosticCandidate(pair.Key, NormalizeCssDiagnosticValue(pair.Value));
                if (!valid && declarations.ContainsKey(pair.Key)) continue;
                bool important = valid && pair.Value.IndexOf("!important", StringComparison.OrdinalIgnoreCase) >= 0;
                if (!important && importantPropertyNames.Contains(pair.Key)) continue;
                if (important) importantPropertyNames.Add(pair.Key);
                declarations[pair.Key] = pair.Value;
            }

            var hasRawFontShorthand = rawPropertyNames.Contains("font");
            bool isTable = element.TagName.Equals("table", StringComparison.OrdinalIgnoreCase);
            bool hasRawTableMarginShorthand = isTable && rawPropertyNames.Contains("margin");
            bool hasRawTablePaddingShorthand = isTable && rawPropertyNames.Contains("padding");
            foreach (var property in ParseInlineDeclaration(style)) {
                if (rawPropertyNames.Contains(property.Name)) {
                    continue;
                }
                if (hasRawFontShorthand && property.Name.StartsWith("font-", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }
                if (property.Name.StartsWith("border-", StringComparison.OrdinalIgnoreCase) &&
                    (rawPropertyNames.Contains("border") || rawPropertyNames.Any(name => IsSupportedBorderSideShorthand(name) &&
                        property.Name.StartsWith(name + "-", StringComparison.OrdinalIgnoreCase)))) {
                    continue;
                }
                if (hasRawTableMarginShorthand && property.Name.StartsWith("margin-", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }
                if (hasRawTablePaddingShorthand && property.Name.StartsWith("padding-", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                declarations[property.Name] = property.Value;
            }

            ReportUnsupportedCssDiagnostics(element, declarations);
        }

        private void ReportUnsupportedCssDiagnostics(IElement element, IEnumerable<string> propertyNames) {
            var declarations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var propertyName in propertyNames) {
                if (!string.IsNullOrWhiteSpace(propertyName)) {
                    declarations[propertyName] = string.Empty;
                }
            }

            ReportUnsupportedCssDiagnostics(element, declarations);
        }

        private void ReportUnsupportedCssDiagnostics(IElement element, IReadOnlyDictionary<string, string> declarations) {
            foreach (var pair in declarations) {
                var propertyName = pair.Key;
                if (string.IsNullOrWhiteSpace(propertyName)) {
                    continue;
                }
                if (_injectedInheritedCssProperties.TryGetValue(element, out HashSet<string>? injected) && injected.Contains(propertyName)) {
                    continue;
                }

                var elementName = element.TagName.ToLowerInvariant();
                if (!IsSupportedCssDiagnosticProperty(element, elementName, propertyName, declarations)) {
                    AddUnsupportedCssDiagnostic(
                        "unsupported-css-declaration",
                        "CSS declaration is not currently mapped to Word output.",
                        $"{elementName}:{propertyName}");
                    continue;
                }

                if (TryGetUnsupportedCssValueReason(elementName, propertyName, pair.Value, out var reason)) {
                    AddUnsupportedCssDiagnostic(
                        "unsupported-css-value",
                        "CSS declaration value is not currently mapped to Word output.",
                        $"{elementName}:{propertyName}",
                        reason);
                }
            }
        }

        private static bool IsSupportedCssDiagnosticProperty(IElement element, string elementName, string propertyName, IReadOnlyDictionary<string, string> declarations) {
            // display:block is a picture's top-and-bottom wrapping (other values are checked with the value),
            // and a floating or block picture's margins are its wrap distances.
            if (elementName == "img") {
                if (propertyName.Equals("display", StringComparison.OrdinalIgnoreCase)) return true;
                if (IsPhysicalMarginProperty(propertyName)) return IsWrappedPicture(element, declarations);
            }

            if (_blockSpacingCssDiagnosticProperties.Contains(propertyName)) {
                return IsBlockSpacingElement(elementName) ||
                       IsTableCellElement(elementName) && propertyName.StartsWith("padding", StringComparison.OrdinalIgnoreCase) ||
                       elementName.Equals("body", StringComparison.OrdinalIgnoreCase) &&
                       IsPhysicalBlockSpacingProperty(propertyName) ||
                       elementName.Equals("table", StringComparison.OrdinalIgnoreCase) &&
                       _tableSpacingCssDiagnosticProperties.Contains(propertyName);
            }

            if (propertyName.Equals("border-collapse", StringComparison.OrdinalIgnoreCase) ||
                propertyName.Equals("border-spacing", StringComparison.OrdinalIgnoreCase)) {
                return elementName.Equals("table", StringComparison.OrdinalIgnoreCase);
            }

            if (propertyName.Equals("border", StringComparison.OrdinalIgnoreCase) ||
                IsSupportedBorderSideShorthand(propertyName)) {
                return IsMappedBorderElement(elementName);
            }

            // The page box an exported Word section draws: its sizing, named print page and the anchor
            // for its page borders, and the page-border box itself. The section metadata carries the page.
            if (IsExportedSectionPageBoxProperty(element, propertyName) || IsExportedPageBorderProperty(element, propertyName)) return true;
            switch (propertyName.ToLowerInvariant()) {
                case "float":
                    return elementName == "img" || IsBlockSpacingElement(elementName);
                case "width":
                    return elementName is "img" or "table" or "td" or "th" or "col" ||
                           IsExportedSectionDimension(element, "data-page-width-twips");
                case "height":
                    // A table row's height is Word's at-least row height.
                    return elementName is "img" or "tr" ||
                           IsExportedSectionDimension(element, "data-page-height-twips");
                case "min-height":
                    // A Word section exported to HTML is at least a page tall and grows with its content.
                    return IsExportedSectionDimension(element, "data-page-height-twips");
                case "max-width":
                case "field-sizing":
                    // Word draws a content control as wide as its text and keeps it within its line,
                    // as field-sizing:content and max-width:100% do for the text box or text area
                    // that stands for one. Other values are checked as values.
                    return elementName is "input" or "textarea";
                case "list-style":
                case "list-style-type":
                    return elementName is "ol" or "ul" or "li";
                case "break-before":
                case "break-after":
                case "page-break-before":
                case "page-break-after":
                case "text-indent":
                    return IsBlockSpacingElement(elementName);
                case "line-height":
                    return elementName is "html" or "body" || IsBlockSpacingElement(elementName);
                case "writing-mode":
                    // A table cell's text direction.
                    return IsTableCellElement(elementName);
                case "box-sizing":
                    // A Word cell's width takes in its margins, as a border box's takes in its padding, and import
                    // reads a cell's width that way.
                    return IsTableCellElement(elementName) &&
                           declarations.TryGetValue(propertyName, out string? sizing) &&
                           NormalizeCssDiagnosticValue(sizing).Equals("border-box", StringComparison.OrdinalIgnoreCase);
                case "text-align":
                    return elementName == "body" || IsBlockSpacingElement(elementName) || IsTableCellElement(elementName);
            }

            return _supportedCssDiagnosticProperties.Contains(propertyName) ||
                   (IsBlockFrameElement(elementName) && TryGetBlockBorderLonghand(propertyName, out _, out _));
        }

        // The page-border box carries its borders, which import maps, and its placement over the page,
        // which the section metadata replaces. Anything else on it is checked like any other declaration.
        private static readonly HashSet<string> PageBorderBoxProperties = new(StringComparer.OrdinalIgnoreCase) {
            "position", "pointer-events", "top", "right", "bottom", "left",
            "border-top", "border-right", "border-bottom", "border-left"
        };

        private static bool IsExportedPageBorderProperty(IElement element, string propertyName) =>
            PageBorderBoxProperties.Contains(propertyName) && IsExportedPageBorders(element);

        private static bool IsExportedSectionPageBoxProperty(IElement element, string propertyName) =>
            (propertyName.Equals("box-sizing", StringComparison.OrdinalIgnoreCase) ||
             propertyName.Equals("page", StringComparison.OrdinalIgnoreCase) ||
             propertyName.Equals("position", StringComparison.OrdinalIgnoreCase)) &&
            element.TagName.Equals("section", StringComparison.OrdinalIgnoreCase) &&
            IsExportedWordSectionElement(element);

        private static bool IsExportedSectionDimension(IElement element, string metadataAttribute) =>
            element.TagName.Equals("section", StringComparison.OrdinalIgnoreCase) &&
            IsExportedWordSectionElement(element) &&
            !string.IsNullOrWhiteSpace(element.GetAttribute(metadataAttribute));

        private static bool IsMappedBorderElement(string elementName) =>
            IsBlockFrameElement(elementName) ||
            elementName is "table" or "tr" or "td" or "th";

        private void AddUnsupportedCssDiagnostic(string code, string message, string source, string? detail = null) {
            if (_options.UnsupportedCssHandling == WordHtmlUnsupportedCssHandling.Ignore) {
                return;
            }

            var key = $"{code}|{source}|{detail}";
            if (!_unsupportedCssDiagnosticKeys.Add(key)) {
                return;
            }

            if (_options.UnsupportedCssHandling == WordHtmlUnsupportedCssHandling.Error) {
                var exception = new HtmlUnsupportedCssException(code, message, source, detail);
                AddDiagnostic(_options, code, message, source, exception, OfficeDiagnosticSeverity.Error);
                throw exception;
            }

            AddDiagnostic(_options, code, message, source, detail == null ? null : new HtmlUnsupportedCssException(code, message, source, detail), lossKind: OfficeConversionLossKind.Approximation);
        }

        private static bool TryGetUnsupportedCssValueReason(string elementName, string propertyName, string? rawValue, out string reason) {
            reason = string.Empty;
            var value = NormalizeCssDiagnosticValue(rawValue);
            if (string.IsNullOrWhiteSpace(value) || IsCssGlobalKeyword(value)) {
                return false;
            }

            var lower = value.ToLowerInvariant();
            switch (propertyName.ToLowerInvariant()) {
                case "writing-mode":
                    // sideways-rl has no Word direction of its own and is read as vertical-rl.
                    if (lower is "horizontal-tb" or "vertical-rl" or "vertical-lr" or "sideways-lr") {
                        return false;
                    }
                    reason = $"Unsupported writing-mode value '{value}'.";
                    return true;
                case "display" when elementName == "img":
                    // A picture is in the line, or on a line of its own as top-and-bottom wrapping.
                    if (lower is "inline" or "block") {
                        return false;
                    }
                    reason = $"Unsupported display value '{value}' on a picture.";
                    return true;
                case "max-width":
                    if (lower is "100%" or "none") {
                        return false;
                    }
                    reason = $"Unsupported max-width value '{value}'.";
                    return true;
                case "field-sizing":
                    if (lower == "content") {
                        return false;
                    }
                    reason = $"Unsupported field-sizing value '{value}'.";
                    return true;
                case "color":
                    return TryUnsupportedColorValue(value, "color", out reason);
                case "background-color":
                    if (lower == "transparent") {
                        return false;
                    }
                    return TryUnsupportedColorValue(value, "background color", out reason);
                case "font":
                    if (!IsSupportedFontShorthand(value)) {
                        reason = $"Unsupported font value '{value}'.";
                        return true;
                    }
                    return false;
                case "font-size":
                    if (!TryParseFontSize(value, out _)) {
                        reason = $"Unsupported font-size value '{value}'.";
                        return true;
                    }
                    return false;
                case "font-weight":
                    if (lower == "normal" || lower == "bold" || int.TryParse(lower, out _)) {
                        return false;
                    }
                    reason = $"Unsupported font-weight value '{value}'.";
                    return true;
                case "font-style":
                    if (lower is "normal" or "italic" or "oblique") {
                        return false;
                    }
                    reason = $"Unsupported font-style value '{value}'.";
                    return true;
                case "font-variant":
                    if (lower is "normal" or "small-caps") {
                        return false;
                    }
                    reason = $"Unsupported font-variant value '{value}'.";
                    return true;
                case "line-height":
                    if (!TryParseSupportedLineHeight(value)) {
                        reason = $"Unsupported line-height value '{value}'.";
                        return true;
                    }
                    return false;
                case "text-align":
                    if (lower is "left" or "right" or "center" or "justify" or "start" or "end"
                        or "-webkit-left" or "-webkit-right" or "-webkit-center" or "-moz-left" or "-moz-right" or "-moz-center") {
                        return false;
                    }
                    reason = lower == "justify-all"
                        ? "text-align 'justify-all' was mapped to justified alignment; Word keeps the last line of the paragraph at start."
                        : $"Unsupported text-align value '{value}'.";
                    return true;
                case "text-decoration":
                    if (TryGetUnsupportedTextDecorationReason(value, "text-decoration", out reason)) {
                        return true;
                    }
                    return false;
                case "text-decoration-line":
                    if (TryGetUnsupportedTextDecorationLineReason(value, "text-decoration-line", out reason)) {
                        return true;
                    }
                    return false;
                case "text-decoration-style":
                    if (!IsSupportedTextDecorationStyle(lower)) {
                        reason = $"Unsupported text-decoration-style value '{value}'.";
                        return true;
                    }
                    return false;
                case "direction":
                    if (lower is "ltr" or "rtl") {
                        return false;
                    }
                    reason = $"Unsupported direction value '{value}'.";
                    return true;
                case "text-transform":
                    if (lower is "none" or "uppercase" or "lowercase" or "capitalize") {
                        return false;
                    }
                    reason = $"Unsupported text-transform value '{value}'.";
                    return true;
                case "vertical-align":
                    if (IsTableCellElement(elementName) && lower is "top" or "middle" or "center" or "bottom") {
                        return false;
                    }
                    if (lower is "baseline" or "super" or "sup" or "sub") {
                        return false;
                    }
                    reason = $"Unsupported vertical-align value '{value}'.";
                    return true;
                case "white-space":
                    if (lower is "normal" or "pre" or "pre-wrap" or "nowrap") {
                        return false;
                    }
                    reason = $"Unsupported white-space value '{value}'.";
                    return true;
                case "list-style":
                    if (ExtractListStyleToken(value) == null) {
                        reason = $"Unsupported list-style value '{value}'.";
                        return true;
                    }
                    return false;
                case "list-style-type":
                    if (NormalizeListStyleToken(value) == null) {
                        reason = $"Unsupported list-style-type value '{value}'.";
                        return true;
                    }
                    return false;
                case "break-before":
                case "break-after":
                    if (lower is "auto" or "avoid" or "page" or "always" or "left" or "right" or "recto" or "verso") {
                        return false;
                    }
                    reason = $"Unsupported {propertyName} value '{value}'.";
                    return true;
                case "page-break-before":
                case "page-break-after":
                    if (lower is "auto" or "avoid" or "always" or "left" or "right") {
                        return false;
                    }
                    reason = $"Unsupported {propertyName} value '{value}'.";
                    return true;
                case "float":
                    if (lower is "none" or "left" or "right") {
                        return false;
                    }
                    reason = $"Unsupported float value '{value}'.";
                    return true;
                case "border":
                case "border-left":
                case "border-right":
                case "border-top":
                case "border-bottom":
                    if (!TryParseBorder(value, out _, out _, out _)) {
                        reason = $"Unsupported {propertyName} value '{value}'.";
                        return true;
                    }
                    return false;
                case "border-collapse":
                    if (lower is "collapse" or "separate") {
                        return false;
                    }
                    reason = $"Unsupported border-collapse value '{value}'.";
                    return true;
                case "border-spacing":
                    if (!IsSupportedBorderSpacingValue(value)) {
                        reason = $"Unsupported border-spacing value '{value}'.";
                        return true;
                    }
                    return false;
                case "letter-spacing":
                case "text-indent":
                    if (!IsSupportedCssLength(value, allowNegative: true, allowPercent: false, allowAuto: false)) {
                        reason = $"Unsupported {propertyName} value '{value}'.";
                        return true;
                    }
                return false;
            }

            if (IsBlockFrameElement(elementName) &&
                TryGetBlockBorderLonghand(propertyName, out _, out string borderComponent)) {
                bool supported = borderComponent switch {
                    "style" => TryParseBlockBorderStyle(value, out _),
                    "width" => TryParseBlockBorderWidth(value, out _),
                    "color" => NormalizeColor(value) != null,
                    _ => false,
                };
                if (!supported) {
                    reason = $"Unsupported {propertyName} value '{value}'.";
                    return true;
                }
                return false;
            }

            if (propertyName.StartsWith("margin", StringComparison.OrdinalIgnoreCase) ||
                propertyName.StartsWith("padding", StringComparison.OrdinalIgnoreCase)) {
                if (HasNegativeBlockMargin(propertyName, value)) {
                    reason = $"Unsupported {propertyName} value '{value}': negative vertical margins cannot be represented in Word paragraph spacing.";
                    return true;
                }
                if (!IsSupportedBoxLengthList(value, allowAuto: propertyName.StartsWith("margin", StringComparison.OrdinalIgnoreCase))) {
                    reason = $"Unsupported {propertyName} value '{value}'.";
                    return true;
                }
                return false;
            }

            if (propertyName.Equals("width", StringComparison.OrdinalIgnoreCase) ||
                propertyName.Equals("height", StringComparison.OrdinalIgnoreCase) ||
                propertyName.Equals("min-height", StringComparison.OrdinalIgnoreCase)) {
                if (!IsSupportedCssLength(value, allowNegative: false, allowPercent: propertyName.Equals("width", StringComparison.OrdinalIgnoreCase), allowAuto: true)) {
                    reason = $"Unsupported {propertyName} value '{value}'.";
                    return true;
                }
            }

            return false;
        }

        private static bool IsValidCssDiagnosticCandidate(string propertyName, string value) =>
            propertyName.ToLowerInvariant() switch {
                "writing-mode" => IsValidCssWritingMode(value),
                "height" => IsValidCssRowHeight(value),
                _ => true,
            };

        private static bool IsValidCssWritingMode(string value) =>
            NormalizeCssDiagnosticValue(value).ToLowerInvariant() is
                "horizontal-tb" or "vertical-rl" or "vertical-lr" or "sideways-rl" or "sideways-lr";

        private static bool IsValidCssRowHeight(string value) {
            string normalized = NormalizeCssDiagnosticValue(value);
            if (normalized.Equals("auto", StringComparison.OrdinalIgnoreCase)) return true;
            return TryConvertToTwipAllowNegative(ParseInlineDeclaration($"height:{normalized}").GetProperty("height")?.RawValue, out int twips) &&
                twips >= 0;
        }

        private static bool IsTableCellElement(string elementName) =>
            elementName.Equals("td", StringComparison.OrdinalIgnoreCase) ||
            elementName.Equals("th", StringComparison.OrdinalIgnoreCase);

        private static bool IsSupportedBorderSpacingValue(string value) {
            var tokens = value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length is < 1 or > 2) {
                return false;
            }

            foreach (var token in tokens) {
                if (!IsSupportedCssLength(token, allowNegative: false, allowPercent: false, allowAuto: false)) {
                    return false;
                }
            }

            return true;
        }

        private static bool IsSupportedFontShorthand(string value) {
            var tokens = TokenizeFontShorthand(value);
            if (tokens.Count == 0) {
                return false;
            }

            int sizeIndex = -1;
            for (int i = 0; i < tokens.Count; i++) {
                var token = tokens[i];
                if (token.IndexOf('/') >= 0) {
                    return false;
                }

                if (TryParseFontSize(token, out _)) {
                    sizeIndex = i;
                    break;
                }
            }

            if (sizeIndex < 0 || sizeIndex + 1 >= tokens.Count) {
                return false;
            }

            for (int i = 0; i < sizeIndex; i++) {
                var token = tokens[i].Trim().ToLowerInvariant();
                if (token is "normal" or "italic" or "oblique" or "small-caps" or "bold" or "bolder" or "lighter") {
                    continue;
                }
                if (int.TryParse(token, out _)) {
                    continue;
                }

                return false;
            }

            return true;
        }

        private static bool IsSupportedBorderSideShorthand(string propertyName) =>
            propertyName.Equals("border-left", StringComparison.OrdinalIgnoreCase) ||
            propertyName.Equals("border-right", StringComparison.OrdinalIgnoreCase) ||
            propertyName.Equals("border-top", StringComparison.OrdinalIgnoreCase) ||
            propertyName.Equals("border-bottom", StringComparison.OrdinalIgnoreCase);

        private static bool IsBlockFrameElement(string elementName) =>
            elementName is "p" or "div" or "address" or "dl" or "dt" or "dd" or "blockquote" or
                "section" or "article" or "aside" or "nav" or "header" or "footer" or "main" or
                "h1" or "h2" or "h3" or "h4" or "h5" or "h6";

        private static bool IsBlockSpacingElement(string elementName) =>
            IsBlockFrameElement(elementName) ||
            elementName is "li" or "caption" or "figcaption";

        // The declarations being checked are the element's effective ones, including those a stylesheet class
        // supplies before they are written to its style; the inline style covers the name-only path.
        private static bool IsWrappedPicture(IElement picture, IReadOnlyDictionary<string, string> declarations) {
            string? style = picture.GetAttribute("style");
            return IsWrapping(declarations.TryGetValue("float", out string? floatValue) ? floatValue : null,
                       declarations.TryGetValue("display", out string? display) ? display : null) ||
                   IsWrapping(TryGetInlineProperty(style, "float", out string inlineFloat) ? inlineFloat : null,
                       TryGetInlineProperty(style, "display", out string inlineDisplay) ? inlineDisplay : null);

            static bool IsWrapping(string? floatValue, string? display) =>
                NormalizeCssDiagnosticValue(floatValue).ToLowerInvariant() is "left" or "right" ||
                NormalizeCssDiagnosticValue(display).Equals("block", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsPhysicalMarginProperty(string propertyName) =>
            propertyName is "margin" or "margin-top" or "margin-right" or "margin-bottom" or "margin-left";

        private static bool IsPhysicalBlockSpacingProperty(string propertyName) =>
            propertyName is "margin" or "margin-top" or "margin-right" or "margin-bottom" or "margin-left" or
                "padding" or "padding-top" or "padding-right" or "padding-bottom" or "padding-left";

        private static bool TryUnsupportedColorValue(string value, string label, out string reason) {
            reason = string.Empty;
            if (value.Equals("transparent", StringComparison.OrdinalIgnoreCase) ||
                value.Equals("currentColor", StringComparison.OrdinalIgnoreCase)) {
                reason = $"Unsupported {label} value '{value}'.";
                return true;
            }

            if (NormalizeColor(value) != null) {
                return false;
            }

            reason = $"Unsupported {label} value '{value}'.";
            return true;
        }

        private static bool TryParseSupportedLineHeight(string value) {
            var lower = value.Trim().ToLowerInvariant();
            if (lower == "normal") {
                return true;
            }

            var parsed = CssStyleMapper.ParseStyles($"line-height:{value}");
            return parsed.LineHeight.HasValue;
        }

        private static bool TryGetUnsupportedTextDecorationReason(string value, string propertyName, out string reason) {
            reason = string.Empty;
            var tokens = value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0) {
                return false;
            }

            foreach (var token in tokens) {
                var lower = token.Trim().ToLowerInvariant();
                if (IsSupportedTextDecorationLine(lower) || IsSupportedTextDecorationStyle(lower)) {
                    continue;
                }

                if (NormalizeColor(token) != null ||
                    lower is "currentcolor" or "transparent") {
                    reason = $"Unsupported {propertyName} color token '{token}' in value '{value}'.";
                    return true;
                }

                reason = $"Unsupported {propertyName} token '{token}' in value '{value}'.";
                return true;
            }

            return false;
        }

        private static bool TryGetUnsupportedTextDecorationLineReason(string value, string propertyName, out string reason) {
            reason = string.Empty;
            foreach (var token in value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
                var lower = token.Trim().ToLowerInvariant();
                if (IsSupportedTextDecorationLine(lower)) {
                    continue;
                }

                reason = $"Unsupported {propertyName} token '{token}' in value '{value}'.";
                return true;
            }

            return false;
        }

        private static bool IsSupportedTextDecorationLine(string value) =>
            value is "none" or "underline" or "line-through";

        private static bool IsSupportedTextDecorationStyle(string value) =>
            value is "solid" or "double" or "dotted" or "dashed" or "wavy";

        private static bool IsSupportedBoxLengthList(string value, bool allowAuto) {
            var tokens = value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0 || tokens.Length > 4) {
                return false;
            }

            foreach (var token in tokens) {
                if (!IsSupportedCssLength(token, allowNegative: true, allowPercent: false, allowAuto: allowAuto)) {
                    return false;
                }
            }

            return true;
        }

        private static bool HasNegativeBlockMargin(string propertyName, string value) {
            string normalizedProperty = propertyName.ToLowerInvariant();
            string[] tokens = value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0) {
                return false;
            }

            if (normalizedProperty is "margin-top" or "margin-bottom" or
                "margin-block" or "margin-block-start" or "margin-block-end") {
                return tokens.Any(IsNegativeCssLengthLiteral);
            }

            if (normalizedProperty != "margin" || tokens.Length > 4) {
                return false;
            }

            return tokens.Length switch {
                1 => IsNegativeCssLengthLiteral(tokens[0]),
                2 => IsNegativeCssLengthLiteral(tokens[0]),
                3 => IsNegativeCssLengthLiteral(tokens[0]) || IsNegativeCssLengthLiteral(tokens[2]),
                4 => IsNegativeCssLengthLiteral(tokens[0]) || IsNegativeCssLengthLiteral(tokens[2]),
                _ => false,
            };
        }

        private static bool IsNegativeCssLengthLiteral(string value) {
            string lower = value.Trim().ToLowerInvariant();
            string[] units = { "rem", "px", "pt", "em", "cm", "mm", "in", "pc", "q" };
            foreach (string unit in units) {
                if (!lower.EndsWith(unit, StringComparison.Ordinal)) {
                    continue;
                }

                return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(lower.Substring(0, lower.Length - unit.Length), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double number) && number < 0;
            }

            return false;
        }

        private static bool IsSupportedCssLength(string value, bool allowNegative, bool allowPercent, bool allowAuto) {
            var lower = value.Trim().ToLowerInvariant();
            if (allowAuto && lower == "auto") {
                return true;
            }

            if (IsCssZeroLength(lower)) {
                return true;
            }

            if (allowPercent && lower.EndsWith("%", StringComparison.Ordinal) &&
                OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(lower.Substring(0, lower.Length - 1), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double percent)) {
                return percent >= 0;
            }

            var declaration = ParseInlineDeclaration($"margin-left:{value}");
            var raw = declaration.GetProperty("margin-left")?.RawValue;
            if (allowNegative ? TryConvertToTwipAllowNegative(raw, out _) : TryConvertToTwip(raw, out _)) {
                return true;
            }

            return IsSupportedCssLengthLiteral(lower, allowNegative);
        }

        private static bool IsSupportedCssLengthLiteral(string value, bool allowNegative) {
            string[] units = { "rem", "px", "pt", "em", "cm", "mm", "in", "pc", "q" };
            foreach (var unit in units) {
                if (!value.EndsWith(unit, StringComparison.Ordinal)) {
                    continue;
                }

                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Substring(0, value.Length - unit.Length), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double number)) {
                    return false;
                }

                return allowNegative || number >= 0;
            }

            return false;
        }

        private static bool IsCssZeroLength(string value) {
            if (value == "0") {
                return true;
            }

            string[] units = { "rem", "px", "pt", "em", "cm", "mm", "in", "pc", "q" };
            foreach (var unit in units) {
                if (value.EndsWith(unit, StringComparison.Ordinal) &&
                    OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Substring(0, value.Length - unit.Length), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double number)) {
                    return number == 0;
                }
            }

            return false;
        }

        private static bool IsCssGlobalKeyword(string value) {
            var lower = value.Trim().ToLowerInvariant();
            return lower is "inherit" or "initial" or "unset" or "revert" or "revert-layer";
        }

        private static string NormalizeCssDiagnosticValue(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return string.Empty;
            }

            var normalized = value!.Trim();
            var importantIndex = normalized.IndexOf("!important", StringComparison.OrdinalIgnoreCase);
            if (importantIndex >= 0) {
                normalized = normalized.Substring(0, importantIndex).Trim();
            }

            return normalized;
        }

        private static IEnumerable<KeyValuePair<string, string>> ParseCssDeclarationPairs(string style) {
            foreach (var part in style.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                var pieces = part.Split(new[] { ':' }, 2);
                if (pieces.Length == 2) {
                    var name = pieces[0].Trim();
                    if (!string.IsNullOrWhiteSpace(name)) {
                        yield return new KeyValuePair<string, string>(name, pieces[1].Trim());
                    }
                }
            }
        }
    }
}
