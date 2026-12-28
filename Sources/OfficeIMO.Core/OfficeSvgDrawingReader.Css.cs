using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumSvgCssRules = 4096;
    private const int MaximumSvgCssDeclarations = 32768;
    private const int MaximumSvgCssSelectorLength = 1024;
    private const int MaximumSvgCssNesting = 4;
    private const long MaximumSvgCssMatchWork = 2_000_000L;
    private const long MaximumSvgComputedCssCharacters = 16L * 1024L * 1024L;

    private static bool ApplySvgStylesheets(XElement root, OfficeFontFaceCollection fonts, ref int unsupported,
        System.Threading.CancellationToken cancellationToken = default, bool requireCompleteCss = false,
        double mediaWidth = double.NaN, double mediaHeight = double.NaN, SvgFontBudget? fontBudget = null, bool contained = false) {
        var rules = new List<SvgCssRule>();
        var fontImports = new SvgEmbeddedFontImports(fonts, cancellationToken, fontBudget, contained);
        var media = new SvgCssMedia(mediaWidth, mediaHeight);
        int declarations = 0;
        bool complete = true;
        XNamespace svgNamespace = root.Name.Namespace;
        XElement selectorRoot = new XElement(root);
        foreach (XElement style in selectorRoot.DescendantsAndSelf().Where(element =>
                     (IsNativeSvgElement(element, svgNamespace) || element.Name.NamespaceName == SvgHtmlNamespace) &&
                     element.Name.LocalName.Equals("style", StringComparison.Ordinal))) {
            cancellationToken.ThrowIfCancellationRequested();
            if (style.Attribute("media")?.Value is string query && MatchesSvgMediaQuery(query, media) == false) {
                complete = false;
                continue;
            }
            if (!IsSupportedSvgStylesheetElement(style, media)) {
                unsupported++;
                complete = false;
                continue;
            }
            if (rules.Count >= MaximumSvgCssRules || declarations >= MaximumSvgCssDeclarations) {
                unsupported++;
                complete = false;
                break;
            }
            if (HasSvgCssCommentInsideUnquotedUrl(style.Value)) {
                unsupported++;
                complete = false;
                continue;
            }
            if (!ParseSvgCssRules(RemoveSvgCssComments(style.Value), rules, fontImports, media, ref declarations, ref unsupported)) {
                complete = false;
            }
        }
        IReadOnlyList<SvgCssRule> authoredRules = rules;
        // The computed styles written below can change the stops of a gradient.
        var validationPaintServers = new SvgPaintServerRegistry(SvgDefinitionRegistry.Create(root), stopsCanChange: true);
        var validatedRules = new List<SvgCssRule>(rules.Count);
        foreach (SvgCssRule rule in rules) {
            var validDeclarations = new List<SvgCssDeclaration>(rule.Declarations.Count);
            foreach (SvgCssDeclaration declaration in rule.Declarations) {
                if (requireCompleteCss && IsUnsupportedSvgCssWideKeyword(declaration.Value)) complete = false;
                if (IsSupportedSvgCssDeclaration(declaration, validationPaintServers, ref unsupported)) {
                    validDeclarations.Add(declaration);
                } else if (IsUnsupportedSvgCssWideKeyword(declaration.Value) || requireCompleteCss) {
                    complete = false;
                }
            }
            validatedRules.Add(new SvgCssRule(rule.Selector, rule.Parts, validDeclarations.AsReadOnly(), rule.Specificity, rule.Order));
        }
        rules = validatedRules;

        XElement[] elements = root.DescendantsAndSelf().ToArray();
        XElement[] selectorElements = selectorRoot.DescendantsAndSelf().ToArray();
        long remainingMatchWork = MaximumSvgCssMatchWork;
        long remainingHtmlMatchWork = MaximumSvgCssMatchWork;
        long remainingComputedCssCharacters = MaximumSvgComputedCssCharacters;
        long remainingVariableSubstitutionCharacters = MaximumSvgComputedCssCharacters;
        bool matchWorkExceeded = false, htmlStyled = true;
        var computedCustomProperties = new Dictionary<XElement, IReadOnlyDictionary<string, string>>();
        for (int elementIndex = 0; elementIndex < elements.Length; elementIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            XElement element = elements[elementIndex];
            XElement selectorElement = selectorElements[elementIndex];
            if (element.Name.NamespaceName == SvgHtmlNamespace) {
                if (htmlStyled && !ApplySvgHtmlRules(element, selectorElement, authoredRules, svgNamespace, ref remainingHtmlMatchWork, ref remainingComputedCssCharacters)) {
                    htmlStyled = false;
                    unsupported++;
                    complete = false;
                }
                continue;
            }
            if (!IsNativeSvgElement(element, svgNamespace) ||
                element.Name.LocalName.Equals("style", StringComparison.Ordinal)) continue;
            var winners = new Dictionary<string, SvgCssWinner>(StringComparer.Ordinal);
            foreach (XAttribute attribute in selectorElement.Attributes().Where(attribute =>
                         attribute.Name.NamespaceName.Length == 0 &&
                         attribute.Name.LocalName.Equals(attribute.Name.LocalName.ToLowerInvariant(), StringComparison.Ordinal) &&
                         IsSvgPresentationPropertyName(attribute.Name.LocalName) &&
                         (attribute.Value.IndexOf("var(", StringComparison.OrdinalIgnoreCase) >= 0 ||
                          IsSvgCssWideKeyword(attribute.Value)))) {
                SetSvgCssWinner(
                    winners,
                    new SvgCssDeclaration(attribute.Name.LocalName, attribute.Value, important: false),
                    SvgCssSpecificity.PresentationAttribute,
                    order: -1);
            }
            foreach (SvgCssRule rule in rules) {
                if (!MatchesSvgSelector(
                        selectorElement,
                        rule.Parts,
                        svgNamespace,
                        ref remainingMatchWork,
                        ref matchWorkExceeded)) {
                    if (matchWorkExceeded) {
                        unsupported++;
                        return false;
                    }
                    continue;
                }
                foreach (SvgCssDeclaration declaration in rule.Declarations) {
                    SetSvgCssWinner(winners, declaration, rule.Specificity, rule.Order);
                }
            }
            int inlineOrder = rules.Count + 1;
            string? inlineStyle = selectorElement.Attribute("style")?.Value;
            bool hadInlineStyle = !string.IsNullOrWhiteSpace(inlineStyle);
            int inlineDeclarations = 0;
            bool inlineUrlComment = inlineStyle != null && HasSvgCssCommentInsideUnquotedUrl(inlineStyle);
            IReadOnlyList<SvgCssDeclaration> parsedInline;
            bool inlineComplete;
            if (inlineUrlComment) {
                parsedInline = Array.Empty<SvgCssDeclaration>();
                inlineComplete = false;
            } else {
                parsedInline = ParseSvgCssDeclarations(
                    inlineStyle == null ? null : RemoveSvgCssComments(inlineStyle),
                    ref inlineDeclarations,
                    out inlineComplete);
            }
            if (!inlineComplete) {
                unsupported++;
                complete = false;
            }
            foreach (SvgCssDeclaration declaration in parsedInline) {
                if (requireCompleteCss && IsUnsupportedSvgCssWideKeyword(declaration.Value)) complete = false;
                if (!IsSupportedSvgCssDeclaration(declaration, validationPaintServers, ref unsupported)) {
                    if (IsUnsupportedSvgCssWideKeyword(declaration.Value) || requireCompleteCss) complete = false;
                    continue;
                }
                SetSvgCssWinner(winners, declaration, SvgCssSpecificity.Inline, inlineOrder++);
            }
            if (!TryResolveSvgCustomProperties(
                element,
                winners,
                computedCustomProperties,
                ref remainingComputedCssCharacters,
                out IReadOnlyDictionary<string, string> customProperties)) {
                unsupported++;
                return false;
            }
            computedCustomProperties[element] = customProperties;
            if (winners.Count == 0) {
                if (hadInlineStyle) element.SetAttributeValue("style", null);
                continue;
            }

            var css = new StringBuilder();
            var appliedPresentationProperties = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, SvgCssWinner> pair in winners.OrderBy(item => item.Value.Order)) {
                if (pair.Key.StartsWith("--", StringComparison.Ordinal)) continue;
                if (IsSvgPresentationPropertyName(pair.Key)) appliedPresentationProperties.Add(pair.Key);
                if (!TryResolveSvgComputedCssValue(
                        pair.Key,
                        pair.Value.Value,
                        customProperties,
                        element.Parent,
                        validationPaintServers,
                        ref remainingVariableSubstitutionCharacters,
                        ref unsupported,
                        out string? value)) {
                    unsupported++;
                    complete = false;
                    continue;
                }
                if (value == null) continue;
                long declarationCharacters = pair.Key.Length + value.Length + (css.Length > 0 ? 2L : 1L);
                if (declarationCharacters > remainingComputedCssCharacters) {
                    unsupported++;
                    return false;
                }
                remainingComputedCssCharacters -= declarationCharacters;
                if (css.Length > 0) css.Append(';');
                css.Append(pair.Key).Append(':').Append(value);
            }
            element.SetAttributeValue("style", css.Length == 0 ? null : css.ToString());
            foreach (string propertyName in appliedPresentationProperties) {
                element.Attribute(propertyName)?.Remove();
            }
        }
        return complete;
    }

    private static bool TryResolveSvgCustomProperties(
        XElement element,
        IReadOnlyDictionary<string, SvgCssWinner> winners,
        IReadOnlyDictionary<XElement, IReadOnlyDictionary<string, string>> computedProperties,
        ref long remainingComputedCssCharacters,
        out IReadOnlyDictionary<string, string> properties) {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        XElement? parent = element.Parent;
        if (parent != null && computedProperties.TryGetValue(parent, out IReadOnlyDictionary<string, string>? inherited)) {
            foreach (KeyValuePair<string, string> property in inherited) {
                if (!TryConsumeSvgComputedCssCharacters(property.Key, property.Value, ref remainingComputedCssCharacters)) {
                    properties = result;
                    return false;
                }
                result[property.Key] = property.Value;
            }
        }
        foreach (KeyValuePair<string, SvgCssWinner> winner in winners) {
            if (!winner.Key.StartsWith("--", StringComparison.Ordinal)) continue;
            string normalized = winner.Value.Value.Trim();
            if (normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase) ||
                normalized.Equals("unset", StringComparison.OrdinalIgnoreCase)) {
                continue;
            }
            if (normalized.Equals("initial", StringComparison.OrdinalIgnoreCase)) {
                result.Remove(winner.Key);
                continue;
            }
            if (!TryConsumeSvgComputedCssCharacters(winner.Key, winner.Value.Value, ref remainingComputedCssCharacters)) {
                properties = result;
                return false;
            }
            result[winner.Key] = winner.Value.Value;
        }
        properties = result;
        return true;
    }

    private static bool TryConsumeSvgComputedCssCharacters(
        string name,
        string value,
        ref long remainingCharacters) {
        long required = name.Length + value.Length + 2L;
        if (required > remainingCharacters) return false;
        remainingCharacters -= required;
        return true;
    }

    private static bool IsSupportedSvgStylesheetElement(XElement style, SvgCssMedia size) {
        string? media = style.Attribute("media")?.Value;
        if (media != null) {
            if (ContainsNonSvgCssWhitespace(media)) return false;
            if (MatchesSvgMediaQuery(media, size) != true) return false;
        }
        string? type = style.Attribute("type")?.Value;
        if (type != null) {
            if (ContainsNonSvgCssWhitespace(type)) return false;
            string normalizedType = TrimSvgCssWhitespace(type);
            if (normalizedType.Length > 0 &&
                !normalizedType.Equals("text/css", StringComparison.OrdinalIgnoreCase)) return false;
        }
        return string.IsNullOrEmpty(style.Attribute("title")?.Value);
    }

    private static bool ParseSvgCssRules(
        string css,
        ICollection<SvgCssRule> rules,
        SvgEmbeddedFontImports fontImports,
        SvgCssMedia media,
        ref int declarationCount,
        ref int unsupported,
        int depth = 0) {
        if (ContainsNonSvgCssWhitespace(css)) {
            unsupported++;
            return false;
        }
        int cursor = 0;
        bool complete = true;
        while (cursor < css.Length && rules.Count < MaximumSvgCssRules && declarationCount < MaximumSvgCssDeclarations) {
            fontImports.CancellationToken.ThrowIfCancellationRequested();
            while (cursor < css.Length && IsSvgCssWhitespace(css[cursor])) cursor++;
            bool atRule = cursor < css.Length && css[cursor] == '@';
            int open = FindSvgCssCharacter(css, '{', cursor, atRule ? ';' : '{');
            if (atRule && open >= 0 && css[open] == ';') {
                // A statement such as @import or @charset ends at its semicolon and leaves the rules after it alone.
                // Browsers load no other files for a picture, so an import changes nothing.
                if (string.Compare(css, cursor, "@charset", 0, 8, StringComparison.OrdinalIgnoreCase) != 0) complete = false;
                cursor = open + 1;
                continue;
            }
            if (open < 0) break;
            int close = FindSvgCssBlockEnd(css, open + 1);
            if (close < 0) {
                unsupported++;
                return false;
            }
            string selectorText = css.Substring(cursor, open - cursor).Trim();
            string body = css.Substring(open + 1, close - open - 1);
            if (selectorText.Equals("@font-face", StringComparison.OrdinalIgnoreCase)) {
                if (!TryImportSvgFontFace(body, fontImports, ref declarationCount)) {
                    // Only a font inside the file can be missed. Browsers load no font files for a picture.
                    if (body.IndexOf("data:", StringComparison.OrdinalIgnoreCase) >= 0) unsupported++;
                    complete = false;
                }
            } else if (selectorText.StartsWith("@media", StringComparison.OrdinalIgnoreCase)) {
                // Media queries choose by the medium. The rules inside follow the same limits as the ones outside.
                complete = false;
                AddConditionalRules(MatchesSvgMediaQuery(selectorText.Substring(6), media), body, ref declarationCount, ref unsupported);
            } else if (selectorText.StartsWith("@supports", StringComparison.OrdinalIgnoreCase)) {
                complete = false;
                AddConditionalRules(IsSvgSupportsConditionMet(selectorText.Substring(9), new SvgPaintServerRegistry(SvgDefinitionRegistry.Create(new XElement("svg")))),
                    body, ref declarationCount, ref unsupported);
            } else if (selectorText.StartsWith("@", StringComparison.Ordinal)) {
                // Animations, print pages and the like leave a still picture as it is.
                if (selectorText.IndexOf("keyframes", StringComparison.OrdinalIgnoreCase) < 0 &&
                    !selectorText.StartsWith("@page", StringComparison.OrdinalIgnoreCase)) unsupported++;
                complete = false;
            } else {
                IReadOnlyList<SvgCssDeclaration> declarations = ParseSvgCssDeclarations(body, ref declarationCount, out bool declarationsComplete);
                if (!declarationsComplete) {
                    unsupported++;
                    return false;
                }
                IReadOnlyList<string> selectors = SplitSvgCssTopLevel(selectorText, ',');
                foreach (string selector in selectors) {
                    string normalized = selector.Trim();
                    if (normalized.Length == 0) {
                        unsupported++;
                        return false;
                    }
                    if (declarations.Count == 0) continue;
                    if (rules.Count >= MaximumSvgCssRules) {
                        unsupported++;
                        return false;
                    }
                    if (!TryCalculateSvgSpecificity(
                            normalized,
                            out SvgCssSpecificity specificity,
                            out IReadOnlyList<SvgSelectorPart> parts)) {
                        // One unknown selector does not take the rest of the style sheet with it.
                        // A selector for the pointer or the keyboard matches nothing in a still picture.
                        if (!IsInteractiveSvgSelector(normalized)) unsupported++;
                        complete = false;
                        continue;
                    }
                    rules.Add(new SvgCssRule(normalized, parts, declarations, specificity, rules.Count));
                }
            }
            cursor = close + 1;
        }
        string remainder = css.Substring(cursor).Trim();
        if (remainder.Length > 0) {
            // Stray characters after the last rule belong to none.
            if (remainder.IndexOf('{') >= 0) unsupported++;
            return false;
        }
        if (cursor < css.Length && (rules.Count >= MaximumSvgCssRules || declarationCount >= MaximumSvgCssDeclarations)) {
            unsupported++;
            return false;
        }
        return complete;

        void AddConditionalRules(bool? applies, string body, ref int count, ref int missing) {
            if (applies == true && depth < MaximumSvgCssNesting) ParseSvgCssRules(body, rules, fontImports, media, ref count, ref missing, depth + 1);
            // A browser may apply rules whose condition is not known here.
            else if (applies != false && ChangesSvgPresentation(body)) missing++;
        }
    }

    private static IReadOnlyList<SvgCssDeclaration> ParseSvgCssDeclarations(string? text) {
        int ignored = 0;
        return ParseSvgCssDeclarations(text, ref ignored, out _);
    }

    private static IReadOnlyList<SvgCssDeclaration> ParseSvgCssDeclarations(
        string? text,
        ref int declarationCount,
        out bool complete) {
        var result = new List<SvgCssDeclaration>();
        complete = true;
        if (string.IsNullOrWhiteSpace(text)) return result;
        if (ContainsNonSvgCssWhitespace(text!)) {
            complete = false;
            return result;
        }
        foreach (string raw in SplitSvgCssTopLevel(text!, ';')) {
            if (declarationCount >= MaximumSvgCssDeclarations) {
                if (!string.IsNullOrWhiteSpace(raw)) complete = false;
                continue;
            }
            int colon = raw.IndexOf(':');
            if (colon <= 0) continue;
            string name = raw.Substring(0, colon).Trim();
            string value = raw.Substring(colon + 1).Trim();
            if (name.Length == 0 ||
                (value.Length == 0 && !name.StartsWith("--", StringComparison.Ordinal))) continue;
            bool important = TryStripImportant(value, out value);
            value = ResolveSvgLightDark(value);
            if (name.Equals("background", StringComparison.OrdinalIgnoreCase)) {
                // Only the colour of a background is drawn, and the shorthand resets it. A picture stays for the label it belongs to.
                if (HasSvgBackgroundPicture(value)) {
                    result.Add(new SvgCssDeclaration("background-image", value, important));
                    declarationCount++;
                }
                name = "background-color";
                value = SplitSvgCssTopLevel(value, ' ').FirstOrDefault(token => IsSvgBackgroundColor(token.Trim())) ?? "transparent";
            }
            if (name.Equals("font", StringComparison.OrdinalIgnoreCase) && TryExpandSvgFontShorthand(value, out IReadOnlyList<KeyValuePair<string, string>> longhands)) {
                foreach (KeyValuePair<string, string> longhand in longhands) result.Add(new SvgCssDeclaration(longhand.Key, longhand.Value, important));
                declarationCount += longhands.Count;
                continue;
            }
            // A transform with a missing or wrong unit is dropped, so an earlier one stays.
            if (name.Equals("transform", StringComparison.OrdinalIgnoreCase) && !OfficeSvgTransformParser.TryParse(value, css: true, out _, out bool ignored) && ignored) continue;
            result.Add(new SvgCssDeclaration(name, value, important));
            declarationCount++;
        }
        return result;
    }

    private static bool IsSvgPresentationPropertyName(string propertyName) => propertyName.ToLowerInvariant() switch {
        "alignment-baseline" or "baseline-shift" or "clip-path" or "clip-rule" or "color" or "color-interpolation" or "display" or "dominant-baseline" or "fill" or "fill-opacity" or "fill-rule" or
        "filter" or "flood-color" or "flood-opacity" or "lighting-color" or "color-interpolation-filters" or "font-family" or "font-size" or "font-style" or "font-stretch" or "font-weight" or
        "font-variation-settings" or "font-feature-settings" or "font-language-override" or "font-palette" or "line-height" or "letter-spacing" or "word-spacing" or "text-decoration" or "text-decoration-line" or "marker" or "marker-end" or
        "marker-mid" or "marker-start" or "mask" or "mask-type" or "mask-mode" or "isolation" or "mix-blend-mode" or "opacity" or "image-rendering" or "shape-rendering" or "stop-color" or "stop-opacity" or
        "stroke" or "stroke-dasharray" or "stroke-dashoffset" or "stroke-linecap" or "stroke-linejoin" or
        "stroke-miterlimit" or "stroke-opacity" or "stroke-width" or "text-anchor" or "text-orientation" or "transform" or "transform-origin" or "overflow" or "paint-order" or
        "vector-effect" or "visibility" or "writing-mode" => true,
        _ => false
    };

    private static bool IsSupportedSvgCssDeclaration(
        SvgCssDeclaration declaration,
        SvgPaintServerRegistry paintServers,
        ref int unsupported) {
        if (declaration.Name.StartsWith("--", StringComparison.Ordinal)) return true;
        int before = unsupported;
        string name = declaration.Name.Trim().ToLowerInvariant();
        string value = declaration.Value.Trim();
        if (name == "background-color") return IsSvgBackgroundColor(value);
        if (!IsSvgPresentationPropertyName(name)) {
            return false;
        }
        if (IsSvgCssWideKeyword(value)) {
            if (value.Equals("revert-layer", StringComparison.OrdinalIgnoreCase)) unsupported++;
            return unsupported == before;
        }
        if (value.IndexOf("var(", StringComparison.OrdinalIgnoreCase) >= 0) return true;
        switch (name) {
            case "color-interpolation":
                if (!value.Equals("sRGB", StringComparison.OrdinalIgnoreCase) &&
                    !value.Equals("linearRGB", StringComparison.OrdinalIgnoreCase) &&
                    !value.Equals("auto", StringComparison.OrdinalIgnoreCase)) unsupported++;
                break;
            case "transform":
                if (!value.Equals("none", StringComparison.OrdinalIgnoreCase) &&
                    !OfficeSvgTransformParser.TryParse(value, css: true, out _, out bool ignored)) {
                    // Browsers ignore a transform with a missing or wrong unit.
                    if (ignored) return false;
                    unsupported++;
                }
                break;
            case "filter":
                if (!IsSvgLocalReferenceOrNone(value) && !TrySplitSvgFilterFunctions(value, out _)) unsupported++;
                break;
            case "clip-path":
            case "mask":
            case "marker-start":
            case "marker-mid":
            case "marker-end":
                if (!IsSvgLocalReferenceOrNone(value)) unsupported++;
                break;
            case "clip-rule":
                if (!value.Equals("nonzero", StringComparison.OrdinalIgnoreCase) &&
                    !value.Equals("evenodd", StringComparison.OrdinalIgnoreCase)) unsupported++;
                break;
            case "mix-blend-mode":
                if (!TryParseBlendMode(value, out _)) unsupported++;
                break;
            case "color-interpolation-filters":
                break;
            case "flood-color":
            case "lighting-color":
            case "stop-color":
                if (!value.Equals("currentcolor", StringComparison.OrdinalIgnoreCase) &&
                    !OfficeColor.TryParse(value, OfficeColorSyntax.Css, out _)) unsupported++;
                break;
            case "flood-opacity":
            case "stop-opacity":
            case "opacity":
            case "fill-opacity":
            case "stroke-opacity":
                if (!TrySvgCssUnitOrPercentage(value)) unsupported++;
                break;
            case "mask-type":
                if (!value.Equals("alpha", StringComparison.OrdinalIgnoreCase) &&
                    !value.Equals("luminance", StringComparison.OrdinalIgnoreCase)) unsupported++;
                break;
            case "transform-origin":
            case "overflow":
            case "paint-order":
            case "mask-mode":
            case "isolation":
                break;
            case "vector-effect":
                if (!value.Equals("none", StringComparison.OrdinalIgnoreCase) &&
                    !value.Equals("non-scaling-stroke", StringComparison.OrdinalIgnoreCase)) unsupported++;
                break;
            default:
                SvgPaintContext validation = SvgPaintContext.Default;
                ApplyProperty(name, value, paintServers, ref validation, ref unsupported);
                break;
        }
        return unsupported == before;
    }

    private static bool TryResolveSvgComputedCssValue(
        string propertyName,
        string authoredValue,
        IReadOnlyDictionary<string, string> customProperties,
        XElement? parent,
        SvgPaintServerRegistry paintServers,
        ref long remainingVariableSubstitutionCharacters,
        ref int unsupported,
        out string? computedValue) {
        bool usesVariables = authoredValue.IndexOf("var(", StringComparison.OrdinalIgnoreCase) >= 0;
        string value;
        bool variablesResolved = TryResolveSvgCssVariables(
            authoredValue,
            customProperties,
            0,
            ref remainingVariableSubstitutionCharacters,
            out value,
            out bool variableLimitExceeded);
        if (variableLimitExceeded) {
            computedValue = null;
            return false;
        }
        if (!variablesResolved) {
            value = "unset";
        } else if (value.Trim().Length == 0) {
            value = "unset";
        } else if (!IsSvgCssWideKeyword(value)) {
            value = NormalizeSvgCssPercentageValue(propertyName, value);
            int validationUnsupported = 0;
            if (!IsSupportedSvgCssDeclaration(
                    new SvgCssDeclaration(propertyName, value, important: false),
                    paintServers,
                    ref validationUnsupported)) {
                unsupported += validationUnsupported;
                if (usesVariables) {
                    computedValue = null;
                    return false;
                }
                value = "unset";
            }
        }

        string normalized = value.Trim();
        // Browsers have no style of their own for these properties, so there is nothing else to go back to.
        if (normalized.Equals("revert", StringComparison.OrdinalIgnoreCase)) normalized = "unset";
        if (normalized.Equals("revert-layer", StringComparison.OrdinalIgnoreCase)) {
            computedValue = null;
            return false;
        }
        if ((normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase) ||
             normalized.Equals("unset", StringComparison.OrdinalIgnoreCase) && IsInheritedSvgCssPropertyName(propertyName)) &&
            propertyName.Equals("baseline-shift", StringComparison.OrdinalIgnoreCase)) {
            computedValue = "inherit";
            return true;
        }
        if (normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("unset", StringComparison.OrdinalIgnoreCase) && IsInheritedSvgCssPropertyName(propertyName)) {
            if (IsInheritedSvgCssPropertyName(propertyName)) {
                computedValue = null;
                return true;
            }
            computedValue = ResolveParentSvgCssValue(parent, propertyName);
            if (computedValue == null) return TryGetInitialSvgCssValue(propertyName, out computedValue);
            return true;
        }
        if (normalized.Equals("initial", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("unset", StringComparison.OrdinalIgnoreCase)) {
            return TryGetInitialSvgCssValue(propertyName, out computedValue);
        }
        computedValue = value;
        return true;
    }

    private static string NormalizeSvgCssPercentageValue(string propertyName, string value) {
        string name = propertyName.ToLowerInvariant();
        if (name is not "opacity" and not "fill-opacity" and not "stroke-opacity" and not "stop-opacity" and not "flood-opacity") {
            return value;
        }
        string normalized = value.Trim();
        if (!normalized.EndsWith("%", StringComparison.Ordinal) ||
            HasSeparatedSvgNumericSuffix(normalized, 1) ||
            !OfficeCssNumber.TryParse(normalized.Substring(0, normalized.Length - 1), out double percentage)) return value;
        return OfficeIMO.Core.Internal.OfficeRoundTripText.Format(Math.Max(0D, Math.Min(1D, percentage / 100D)), CultureInfo.InvariantCulture);
    }

    private static bool HasSvgBackgroundPicture(string value) =>
        value.IndexOf("url(", StringComparison.OrdinalIgnoreCase) >= 0 || value.IndexOf("gradient(", StringComparison.OrdinalIgnoreCase) >= 0;

    private static bool IsSvgBackgroundColor(string value) =>
        value.IndexOf("var(", StringComparison.OrdinalIgnoreCase) >= 0 || value.Equals("currentcolor", StringComparison.OrdinalIgnoreCase) || OfficeColor.TryParse(value, OfficeColorSyntax.Css, out _);

    /// <summary>Documents and images are drawn in the light colour scheme, so light-dark() gives its first colour.</summary>
    private static string ResolveSvgLightDark(string value) {
        const string Function = "light-dark(";
        int start = value.IndexOf(Function, StringComparison.OrdinalIgnoreCase);
        for (int count = 0; start >= 0 && count < 16; count++) {
            int open = start + Function.Length;
            int close = FindSvgCssBlockEnd(value, open, '(', ')');
            if (close < 0) break;
            string light = SplitSvgCssTopLevel(value.Substring(open, close - open), ',')[0].Trim();
            value = value.Substring(0, start) + light + value.Substring(close + 1);
            start = value.IndexOf(Function, StringComparison.OrdinalIgnoreCase);
        }
        return value;
    }

    private static string? ResolveParentSvgCssValue(XElement? parent, string propertyName) {
        if (parent == null) return null;
        return ReadPresentationProperty(parent, propertyName)?.Trim();
    }

    private static bool IsSvgCssWideKeyword(string value) {
        string normalized = value.Trim();
        return normalized.Equals("initial", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("unset", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("revert", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("revert-layer", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsUnsupportedSvgCssWideKeyword(string value) {
        string normalized = value.Trim();
        return normalized.Equals("revert", StringComparison.OrdinalIgnoreCase) ||
            normalized.Equals("revert-layer", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsInheritedSvgCssPropertyName(string propertyName) => propertyName.ToLowerInvariant() switch {
        "color" or "color-interpolation" or "color-interpolation-filters" or "fill" or "fill-opacity" or "fill-rule" or "font-family" or "font-size" or
        "font-style" or "font-stretch" or "font-weight" or "font-variation-settings" or "font-feature-settings" or "font-language-override" or
        "font-palette" or "line-height" or "letter-spacing" or "word-spacing" or "marker-end" or "marker-mid" or "marker-start" or "image-rendering" or "shape-rendering" or
        "stroke" or "stroke-dasharray" or "stroke-dashoffset" or "stroke-linecap" or "stroke-linejoin" or
        "stroke-miterlimit" or "stroke-opacity" or "stroke-width" or "text-anchor" or "text-orientation" or
        "visibility" or "writing-mode" => true,
        _ => false
    };

    private static bool TryGetInitialSvgCssValue(string propertyName, out string? value) {
        value = propertyName.ToLowerInvariant() switch {
            "alignment-baseline" => "auto",
            "baseline-shift" => "0",
            "clip-path" => "none",
            "clip-rule" => "nonzero",
            "color" => "black",
            "color-interpolation" => "sRGB",
            "display" => "inline",
            "dominant-baseline" => "auto",
            "fill" => "black",
            "fill-opacity" => "1",
            "fill-rule" => "nonzero",
            "filter" => "none",
            "flood-color" => "black",
            "lighting-color" => "white",
            "color-interpolation-filters" => "linearRGB",
            "flood-opacity" => "1",
            "font-family" => "Arial",
            "font-size" => "16",
            "font-style" => "normal",
            "font-weight" => "normal",
            "font-stretch" => "normal",
            "font-variation-settings" or "font-feature-settings" or "font-language-override" or "font-palette" => "normal",
            "line-height" or "letter-spacing" or "word-spacing" => "normal",
            "text-decoration" or "text-decoration-line" => "none",
            "marker-end" or "marker-mid" or "marker-start" or "mask" => "none",
            "mask-type" => "luminance",
            "mask-mode" => "match-source",
            "isolation" => "auto",
            "mix-blend-mode" => "normal",
            "opacity" => "1",
            "image-rendering" or "shape-rendering" => "auto",
            "stop-color" => "black",
            "stop-opacity" => "1",
            "stroke" => "none",
            "stroke-dasharray" => "none",
            "stroke-dashoffset" => "0",
            "stroke-linecap" => "butt",
            "stroke-linejoin" => "miter",
            "stroke-miterlimit" => "4",
            "stroke-opacity" => "1",
            "stroke-width" => "1",
            "text-anchor" => "start",
            "text-orientation" => "mixed",
            "transform" => "none",
            "transform-origin" => "0 0",
            "overflow" => "visible",
            "paint-order" => "normal",
            "vector-effect" => "none",
            "visibility" => "visible",
            "writing-mode" => "horizontal-tb",
            _ => null
        };
        return value != null;
    }

    private static bool TrySvgCssUnitOrPercentage(string value) {
        if (TryUnit(value, out _)) return true;
        string normalized = value.Trim();
        if (!normalized.EndsWith("%", StringComparison.Ordinal) ||
            HasSeparatedSvgNumericSuffix(normalized, 1)) return false;
        return OfficeCssNumber.TryParse(normalized.Substring(0, normalized.Length - 1), out _);
    }

    private static bool IsSvgLocalReferenceOrNone(string value) {
        if (value.Equals("none", StringComparison.OrdinalIgnoreCase)) return true;
        return TryReadSvgLocalUrlReference(value, out _);
    }

    private static bool TryReadSvgLocalUrlReference(string value, out string reference) {
        reference = string.Empty;
        string normalized = TrimSvgCssWhitespace(value);
        if (!normalized.StartsWith("url(", StringComparison.OrdinalIgnoreCase) ||
            !normalized.EndsWith(")", StringComparison.Ordinal)) return false;
        string inner = TrimSvgCssWhitespace(normalized.Substring(4, normalized.Length - 5));
        if (inner.Length == 0) return false;
        if (inner[0] == '\'' || inner[0] == '"') {
            char quote = inner[0];
            if (inner.Length < 2 || inner[inner.Length - 1] != quote) return false;
            inner = inner.Substring(1, inner.Length - 2);
            if (inner.IndexOf(quote) >= 0 || inner.IndexOf('\\') >= 0 ||
                inner.IndexOf('\n') >= 0 || inner.IndexOf('\r') >= 0 || inner.IndexOf('\f') >= 0) return false;
        } else {
            foreach (char character in inner) {
                if (IsSvgCssWhitespace(character) || character == '\'' || character == '"' ||
                    character == '(' || character == ')' || character == '\\' || char.IsControl(character)) return false;
            }
        }
        if (!inner.StartsWith("#", StringComparison.Ordinal) || inner.Length == 1) return false;
        reference = inner;
        return true;
    }

    private static bool TryResolveSvgCssVariables(
        string value,
        IReadOnlyDictionary<string, string> customProperties,
        int depth,
        ref long remainingSubstitutionCharacters,
        out string resolved,
        out bool limitExceeded) {
        resolved = value;
        limitExceeded = false;
        if (depth > 16 || resolved.Length > MaximumSvgComputedCssCharacters) {
            limitExceeded = true;
            return false;
        }
        // Failed fallback branches still perform parsing and allocation work. Charge every
        // attempted resolution so repeated equivalent failures cannot branch exponentially.
        long attemptedCharacters = Math.Max(1, resolved.Length);
        if (attemptedCharacters > remainingSubstitutionCharacters) {
            limitExceeded = true;
            return false;
        }
        remainingSubstitutionCharacters -= attemptedCharacters;
        int start = resolved.IndexOf("var(", StringComparison.OrdinalIgnoreCase);
        while (start >= 0) {
            int close = FindSvgCssBlockEnd(resolved, start + 4, '(', ')');
            if (close < 0) return false;
            string arguments = resolved.Substring(start + 4, close - start - 4);
            IReadOnlyList<string> parts = SplitSvgCssTopLevel(arguments, ',');
            string name = parts[0].Trim();
            if (!IsSupportedSvgCustomPropertyReferenceName(name)) {
                if (name.IndexOf('\\') >= 0) limitExceeded = true;
                return false;
            }
            string replacement;
            bool hasCustomPropertyValue = customProperties.TryGetValue(name, out replacement!);
            if (!hasCustomPropertyValue) {
                if (parts.Count < 2) return false;
                replacement = string.Join(",", parts.Skip(1)).Trim();
            }
            if (!TryResolveSvgCssVariables(
                    replacement,
                    customProperties,
                    depth + 1,
                    ref remainingSubstitutionCharacters,
                    out replacement,
                    out bool nestedLimitExceeded)) {
                if (nestedLimitExceeded || !hasCustomPropertyValue || parts.Count < 2) {
                    limitExceeded = nestedLimitExceeded;
                    return false;
                }
                replacement = string.Join(",", parts.Skip(1)).Trim();
                if (!TryResolveSvgCssVariables(
                        replacement,
                        customProperties,
                        depth + 1,
                        ref remainingSubstitutionCharacters,
                        out replacement,
                        out nestedLimitExceeded)) {
                    limitExceeded = nestedLimitExceeded;
                    return false;
                }
            }
            long expandedLength = (long)resolved.Length - (close - start + 1L) + replacement.Length;
            if (expandedLength > MaximumSvgComputedCssCharacters) {
                limitExceeded = true;
                return false;
            }
            if (expandedLength > remainingSubstitutionCharacters) {
                limitExceeded = true;
                return false;
            }
            remainingSubstitutionCharacters -= expandedLength;
            resolved = resolved.Substring(0, start) + replacement + resolved.Substring(close + 1);
            start = resolved.IndexOf("var(", StringComparison.OrdinalIgnoreCase);
        }
        return true;
    }

    private static bool IsSupportedSvgCustomPropertyReferenceName(string name) {
        if (name.Length <= 2 || !name.StartsWith("--", StringComparison.Ordinal)) return false;
        for (int index = 2; index < name.Length; index++) {
            char character = name[index];
            if (char.IsHighSurrogate(character)) {
                if (index + 1 >= name.Length || !char.IsLowSurrogate(name[index + 1])) return false;
                index++;
                continue;
            }
            if (char.IsLowSurrogate(character) || char.IsControl(character) || char.IsWhiteSpace(character)) return false;
            if (character < 0x80 && !char.IsLetterOrDigit(character) && character != '-' && character != '_') return false;
        }
        return true;
    }

    private static IReadOnlyList<string> SplitSvgCssTopLevel(string text, char separator) {
        var result = new List<string>();
        int start = 0;
        int depth = 0;
        char quote = '\0';
        for (int index = 0; index < text.Length; index++) {
            char current = text[index];
            if (quote != '\0') {
                if (current == quote && !IsEscapedSvgCssCharacter(text, index)) quote = '\0';
                continue;
            }
            if (current is '\'' or '"') quote = current;
            else if (current is '(' or '[') depth++;
            else if (current is ')' or ']') depth--;
            else if (current == separator && depth == 0) {
                result.Add(text.Substring(start, index - start));
                start = index + 1;
            }
        }
        result.Add(text.Substring(start));
        return result;
    }

    private static int FindSvgCssCharacter(string text, char target, int start, char? otherTarget = null) {
        char quote = '\0';
        for (int index = start; index < text.Length; index++) {
            char current = text[index];
            if (quote != '\0') {
                if (current == quote && !IsEscapedSvgCssCharacter(text, index)) quote = '\0';
            } else if (current is '\'' or '"') quote = current;
            else if (current == target || current == otherTarget) return index;
        }
        return -1;
    }

    private static int FindSvgCssBlockEnd(string text, int start, char open = '{', char close = '}') {
        int depth = 1;
        char quote = '\0';
        for (int index = start; index < text.Length; index++) {
            char current = text[index];
            if (quote != '\0') {
                if (current == quote && !IsEscapedSvgCssCharacter(text, index)) quote = '\0';
            } else if (current is '\'' or '"') quote = current;
            else if (current == open) depth++;
            else if (current == close && --depth == 0) return index;
        }
        return -1;
    }

    private static string RemoveSvgCssComments(string css) {
        // Every attribute and style of a drawing passes here, and hardly any holds a comment.
        if (css.IndexOf("/*", StringComparison.Ordinal) < 0) return css;
        var result = new StringBuilder(css.Length);
        char quote = '\0';
        for (int index = 0; index < css.Length; index++) {
            char current = css[index];
            if (quote != '\0') {
                result.Append(current);
                if (current == quote && !IsEscapedSvgCssCharacter(css, index)) quote = '\0';
            } else if (current is '\'' or '"') {
                quote = current;
                result.Append(current);
            } else if (index + 1 < css.Length && current == '/' && css[index + 1] == '*') {
                int close = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                if (close < 0) break;
                result.Append(' ');
                index = close + 1;
            } else result.Append(current);
        }
        return result.ToString();
    }

    private static bool HasSvgCssCommentInsideUnquotedUrl(string css) {
        if (css.IndexOf("/*", StringComparison.Ordinal) < 0) return false;
        char quote = '\0';
        for (int index = 0; index + 3 < css.Length; index++) {
            char current = css[index];
            if (quote != '\0') {
                if (current == quote && !IsEscapedSvgCssCharacter(css, index)) quote = '\0';
                continue;
            }
            if (index + 1 < css.Length && current == '/' && css[index + 1] == '*') {
                int close = css.IndexOf("*/", index + 2, StringComparison.Ordinal);
                if (close < 0) return false;
                index = close + 1;
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
                continue;
            }
            if (string.Compare(css, index, "url(", 0, 4, StringComparison.OrdinalIgnoreCase) != 0 ||
                index > 0 && (char.IsLetterOrDigit(css[index - 1]) || css[index - 1] == '-' || css[index - 1] == '_')) continue;
            int cursor = index + 4;
            while (cursor < css.Length && IsSvgCssWhitespace(css[cursor])) cursor++;
            if (cursor < css.Length && (css[cursor] == '\'' || css[cursor] == '"')) continue;
            while (cursor < css.Length && css[cursor] != ')') {
                if (cursor + 1 < css.Length && css[cursor] == '/' && css[cursor + 1] == '*') return true;
                cursor++;
            }
            // This token has been inspected through its closing parenthesis (or end of input).
            // Nested url( text is malformed and must not restart a scan over the same suffix.
            index = cursor;
        }
        return false;
    }

    private static bool IsEscapedSvgCssCharacter(string text, int index) {
        int backslashes = 0;
        for (int cursor = index - 1; cursor >= 0 && text[cursor] == '\\'; cursor--) backslashes++;
        return backslashes % 2 != 0;
    }

    private static bool ContainsNonSvgCssWhitespace(string text) {
        foreach (char character in text) {
            if (char.IsWhiteSpace(character) && !IsSvgCssWhitespace(character)) return true;
        }
        return false;
    }

    private readonly struct SvgCssDeclaration {
        internal SvgCssDeclaration(string name, string value, bool important) {
            string normalizedName = name.Trim();
            Name = normalizedName.StartsWith("--", StringComparison.Ordinal)
                ? normalizedName
                : normalizedName.ToLowerInvariant();
            Value = value;
            Important = important;
        }
        internal string Name { get; }
        internal string Value { get; }
        internal bool Important { get; }
    }

    private readonly struct SvgCssSpecificity : IComparable<SvgCssSpecificity> {
        internal static SvgCssSpecificity PresentationAttribute => new SvgCssSpecificity(0, 0, 0, 0);
        internal static SvgCssSpecificity Inline => new SvgCssSpecificity(1, 0, 0, 0);

        internal SvgCssSpecificity(int inline, int ids, int classes, int types) {
            InlineCount = inline;
            IdCount = ids;
            ClassCount = classes;
            TypeCount = types;
        }

        internal int InlineCount { get; }
        internal int IdCount { get; }
        internal int ClassCount { get; }
        internal int TypeCount { get; }

        public int CompareTo(SvgCssSpecificity other) {
            int comparison = InlineCount.CompareTo(other.InlineCount);
            if (comparison != 0) return comparison;
            comparison = IdCount.CompareTo(other.IdCount);
            if (comparison != 0) return comparison;
            comparison = ClassCount.CompareTo(other.ClassCount);
            return comparison != 0 ? comparison : TypeCount.CompareTo(other.TypeCount);
        }
    }

    private readonly struct SvgCssWinner {
        internal SvgCssWinner(string value, bool important, SvgCssSpecificity specificity, int order) { Value = value; Important = important; Specificity = specificity; Order = order; }
        internal string Value { get; }
        internal bool Important { get; }
        internal SvgCssSpecificity Specificity { get; }
        internal int Order { get; }
    }

    private readonly struct SvgCssRule {
        internal SvgCssRule(string selector, IReadOnlyList<SvgSelectorPart> parts, IReadOnlyList<SvgCssDeclaration> declarations, SvgCssSpecificity specificity, int order) { Selector = selector; Parts = parts; Declarations = declarations; Specificity = specificity; Order = order; }
        internal string Selector { get; }
        internal IReadOnlyList<SvgSelectorPart> Parts { get; }
        internal IReadOnlyList<SvgCssDeclaration> Declarations { get; }
        internal SvgCssSpecificity Specificity { get; }
        internal int Order { get; }
    }

    private readonly struct SvgSelectorPart {
        internal SvgSelectorPart(string compound, bool directParent) { Compound = compound; DirectParent = directParent; }
        internal string Compound { get; }
        internal bool DirectParent { get; }
    }
}
