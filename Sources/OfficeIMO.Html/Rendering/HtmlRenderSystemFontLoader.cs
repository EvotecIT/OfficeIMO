using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal static partial class HtmlRenderSystemFontLoader {
    private const int MaximumFamilyAttempts = 32;
    private static readonly HtmlPseudoElementKind[] Pseudos = {
        HtmlPseudoElementKind.Before, HtmlPseudoElementKind.After, HtmlPseudoElementKind.Marker,
        HtmlPseudoElementKind.FootnoteCall, HtmlPseudoElementKind.FootnoteMarker,
        HtmlPseudoElementKind.FirstLetter, HtmlPseudoElementKind.FirstLine, HtmlPseudoElementKind.Placeholder
    };

    internal static void Load(IHtmlDocument document, HtmlComputedStyleSet styles,
        OfficeFontFaceCollection fonts, HtmlRenderOptions options, HtmlResourceSession resources,
        HtmlDiagnosticReport diagnostics, CancellationToken cancellationToken, HtmlCssPageRuleSet? pageRules = null) {
        var printOptions = options as IHtmlPrintRenderOptions;
        IReadOnlyList<string> configuredDefaults = printOptions?.RetainConfiguredDefaultFonts(
            fonts, resources, diagnostics, cancellationToken) ?? Array.Empty<string>();
        if (!options.SystemFontFallback) return;
        bool allowDocumentFamilies = printOptions?.AllowsDocumentSystemFontFamilies == true;
        IElement[] elements = document.QuerySelectorAll("*").ToArray();
        // Document order visits a parent before its children, so the open ancestors carry the inherited values.
        var ancestors = new Stack<FontAncestor>();
        var initialFont = new InheritedFont(options.DefaultFontFamily, OfficeFontFaceDescriptor.Regular);
        var attempted = new Dictionary<(string Family, OfficeFontFaceDescriptor Descriptor), bool>();
        var supplied = new HashSet<string>(fonts.Faces.Select(face => face.FamilyName), StringComparer.OrdinalIgnoreCase);
        supplied.UnionWith(configuredDefaults);
        var defaultFamilies = new HashSet<string>(fonts.GetParsedFamilyNames(options.DefaultFontFamily), StringComparer.OrdinalIgnoreCase);
        var parentIndexes = new int[elements.Length];
        var visibleText = new bool[elements.Length];
        var defaults = new List<(InheritedFont Font, int Index, bool NeedsText, bool DirectText)>();
        var suppliedPrefixes = new Dictionary<string, string>(StringComparer.Ordinal);
        var disclosures = new HtmlDisclosureState();
        var counterStyles = new Lazy<HtmlCounterStyleRegistry>(() => HtmlCounterStyleRegistry.Parse(document, options));
        bool limitReported = false;
        for (int elementIndex = 0; elementIndex < elements.Length; elementIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            IElement element = elements[elementIndex];
            IElement? parentElement = element.ParentElement;
            while (ancestors.Count > 0 && !ReferenceEquals(ancestors.Peek().Element, parentElement)) ancestors.Pop();
            FontAncestor? ancestor = ancestors.Count > 0 ? ancestors.Peek() : null;
            parentIndexes[elementIndex] = ancestor?.Index ?? -1;
            if (!styles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) {
                ancestors.Push(new FontAncestor(element, elementIndex, initialFont, DefaultFontVisibility.Visible));
                continue;
            }
            InheritedFont parent = ancestor?.Font ?? initialFont;
            string tag = element.TagName.ToLowerInvariant();
            string fallback = HtmlRenderStyleResolver.UsesDocumentMonospaceFamily(tag, options) ? HtmlRenderStyleResolver.ResolveInitialFontFamily(tag, options) : parent.Families;
            string families = HtmlRenderStyleResolver.ResolveElementFontFamily(tag, computed, fallback, options);
            OfficeFontFaceDescriptor descriptor = HtmlRenderStyleResolver.ResolveFontFaceDescriptor(tag, computed, parent.Descriptor);
            InheritedFont font = descriptor.Equals(parent.Descriptor) && string.Equals(families, parent.Families, StringComparison.Ordinal)
                ? parent : new InheritedFont(families, descriptor);
            DefaultFontVisibility currentVisibility = ResolveDefaultFontVisibility(element, computed,
                ancestor?.Visibility ?? DefaultFontVisibility.Visible, disclosures);
            var opened = new FontAncestor(element, elementIndex, font, currentVisibility) {
                BlockText = ResolveBlockTextStyles(element, tag, computed, font, ancestor?.BlockText, styles, options)
            };
            ancestors.Push(opened);
            bool paintsText = currentVisibility.CanPaint && HasDirectDefaultFontText(element, computed, disclosures);
            int suppliedCoverageBoundary = allowDocumentFamilies && paintsText
                ? FindCoveredSuppliedPrefix(element, families, descriptor, fonts, supplied,
                    suppliedPrefixes, disclosures, computed, counterStyles, cancellationToken)
                : int.MaxValue;
            LoadList(families, descriptor, documentRequest: paintsText,
                suppliedCoverageBoundary: suppliedCoverageBoundary);
            if (paintsText) {
                visibleText[elementIndex] = true;
                defaults.Add((font, elementIndex, false, true));
                // Emphasis in a bold first line needs the bold italic face, which nothing else may ask for.
                if (opened.BlockText?.FirstLineFont is { } line && IsInline(element, computed) && !line.Descriptor.Equals(descriptor)) {
                    LoadList(line.Families, line.Descriptor, documentRequest: true);
                    defaults.Add((line, elementIndex, false, false));
                }
            }
            foreach (HtmlPseudoElementKind kind in Pseudos) {
                if (!styles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle pseudo)) continue;
                string pseudoFamilies = HtmlRenderStyleResolver.ResolveFontFamily(string.Empty, pseudo, families, options.DefaultFontFamily);
                OfficeFontFaceDescriptor pseudoDescriptor = HtmlRenderStyleResolver.ResolveFontFaceDescriptor(string.Empty, pseudo, descriptor);
                bool paintsPseudo = !currentVisibility.Blocked && CanPaintDefaultPseudo(pseudo, currentVisibility)
                    && TryGetDefaultPseudoRequest(element, kind, pseudo, out _);
                LoadList(pseudoFamilies, pseudoDescriptor, documentRequest: paintsPseudo);
                if (paintsPseudo && TryGetDefaultPseudoRequest(element, kind, pseudo, out bool needsText))
                    defaults.Add((new InheritedFont(pseudoFamilies, pseudoDescriptor), elementIndex, needsText, false));
            }
        }

        // A first-line/marker style can own descendant text without a direct text node.
        // Aggregate that evidence once instead of repeatedly allocating TextContent.
        for (int index = elements.Length - 1; index >= 0; index--) {
            cancellationToken.ThrowIfCancellationRequested();
            if (visibleText[index] && parentIndexes[index] >= 0) visibleText[parentIndexes[index]] = true;
        }
        foreach (var request in defaults) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((!request.NeedsText || visibleText[request.Index])
                && (!request.DirectText || !ScopedFacesCoverDirectText(elements[request.Index], request.Font.Families, request.Font.Descriptor,
                    fonts, supplied, disclosures, styles.Elements[elements[request.Index]], counterStyles, cancellationToken)))
                LoadDefaults(request.Font.Families, request.Font.Descriptor);
        }

        if (pageRules != null && document.DocumentElement is IElement root && styles.Elements.TryGetValue(root, out HtmlComputedStyle? rootStyle)) {
            foreach (var request in pageRules.EnumerateMarginFontRequests(rootStyle, styles, options, cancellationToken))
                LoadList(request.Families, request.Descriptor);
            foreach (var request in pageRules.EnumerateMarginFontRequests(rootStyle, styles, options, cancellationToken, requireGeneratedContent: true)) {
                LoadList(request.Families, request.Descriptor, documentRequest: true);
                LoadDefaults(request.Families, request.Descriptor);
            }
        }

        LoadShapedScriptFaces(defaults.Where(request => request.DirectText)
                .Select(request => (elements[request.Index], request.Font.Families, request.Font.Descriptor)),
            fonts, options, resources, diagnostics, printOptions == null || allowDocumentFamilies, disclosures, cancellationToken);

        void LoadDefaults(string familyNames, OfficeFontFaceDescriptor descriptor) {
            // The regular face also supplies the containing inline strut when all
            // visible descendants happen to request bold or italic text.
            LoadList(familyNames, OfficeFontFaceDescriptor.Regular, rendererDefault: true);
            if (descriptor != OfficeFontFaceDescriptor.Regular)
                LoadList(familyNames, descriptor, rendererDefault: true);
        }

        void LoadList(string familyNames, OfficeFontFaceDescriptor descriptor, bool rendererDefault = false,
            bool documentRequest = false, int suppliedCoverageBoundary = int.MaxValue) {
            IReadOnlyList<string> families = fonts.GetParsedFamilyNames(familyNames);
            // Retain an allowed authored prefix before loading a later renderer default.
            // Otherwise scoped fallback fixes the run to that default before PDF font selection.
            // Other named stacks keep the PDF target's existing face and coverage resolver.
            bool retainAuthoredPrefix = allowDocumentFamilies && documentRequest
                && families.Any(defaultFamilies.Contains);
            if (!rendererDefault && !retainAuthoredPrefix
                && !families.Any(family => OfficeSystemFontFamilyAliases.IsSystemUi(family) || OfficeSystemFontFamilyAliases.IsMath(family))) return;
            for (int familyIndex = 0; familyIndex < families.Count; familyIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                // Earlier installed candidates still win. A supplied prefix that covers
                // this element's text and generated marker makes later discovery unused.
                if (familyIndex >= suppliedCoverageBoundary) return;
                string family = families[familyIndex];
                // A default request cannot turn a preceding authored family into
                // permission to discover that family on the host.
                if (rendererDefault && !defaultFamilies.Contains(family)) continue;
                // A PDF target can permit library-selected mathematical fonts without
                // allowing a document's named host family or system-UI fallback list.
                // Its renderer-owned default remains permitted under the same opt-out.
                if (!rendererDefault && options.MathOnlySystemFontFallback && !OfficeSystemFontFamilyAliases.IsMath(family)) continue;
                if (supplied.Contains(family)) continue;
                if (OfficeSystemFontFamilyAliases.IsMath(family)
                    && supplied.Any(candidate => OfficeSystemFontFamilyAliases.MathFamilyRank(candidate) != int.MaxValue)) continue;
                var key = (family.ToLowerInvariant(), descriptor);
                if (attempted.TryGetValue(key, out bool previouslyLoaded)) {
                    if (previouslyLoaded) return;
                    continue;
                }
                if (attempted.Count >= MaximumFamilyAttempts) {
                    if (!limitReported) diagnostics.Add("OfficeIMO.Html.Renderer", "InstalledFontResolutionLimitExceeded",
                        "Installed-font resolution exceeded the operation's family-attempt limit.", OfficeDiagnosticSeverity.Warning,
                        family, "limit=" + MaximumFamilyAttempts);
                    limitReported = true;
                    return;
                }
                attempted.Add(key, false);
                long remaining = resources.RemainingFontBytes;
                string? error = "Installed fonts exceed the operation-wide resource byte limit.";
                int bytes = 0;
                if (fonts.TryAddInstalledFamily(family, descriptor,
                        (int)Math.Max(0L, Math.Min(remaining, int.MaxValue)), cancellationToken, out bytes, out error,
                        resources.MaxResourceBytes)) {
                    resources.AcceptDecodedFontBytes(bytes);
                    attempted[key] = true;
                    diagnostics.Add("OfficeIMO.Html.Renderer", "InstalledFontResolved",
                        rendererDefault ? "An installed face was retained for the configured default font family."
                            : "An installed font face was loaded for a generic fallback list.", OfficeDiagnosticSeverity.Information,
                        family, "weight=" + descriptor.Weight + ";decodedBytes=" + bytes);
                    return;
                } else if (error != null) {
                    string code = error.Contains("per-resource") ? HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded
                        : error.Contains("limit") ? HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded
                        : HtmlRenderDiagnosticCodes.FontFormatUnsupported;
                    diagnostics.Add("OfficeIMO.Html.Renderer", code,
                        "An installed fallback font could not be loaded by the bounded font engine.",
                        OfficeDiagnosticSeverity.Warning, family, error);
                } else if (OfficeSystemFontFamilyAliases.IsSystemUi(family) || OfficeSystemFontFamilyAliases.IsMath(family)) {
                    diagnostics.Add("OfficeIMO.Html.Renderer", "InstalledFontUnavailable",
                        "No supported installed face was available for the requested generic family.",
                        OfficeDiagnosticSeverity.Warning, family);
                }
            }
        }
    }
}
