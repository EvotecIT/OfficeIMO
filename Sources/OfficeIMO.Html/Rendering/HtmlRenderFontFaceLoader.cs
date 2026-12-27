using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Loads the document's <c>@font-face</c> rules. The rules are read before page settings apply, and their fonts
/// are loaded once styles are known, so a variable font is prepared only for the styles the text asks for.
/// </summary>
internal sealed class HtmlRenderFontFaceLoader {
    private const string ComponentName = "OfficeIMO.Html.Renderer";
    // A page rarely uses more than a few weights. The nearest prepared one serves any style after this many.
    private const int MaximumInstancesPerRule = 64;
    // Bounds the matching work for a document that gives every element its own style.
    private const int MaximumRequestsPerFamily = 256;
    private const int MaximumFallbackRounds = 8;

    private readonly List<FontFaceRule> _rules = new();
    private readonly Dictionary<string, int> _reported = new(StringComparer.OrdinalIgnoreCase);
    private readonly Uri? _baseUri;
    private readonly HtmlUrlPolicy _resourcePolicy;
    private readonly HtmlResourceSession _resources;
    private readonly HtmlRenderOptions _options;
    private readonly HtmlDiagnosticReport _diagnostics;
    private OfficeFontFaceCollection? _fonts;
    private HtmlRenderFontFaceUsage? _usage;

    private HtmlRenderFontFaceLoader(Uri? baseUri, HtmlResourceSession resources, HtmlRenderOptions options, HtmlDiagnosticReport diagnostics) {
        _baseUri = baseUri;
        _resourcePolicy = HtmlResourceUrlPolicy.Create(options.GetResourceUrlPolicy());
        _resources = resources;
        _options = options;
        _diagnostics = diagnostics;
    }

    internal static HtmlRenderFontFaceLoader Read(
        IHtmlDocument document,
        HtmlResourceSession resources,
        HtmlRenderOptions options,
        HtmlConversionLimits limits,
        HtmlDiagnosticReport diagnostics) {
        var loader = new HtmlRenderFontFaceLoader(HtmlDocumentParser.ResolveEffectiveBaseUri(document, options.BaseUri),
            resources, options, diagnostics);
        var pipelineOptions = new HtmlResourcePipelineOptions {
            Limits = limits.Clone(),
            MaxResponsiveImageCandidates = options.ResponsiveImageCandidateLimit,
            MaxResponsiveImageSizesCharacters = options.ResponsiveImageSizesCharacterLimit,
            MediaContext = options.MediaContext,
            MediaWidth = options.CssMediaWidth,
            MediaHeight = options.CssMediaHeight,
            DevicePixelRatio = options.MediaFeatures.ResolutionDpi / HtmlRenderOptions.CssPixelsPerInch,
            DefaultFontSize = options.DefaultFontSize,
            MediaFeatures = options.MediaFeatures.Clone()
        };

        foreach (IElement styleElement in document.QuerySelectorAll("style")) {
            if (!IsCssStyleElement(styleElement)
                || !HtmlComputedStyleEngine.IsApplicableMedia(
                    styleElement.GetAttribute("media") ?? string.Empty,
                    pipelineOptions.MediaContext,
                    pipelineOptions.MediaWidth!.Value,
                    pipelineOptions.MediaHeight!.Value,
                    pipelineOptions.MediaFeatures)) {
                continue;
            }

            string css = HtmlStyleElementText.Read(styleElement);
            IReadOnlyList<HtmlCssFontFaceDefinition> definitions = options.ExternalStylesheets != null && styleElement.HasAttribute("data-officeimo-source")
                ? options.ExternalStylesheets.ExtractFonts(options.ExternalStylesheets.ReuseMaterializedText(css), pipelineOptions)
                : HtmlResourcePipeline.ExtractFontFaces(css, pipelineOptions);
            foreach (HtmlCssFontFaceDefinition definition in definitions) {
                loader.Add(definition);
            }
        }

        return loader;
    }

    /// <summary>Loads every rule, with one instance of a variable font per style that the text asks for.</summary>
    internal OfficeFontFaceCollection Load(IHtmlDocument document, HtmlComputedStyleSet styles,
        HtmlCssPageRuleSet? pageRules, CancellationToken cancellationToken, out HtmlRenderFontFaceUsage usage) {
        _fonts = CreateCollection();
        _usage = usage = new HtmlRenderFontFaceUsage(_fonts, _diagnostics);
        LoadRules(document, styles, pageRules, cancellationToken);
        return _fonts;
    }

    /// <summary>Adds the instances that recomputed styles ask for, such as a weight set by a container query.</summary>
    internal void LoadAdditionalStyles(IHtmlDocument document, HtmlComputedStyleSet styles,
        HtmlCssPageRuleSet? pageRules, CancellationToken cancellationToken) {
        if (_fonts == null || _usage == null) return;
        // The next layout pass attributes its own text, because the diagnostics of this one were discarded.
        _usage.ForgetObservedText();
        if (_rules.Exists(static rule => rule.Styles.IsRange)) LoadRules(document, styles, pageRules, cancellationToken);
    }

    // Faces keep the order of their rules, whichever pass loads them. For the same style a later rule wins over an
    // earlier one, and a caller-supplied face, which has no rule, wins over both.
    private void Merge(OfficeFontFace face, int order) {
        int position = 0;
        bool replace = false, beforeCaller = true;
        for (int index = 0; index < _fonts!.Faces.Count; index++) {
            OfficeFontFace existing = _fonts.Faces[index];
            bool hasRule = _usage!.TryGetDefinitionOrder(existing, out int existingOrder);
            if (existing.Style == face.Style
                && string.Equals(existing.FamilyName, face.FamilyName, StringComparison.OrdinalIgnoreCase)
                && string.Equals(existing.ResourceFamilyName, face.ResourceFamilyName, StringComparison.OrdinalIgnoreCase)) {
                if (!hasRule || existingOrder > order) return;
                position = index;
                replace = true;
                break;
            }
            // A caller-supplied face can take the place of an earlier rule's face, so it can sit between the rules.
            if (!hasRule && string.Equals(existing.FamilyName, face.FamilyName, StringComparison.OrdinalIgnoreCase)) beforeCaller = false;
            if (hasRule && beforeCaller && existingOrder <= order) position = index + 1;
        }
        _usage!.SetDefinitionOrder(_fonts.InsertFace(position, face, replace), order);
    }

    private OfficeFontFaceCollection CreateCollection() => new() {
        FontProgramProvider = _options.Fonts?.FontProgramProvider,
        FontVariationResolver = _options.Fonts?.FontVariationResolver
    };

    private void LoadRules(IHtmlDocument document, HtmlComputedStyleSet styles,
        HtmlCssPageRuleSet? pageRules, CancellationToken cancellationToken) {
        string[] rangeFamilies = _rules.Where(static rule => rule.Styles.IsRange)
            .Select(static rule => rule.Definition.FamilyName).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        Dictionary<string, List<OfficeFontFaceDescriptor>>? requests = rangeFamilies.Length == 0 ? null
            : HtmlRenderSystemFontLoader.CollectFamilyRequests(document, styles, _options, pageRules, rangeFamilies,
                MaximumRequestsPerFamily + 1, cancellationToken);
        ILookup<string, FontFaceRule>? rules = requests == null ? null
            : _rules.ToLookup(static rule => rule.Key, StringComparer.OrdinalIgnoreCase);
        // When the rule with the best slant for a style has no usable source, the next best one supplies it.
        for (int round = 0; round < MaximumFallbackRounds; round++) {
            if (!LoadMatchingRules(requests, rules, cancellationToken) || requests == null) return;
        }
    }

    // Returns whether a rule could not supply a style.
    private bool LoadMatchingRules(Dictionary<string, List<OfficeFontFaceDescriptor>>? requests,
        ILookup<string, FontFaceRule>? rules, CancellationToken cancellationToken) {
        bool failed = false;
        for (int order = 0; order < _rules.Count; order++) {
            cancellationToken.ThrowIfCancellationRequested();
            FontFaceRule rule = _rules[order];
            var descriptors = new List<OfficeFontFaceDescriptor>();
            bool limited = false;
            if (rule.Styles.IsRange) {
                List<OfficeFontFaceDescriptor> requested = requests![rule.Definition.FamilyName];
                limited = requested.Count > MaximumRequestsPerFamily;
                foreach (OfficeFontFaceDescriptor request in requested.Take(MaximumRequestsPerFamily)) {
                    OfficeFontFaceDescriptor selected = rule.Styles.Select(request);
                    if (rule.Attempted.Contains(selected) || !HasBestSlant(rule, selected, request, rules![rule.Key])) continue;
                    if (rule.Attempted.Count >= MaximumInstancesPerRule) {
                        limited = true;
                        break;
                    }
                    rule.Attempted.Add(selected);
                    descriptors.Add(selected);
                }
            }
            if (limited) {
                ReportOnce(_diagnostics, _reported, "FontFaceInstanceLimitExceeded",
                    "Text uses more styles of a variable font than the renderer prepares. The nearest prepared style is used for the rest.",
                    rule.Definition.FamilyName, "limit=" + MaximumInstancesPerRule);
            }
            if (rule.Attempted.Count == 0) {
                // A family that no text asks for keeps one face, like a rule with a single weight.
                OfficeFontFaceDescriptor regular = rule.Styles.Select(OfficeFontFaceDescriptor.Regular);
                rule.Attempted.Add(regular);
                descriptors.Add(regular);
            }
            if (descriptors.Count == 0) continue;
            OfficeFontFaceCollection loaded = CreateCollection();
            LoadRule(rule, descriptors, loaded, order);
            foreach (OfficeFontFace face in loaded.Faces) Merge(face, order);
            // Only the styles that no source supplied are left.
            rule.Failed.UnionWith(descriptors);
            failed |= descriptors.Count > 0;
        }
        return failed;
    }

    // Upright and italic files usually declare the same weights, and only one of them serves a given style. Rules
    // that differ in weight or width all prepare it, because one can hold characters that another lacks.
    private static bool HasBestSlant(FontFaceRule rule, OfficeFontFaceDescriptor selected, OfficeFontFaceDescriptor requested,
        IEnumerable<FontFaceRule> sameCharacters) {
        return sameCharacters.All(other => {
            if (ReferenceEquals(rule, other)) return true;
            OfficeFontFaceDescriptor alternative = other.Styles.Select(requested);
            // Width counts before slant, so a rule with a worse width cannot take the style over.
            return other.Failed.Contains(alternative)
                || Compare(alternative, selected, static (face, text) => new(text.Weight, face.StretchPercent, text.Slant, text.ObliqueAngleDegrees)) > 0
                || Compare(alternative, selected, static (face, text) => new(text.Weight, text.StretchPercent, face.Slant, face.ObliqueAngleDegrees)) >= 0;
        });

        int Compare(OfficeFontFaceDescriptor left, OfficeFontFaceDescriptor right,
            Func<OfficeFontFaceDescriptor, OfficeFontFaceDescriptor, OfficeFontFaceDescriptor> keepOne) =>
            OfficeFontFaceCollection.CompareFaceDescriptors(keepOne(left, requested), keepOne(right, requested), requested);
    }

    private void Add(HtmlCssFontFaceDefinition definition) {
        if (definition.FamilyName.Length == 0) {
            ReportOnce(_diagnostics, _reported, HtmlRenderDiagnosticCodes.FontFaceInvalid,
                "An @font-face rule has no usable font-family descriptor.", definition.Source);
            return;
        }
        if (!HtmlRenderFontFaceDescriptorRange.TryParse(definition.Weight, definition.Stretch, definition.Style,
                out HtmlRenderFontFaceDescriptorRange styles)) {
            ReportOnce(_diagnostics, _reported, HtmlRenderDiagnosticCodes.FontFaceInvalid,
                "An @font-face rule has an unsupported weight, stretch, or style descriptor.",
                definition.FamilyName,
                "weight=" + definition.Weight + ";stretch=" + definition.Stretch + ";style=" + definition.Style);
            return;
        }
        OfficeFontUnicodeRangeSet ranges = OfficeFontUnicodeRangeSet.All;
        if (!string.IsNullOrWhiteSpace(definition.UnicodeRange)) {
            if (!OfficeFontUnicodeRangeSet.TryParseCss(definition.UnicodeRange, out OfficeFontUnicodeRangeSet? parsedRanges)
                || parsedRanges == null) {
                ReportOnce(_diagnostics, _reported, HtmlRenderDiagnosticCodes.FontFaceInvalid,
                    "An @font-face rule has an invalid or excessive unicode-range descriptor.",
                    definition.FamilyName,
                    definition.UnicodeRange);
                return;
            }
            ranges = parsedRanges;
        }
        _rules.Add(new FontFaceRule(definition, styles, ranges));
    }

    private sealed class FontFaceRule {
        internal FontFaceRule(HtmlCssFontFaceDefinition definition, HtmlRenderFontFaceDescriptorRange styles, OfficeFontUnicodeRangeSet ranges) {
            Definition = definition;
            Styles = styles;
            Ranges = ranges;
        }

        internal HtmlCssFontFaceDefinition Definition { get; }
        internal HtmlRenderFontFaceDescriptorRange Styles { get; }
        internal OfficeFontUnicodeRangeSet Ranges { get; }
        /// <summary>Styles whose sources were tried, so a second layout pass does not try a failed one again.</summary>
        internal HashSet<OfficeFontFaceDescriptor> Attempted { get; } = new();
        /// <summary>Styles that no source of the rule could supply.</summary>
        internal HashSet<OfficeFontFaceDescriptor> Failed { get; } = new();
        /// <summary>Groups the rules that can serve the same characters of one family.</summary>
        internal string Key => Definition.FamilyName + "\n" + Definition.UnicodeRange;
    }

    private void LoadRule(FontFaceRule rule, List<OfficeFontFaceDescriptor> descriptors, OfficeFontFaceCollection fonts, int definitionOrder) {
        HtmlCssFontFaceDefinition definition = rule.Definition;
        OfficeFontUnicodeRangeSet ranges = rule.Ranges;
        HtmlResourceSession resources = _resources;
        HtmlRenderFontFaceUsage usage = _usage!;
        var definitionDiagnostics = new HashSet<int>();
        void Report(string code, string message, string? source, string? detail = null) =>
            definitionDiagnostics.Add(ReportOnce(_diagnostics, _reported, code, message, source, detail));

        foreach (string source in definition.Urls) {
            string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(
                source,
                _baseUri,
                _resourcePolicy);
            if (resolved.Length == 0) {
                Report("FontResourceRejectedByPolicy", "A font face source was rejected by the configured URL policy.", source);
                continue;
            }

            byte[]? bytes = null;
            string contentType = string.Empty;
            if (resources.TryGet(source, resolved, out HtmlResolvedResource cached)) {
                bytes = cached.EncodedBytes;
                contentType = cached.ContentType;
            } else if (resolved.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) {
                if (!HtmlDataUri.TryParse(resolved, out HtmlDataUri dataUri)) {
                    Report(HtmlRenderDiagnosticCodes.FontDataUriInvalid, "A font data URI could not be decoded.", source);
                    continue;
                }

                long estimatedBytes;
                try {
                    estimatedBytes = dataUri.EstimateDecodedByteCount();
                } catch (FormatException) {
                    Report(HtmlRenderDiagnosticCodes.FontDataUriInvalid, "A font data URI could not be decoded.", source);
                    continue;
                }

                contentType = dataUri.MediaType;

                if (!resources.CanAcceptInlineResource(estimatedBytes, out string diagnosticCode, out string diagnosticDetail)) {
                    Report(diagnosticCode, "A font data URI exceeded the configured operation-wide resource budget.", source, diagnosticDetail);
                    continue;
                }

                if (!dataUri.TryDecodeBytes(out bytes)) {
                    Report(HtmlRenderDiagnosticCodes.FontDataUriInvalid, "A font data URI could not be decoded.", source);
                    continue;
                }

                var inlineResource = HtmlResolvedResource.FromOwnedBytes(bytes, contentType);
                if (!resources.TryAcceptInline(HtmlResourceKind.Font, resolved, inlineResource,
                        out diagnosticCode, out diagnosticDetail)) {
                    Report(diagnosticCode,
                        diagnosticCode == HtmlRenderDiagnosticCodes.ResourceContentTypeRejected
                            ? "A font face source declared an incompatible media type."
                            : "A font data URI exceeded the configured operation-wide resource budget.",
                        source, diagnosticDetail);
                    bytes = null;
                    continue;
                }
            }

            if (bytes == null) {
                continue;
            }

            if (!HtmlResourceSession.IsAcceptedContentType(HtmlResourceKind.Font, contentType)) {
                Report(HtmlRenderDiagnosticCodes.ResourceContentTypeRejected, "A font face source declared an incompatible media type.", source, contentType);
                continue;
            }

            // A later source is tried only for the styles that this one cannot supply.
            foreach (OfficeFontFaceDescriptor descriptor in descriptors.ToArray()) {
                long remainingDecodedBytes = resources.RemainingFontBytes;
                if (remainingDecodedBytes <= 0L) {
                    Report(HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded,
                        "Decoded font data exceeded the configured operation-wide resource budget.",
                        source,
                        "decodedFontBytes=" + resources.DecodedFontBytes);
                    break;
                }

                int maximumDecodedBytes = (int)Math.Min(remainingDecodedBytes, int.MaxValue);
                // Policy, media type and budget checks above run for every conversion; only the
                // parsed program of identical bytes is shared, and only when its charge fits.
                bool added = _options.OperationFontCache is { } cache
                    ? fonts.TryAddOperationFont(cache, definition.FamilyName, bytes, descriptor, ranges, maximumDecodedBytes,
                        out int acceptedDecodedBytes, out string? fontError)
                    : fonts.TryAddContentBounded(definition.FamilyName, bytes, descriptor, ranges, maximumDecodedBytes,
                        out acceptedDecodedBytes, out fontError);
                if (added) {
                    resources.AcceptDecodedFontBytes(acceptedDecodedBytes);
                    usage.DiscountRejectedSources(definitionDiagnostics);
                    descriptors.Remove(descriptor);
                    continue;
                }

                // A failed descriptor still spent work decoding this source.
                resources.AcceptDecodedFontBytes(Math.Min(maximumDecodedBytes, Math.Max(bytes.Length, acceptedDecodedBytes)));
                bool decodedLimitExceeded = fontError?.IndexOf("limit", StringComparison.OrdinalIgnoreCase) >= 0;
                Report(decodedLimitExceeded
                        ? HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded
                        : HtmlRenderDiagnosticCodes.FontFormatUnsupported,
                    decodedLimitExceeded
                        ? "Decoded font data exceeded the configured operation-wide resource budget."
                        : "A font face is not supported by the first-party font engine or the configured font-program provider.",
                    source,
                    decodedLimitExceeded
                        ? "limit=" + maximumDecodedBytes
                        : contentType);
                if (decodedLimitExceeded) break;
            }
            if (descriptors.Count == 0) return;
        }

        Report(HtmlRenderDiagnosticCodes.FontFaceUnavailable,
            "No usable source from an @font-face rule was available to the renderer.",
            definition.FamilyName,
            definition.Source);
        foreach (OfficeFontFaceDescriptor descriptor in descriptors) {
            usage.RegisterUnavailable(definition.FamilyName, descriptor, ranges, definitionOrder, definitionDiagnostics);
        }
    }

    private static bool IsCssStyleElement(IElement styleElement) {
        return HtmlResourcePipeline.IsCssStyleElement(styleElement);
    }

    private static int ReportOnce(
        HtmlDiagnosticReport diagnostics,
        Dictionary<string, int> reported,
        string code,
        string message,
        string? source,
        string? detail = null) {
        source = NormalizeDiagnosticValue(source);
        detail = NormalizeDiagnosticValue(detail);
        string key = code + "|" + (source ?? string.Empty) + "|" + (detail ?? string.Empty);
        if (reported.TryGetValue(key, out int existingIndex)) return existingIndex;
        int index = diagnostics.Count;
        diagnostics.Add(ComponentName, code, message, OfficeDiagnosticSeverity.Warning, source, detail);
        reported.Add(key, index);
        return index;
    }

    private static string? NormalizeDiagnosticValue(string? value) {
        if (string.IsNullOrEmpty(value)) {
            return value;
        }

        if (value!.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) {
            int comma = value.IndexOf(',');
            string prefix = comma > 0 ? value.Substring(0, Math.Min(comma, 160)) : "data:";
            return prefix + ",... (" + value.Length + " chars)";
        }

        const int maximumLength = 512;
        return value.Length <= maximumLength ? value : value.Substring(0, maximumLength) + "...";
    }
}
