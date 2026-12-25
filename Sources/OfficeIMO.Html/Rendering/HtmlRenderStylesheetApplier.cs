using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

internal static class HtmlRenderStylesheetApplier {
    private const string ComponentName = "OfficeIMO.Html.Renderer";

    internal static HtmlCssByteBudget CreateBudget(
        IHtmlDocument document,
        HtmlConversionLimits limits,
        HtmlRenderOptions options) {
        var budget = new HtmlCssByteBudget(limits);
        string? preferredSet = FindPreferredStylesheetSet(document, options);
        foreach (IElement style in document.QuerySelectorAll("style")) {
            if (!IsApplicableStyleElement(style, options, preferredSet)) continue;
            budget.ReserveOrThrow(HtmlStyleElementText.Read(style) ?? string.Empty);
        }

        return budget;
    }

    internal static void Apply(
        IHtmlDocument document,
        HtmlResourceSession resources,
        HtmlRenderOptions options,
        HtmlConversionLimits limits,
        HtmlCssByteBudget cssBudget,
        HtmlDiagnosticReport diagnostics) {
        var reportedCycles = new HashSet<string>(HtmlResourceIdentityComparer.Instance);
        string? preferredSet = FindPreferredStylesheetSet(document, options);
        Uri? documentBaseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(document, options.BaseUri);
        if (documentBaseUri != null) {
            foreach (IElement inlineStyle in document.QuerySelectorAll("style")) {
                if (!IsApplicableStyleElement(inlineStyle, options, preferredSet)) continue;
                string css = HtmlStyleElementText.Read(inlineStyle) ?? string.Empty;
                if (!HtmlResourcePipeline.HasCssImportAtRule(css)) continue;
                string expanded = ExpandImports(
                    css,
                    documentBaseUri,
                    resources,
                    options,
                    limits,
                    diagnostics,
                    new HashSet<string>(HtmlResourceIdentityComparer.Instance),
                    reportedCycles,
                    cssBudget);
                // Imported rules of a shadow tree name its host and slots like the rules that import them.
                inlineStyle.TextContent = inlineStyle.GetAttribute(HtmlShadowScope.TreeAttribute) is { } tree
                    ? HtmlShadowScope.RewriteSelectors(expanded, tree) : expanded;
            }
        }
        foreach (IElement link in document.QuerySelectorAll("link[href]")) {
            if (!IsApplicableStylesheetLink(link, options, preferredSet)) continue;

            string source = link.GetAttribute("href") ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(link.GetAttribute("integrity"))) {
                diagnostics.Add(
                    ComponentName,
                    global::OfficeIMO.OfficeDiagnosticCodes.StylesheetResourceRejectedByPolicy,
                    "A linked stylesheet was not applied because subresource integrity metadata cannot be verified by the bounded package resolver.",
                    OfficeDiagnosticSeverity.Error,
                    source,
                    "integrity",
                    OfficeConversionLossKind.Omission);
                continue;
            }
            string? resolvedSource = resources.TryGetResolvedSource(source, null, out string resolved)
                ? resolved
                : null;
            if (resources.WasStylesheetRejected(source, resolvedSource)) {
                continue;
            }

            if (!resources.TryGet(source, null, out HtmlResolvedResource resource)) {
                continue;
            }

            if (!resource.TryGetStylesheetText(out string css)) {
                diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.StylesheetEncodingUnsupported,
                    "A resolved stylesheet could not be decoded as UTF-8 or BOM-declared UTF-16 CSS text.",
                    OfficeDiagnosticSeverity.Warning,
                    source,
                    resource.ContentType);
                continue;
            }

            if (!resources.WasStylesheetBudgeted(source, resolvedSource)
                && !TryReserveCss(cssBudget, resource.EncodedBytes.LongLength, source, diagnostics)) {
                continue;
            }

            if (resolvedSource != null
                && Uri.TryCreate(resolvedSource, UriKind.Absolute, out Uri? stylesheetUri)) {
                css = ExpandImports(
                    css,
                    stylesheetUri,
                    resources,
                    options,
                    limits,
                    diagnostics,
                    new HashSet<string>(HtmlResourceIdentityComparer.Instance),
                    reportedCycles,
                    cssBudget);
            }

            IElement style = document.CreateElement("style");
            style.TextContent = options.ExternalStylesheets?.ReuseMaterializedText(css) ?? css;
            style.SetAttribute("data-officeimo-source", source);
            string media = link.GetAttribute("media") ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(media)) {
                style.SetAttribute("media", media);
            }

            INode? parent = link.Parent;
            if (parent == null) {
                continue;
            }

            INode? next = link.NextSibling;
            if (next == null) {
                parent.AppendChild(style);
            } else {
                parent.InsertBefore(style, next);
            }
        }
    }

    private static string ExpandImports(
        string css,
        Uri stylesheetUri,
        HtmlResourceSession resources,
        HtmlRenderOptions options,
        HtmlConversionLimits limits,
        HtmlDiagnosticReport diagnostics,
        HashSet<string> activeStylesheets,
        HashSet<string> reportedCycles,
        HtmlCssByteBudget cssBudget) {
        string currentKey = stylesheetUri.AbsoluteUri;
        if (!activeStylesheets.Add(currentKey)) {
            ReportCycle(diagnostics, reportedCycles, currentKey);
            return string.Empty;
        }

        var resourceOptions = new HtmlResourcePipelineOptions {
            ResourceUrlPolicy = options.GetResourceUrlPolicy().Clone(),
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
        HtmlExternalStylesheetAnalysis analysis = options.ExternalStylesheets?.Analyze(css, stylesheetUri, resourceOptions, includeInactiveResources: false)
            ?? HtmlResourcePipeline.AnalyzeExternalStylesheet(css, stylesheetUri, resourceOptions);
        if (analysis.Imports.Count == 0 && options.ExternalStylesheets != null) {
            activeStylesheets.Remove(currentKey);
            return HtmlResourcePipeline.RebaseExternalStylesheetUrls(analysis.Css, stylesheetUri, options.GetResourceUrlPolicy(),
                resources, options.ExternalStylesheets);
        }
        var builder = new System.Text.StringBuilder(analysis.Css);
        for (int index = analysis.Imports.Count - 1; index >= 0; index--) {
            HtmlExternalStylesheetImport import = analysis.Imports[index];
            string replacement = string.Empty;
            HtmlResourceReference reference = import.Reference;
            if (import.IsApplicable && import.HasLayerCondition) {
                diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.StylesheetImportLayerUnsupported,
                    "A layered stylesheet import was not flattened because doing so would change cascade priority.",
                    OfficeDiagnosticSeverity.Error,
                    reference.Source,
                    stylesheetUri.AbsoluteUri,
                    OfficeConversionLossKind.Omission);
            } else if (import.IsApplicable
                && reference.IsAllowed
                && !resources.WasStylesheetRejected(reference.Source, reference.ResolvedSource)
                && resources.TryGet(reference.Source, reference.ResolvedSource, out HtmlResolvedResource importedResource)
                && Uri.TryCreate(reference.ResolvedSource, UriKind.Absolute, out Uri? importedUri)) {
                if (importedResource.FinalUri?.IsAbsoluteUri == true) importedUri = importedResource.FinalUri;
                if (activeStylesheets.Contains(importedUri.AbsoluteUri)) {
                    ReportCycle(diagnostics, reportedCycles, importedUri.AbsoluteUri);
                } else if (importedResource.TryGetStylesheetText(out string importedCss)) {
                    if (resources.WasStylesheetBudgeted(reference.Source, reference.ResolvedSource)
                        || TryReserveCss(cssBudget, importedResource.EncodedBytes.LongLength, reference.Source, diagnostics)) {
                        replacement = ExpandImports(importedCss, importedUri, resources, options, limits, diagnostics, activeStylesheets, reportedCycles, cssBudget);
                    }
                } else {
                    diagnostics.Add(
                        ComponentName,
                        HtmlRenderDiagnosticCodes.StylesheetEncodingUnsupported,
                        "An imported stylesheet could not be decoded as UTF-8 or BOM-declared UTF-16 CSS text.",
                        OfficeDiagnosticSeverity.Warning,
                        reference.Source,
                        importedResource.ContentType);
                }
            }

            builder.Remove(import.Start, import.End - import.Start);
            builder.Insert(import.Start, replacement);
        }

        activeStylesheets.Remove(currentKey);
        return HtmlResourcePipeline.RebaseExternalStylesheetUrls(
            builder.ToString(),
            stylesheetUri,
            options.GetResourceUrlPolicy(), resources, options.ExternalStylesheets);
    }

    internal static bool TryReserveCss(
        HtmlCssByteBudget budget,
        long encodedByteCount,
        string source,
        HtmlDiagnosticReport diagnostics) {
        if (budget.TryReserve(encodedByteCount, out OfficeLimitExceededException? exception)) return true;
        diagnostics.Add(
            ComponentName,
            exception!.Code!,
            "A resolved stylesheet was omitted because it exceeded the shared CSS byte budget.",
            OfficeDiagnosticSeverity.Error,
            source,
            exception.LimitName + ": " + exception.Detail,
            OfficeConversionLossKind.Omission);
        return false;
    }

    private static void ReportCycle(HtmlDiagnosticReport diagnostics, HashSet<string> reportedCycles, string source) {
        if (!reportedCycles.Add(source)) {
            return;
        }

        diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.StylesheetImportCycle,
            "A recursive stylesheet import cycle was suppressed.",
            OfficeDiagnosticSeverity.Warning,
            source);
    }

    private static bool IsStylesheetLink(IElement link) {
        if (!HtmlResourcePipeline.IsHtmlNamespaceElement(link)) return false;
        string rel = link.GetAttribute("rel") ?? string.Empty;
        foreach (string token in rel.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (string.Equals(token, "stylesheet", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    private static bool IsAlternateStylesheetLink(IElement link) {
        string rel = link.GetAttribute("rel") ?? string.Empty;
        return rel.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries)
            .Any(token => string.Equals(token, "alternate", StringComparison.OrdinalIgnoreCase));
    }

    internal static bool IsApplicableStylesheetLink(IElement link, HtmlRenderOptions options) {
        ArgumentNullException.ThrowIfNull(link);
        ArgumentNullException.ThrowIfNull(options);
        if (!IsStylesheetLinkCandidate(link, options)) return false;
        string? title = NormalizeStylesheetSetTitle(link.GetAttribute("title"));
        return IsApplicableStylesheetLink(link, options,
            title == null || link.Owner == null ? null : FindPreferredStylesheetSet(link.Owner, options));
    }

    internal static bool IsApplicableStylesheetLink(IElement link, HtmlRenderOptions options, string? preferredSet) {
        ArgumentNullException.ThrowIfNull(link);
        ArgumentNullException.ThrowIfNull(options);
        if (!IsStylesheetLinkCandidate(link, options)) return false;

        string? title = NormalizeStylesheetSetTitle(link.GetAttribute("title"));
        return title == null
            ? !IsAlternateStylesheetLink(link)
            : string.Equals(title, preferredSet, StringComparison.Ordinal);
    }

    internal static bool IsApplicableStyleElement(IElement styleElement, HtmlRenderOptions options) {
        ArgumentNullException.ThrowIfNull(styleElement);
        ArgumentNullException.ThrowIfNull(options);
        if (!IsStyleElementCandidate(styleElement, options)) return false;
        string? title = NormalizeStylesheetSetTitle(styleElement.GetAttribute("title"));
        return IsApplicableStyleElement(styleElement, options,
            title == null || styleElement.Owner == null ? null : FindPreferredStylesheetSet(styleElement.Owner, options));
    }

    internal static bool IsApplicableStyleElement(IElement styleElement, HtmlRenderOptions options, string? preferredSet) {
        ArgumentNullException.ThrowIfNull(styleElement);
        ArgumentNullException.ThrowIfNull(options);
        if (!IsStyleElementCandidate(styleElement, options)) return false;

        string? title = NormalizeStylesheetSetTitle(styleElement.GetAttribute("title"));
        return title == null
            || string.Equals(title, preferredSet, StringComparison.Ordinal);
    }

    internal static bool IsPreferredStylesheetSetDeclaration(IElement element, HtmlRenderOptions options) {
        ArgumentNullException.ThrowIfNull(element);
        ArgumentNullException.ThrowIfNull(options);
        string? title = NormalizeStylesheetSetTitle(element.GetAttribute("title"));
        if (title == null) return false;
        if (string.Equals(element.LocalName, "link", StringComparison.OrdinalIgnoreCase)) {
            return IsStylesheetLinkCandidate(element, options) && !IsAlternateStylesheetLink(element);
        }
        return string.Equals(element.LocalName, "style", StringComparison.OrdinalIgnoreCase)
            && IsStyleElementCandidate(element, options);
    }

    internal static bool HasSelectableAlternateStylesheetSet(IHtmlDocument document, HtmlRenderOptions options) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(options);
        string? preferredSet = FindPreferredStylesheetSet(document, options);
        foreach (IElement element in document.QuerySelectorAll("link[href], style")) {
            if (NormalizeStylesheetSetTitle(element.GetAttribute("title")) == null) continue;
            if (string.Equals(element.LocalName, "link", StringComparison.OrdinalIgnoreCase)) {
                if (IsStylesheetLinkCandidate(element, options) && !IsApplicableStylesheetLink(element, options, preferredSet)) return true;
                continue;
            }
            if (string.Equals(element.LocalName, "style", StringComparison.OrdinalIgnoreCase)
                && IsStyleElementCandidate(element, options)
                && !IsApplicableStyleElement(element, options, preferredSet)) return true;
        }
        return false;
    }

    internal static string? FindPreferredStylesheetSet(IDocument document, HtmlRenderOptions options) {
        foreach (IElement candidate in document.QuerySelectorAll("link[href], style")) {
            if (!IsPreferredStylesheetSetDeclaration(candidate, options)) continue;
            return NormalizeStylesheetSetTitle(candidate.GetAttribute("title"));
        }
        return null;
    }

    private static bool IsStylesheetLinkCandidate(IElement link, HtmlRenderOptions options) =>
        IsStylesheetLink(link)
        && !link.HasAttribute("disabled")
        && HtmlResourcePipeline.IsCssStylesheetType(link.GetAttribute("type"))
        && IsApplicableMedia(link.GetAttribute("media") ?? string.Empty, options);

    private static bool IsStyleElementCandidate(IElement styleElement, HtmlRenderOptions options) =>
        HtmlResourcePipeline.IsCssStyleElement(styleElement)
        && IsApplicableMedia(styleElement.GetAttribute("media") ?? string.Empty, options);

    private static string? NormalizeStylesheetSetTitle(string? title) {
        string normalized = title?.Trim() ?? string.Empty;
        return normalized.Length == 0 ? null : normalized;
    }

    private static bool IsApplicableMedia(string mediaText, HtmlRenderOptions options) {
        double? width = options.CssMediaWidth;
        double? height = options.CssMediaHeight;
        return width.HasValue && height.HasValue
            ? HtmlComputedStyleEngine.IsApplicableMedia(
                mediaText,
                options.MediaContext,
                width.Value,
                height.Value,
                options.MediaFeatures)
            : HtmlComputedStyleEngine.IsApplicableMedia(mediaText, options.MediaContext, options.MediaFeatures);
    }
}
