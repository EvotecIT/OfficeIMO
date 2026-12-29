using OfficeIMO.Core.Internal;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

public sealed partial class HtmlConversionDocument {
    private static IEnumerable<OfficeDiagnostic> LoadDiagnostics(HtmlConversionDocument document) =>
        document.Diagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, lossKind: d.LossKind));

    /// <summary>
    /// Parses HTML and builds a shared conversion document with logical, style, resource, and normalized-output evidence.
    /// </summary>
    /// <param name="text">HTML source text.</param>
    /// <param name="options">Parsing and trust options. <see langword="null"/> uses the default options; pass <see cref="HtmlLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Token that cancels parsing.</param>
    public static HtmlConversionDocument Parse(string text, HtmlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("HTML", options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(text);

        HtmlLoadOptions resolved = options?.Clone() ?? new HtmlLoadOptions();
        resolved.OnReport = null;
        resolved.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        HtmlConversionInputGuard.ValidateSource(text, resolved.Limits);
        // Keep the existing provider's retained native tree until owned nodes are requested.
        // This avoids eagerly duplicating the DOM for render-only and semantic-only callers.
        Dom.HtmlDocument? sourceSnapshot = null;
        IHtmlDocument document;
        if (ReferenceEquals(resolved.ParserProvider, Providers.AngleSharpHtmlParser.Instance)) {
            document = HtmlConversionInputGuard.ParseDocument(text, resolved.Limits, cancellationToken);
        } else {
            try {
                sourceSnapshot = resolved.ParserProvider.ParseDocument(text, new Dom.HtmlParseOptions {
                    MaxInputCharacters = resolved.Limits.MaxInputCharacters,
                    MaxNodes = resolved.Limits.MaxHtmlNodes,
                    MaxDepth = resolved.Limits.MaxHtmlDepth
                }, cancellationToken) ?? throw new InvalidOperationException("The HTML parser provider returned no document.");
            } catch (HtmlLimitExceededException exception) {
                throw HtmlLimitConversion.ToConversionLimit(exception);
            }
            sourceSnapshot = HtmlConversionInputGuard.CaptureOwnedTree(sourceSnapshot, resolved.Limits, cancellationToken);
            document = NativeDomBridge.GetNativeDocument(sourceSnapshot, cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        HtmlConversionInputGuard.ValidateDocument(document, resolved.Limits, cancellationToken);
        // The parser creates a base element only from a tag in the text; another provider may add one of its own.
        Uri? baseUri = sourceSnapshot == null && text.IndexOf("<base", StringComparison.OrdinalIgnoreCase) < 0
            ? resolved.BaseUri
            : HtmlDocumentParser.ResolveEffectiveBaseUri(document, resolved.BaseUri);
        cancellationToken.ThrowIfCancellationRequested();
        return new HtmlConversionDocument(text, document, resolved, baseUri, sourceSnapshot);
    }, LoadDiagnostics);

    /// <summary>Creates a conversion snapshot from an owned tree without reparsing its serialized markup.</summary>
    /// <param name="document">Owned tree to capture. It is copied; later edits to it do not change the snapshot.</param>
    /// <param name="options">Trust and limit options. <see langword="null"/> uses the default options; pass <see cref="HtmlLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Token that cancels validation, cloning, projection and serialization.</param>
    public static HtmlConversionDocument FromDocument(Dom.HtmlDocument document, HtmlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("HTML", options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(document);
        HtmlLoadOptions resolved = options?.Clone() ?? new HtmlLoadOptions();
        resolved.OnReport = null;
        resolved.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        Dom.HtmlDocument snapshot = HtmlConversionInputGuard.CaptureOwnedTree(document, resolved.Limits, cancellationToken);
        IHtmlDocument native = NativeDomBridge.GetNativeDocument(snapshot, cancellationToken);
        HtmlConversionInputGuard.ValidateDocument(native, resolved.Limits, cancellationToken);
        string source = HtmlConversionSourceWriter.Serialize(native, resolved.Limits, cancellationToken);
        Uri? baseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(native, resolved.BaseUri);
        cancellationToken.ThrowIfCancellationRequested();
        return new HtmlConversionDocument(source, native, resolved, baseUri, snapshot);
    }, LoadDiagnostics);

    /// <summary>Edits an independent source snapshot and retains this conversion's trust, resource and fidelity options.</summary>
    public HtmlConversionDocument Edit(Action<Dom.HtmlDocument> edit) {
        ArgumentNullException.ThrowIfNull(edit);
        Dom.HtmlDocument clone = Document.CloneAttached();
        try { edit(clone); return FromDocument(clone, _options); }
        finally { clone.Freeze(); }
    }

    /// <summary>
    /// Gives low-level analysis helpers an independent source DOM while retaining the same bounded
    /// parser entry point as converters. The returned DOM may be safely mutated by the caller.
    /// </summary>
    internal static IHtmlDocument ParseSourceDocumentForAnalysis(string html) =>
        ParseSourceDocumentForAnalysis(html, HtmlConversionLimits.Default);

    /// <summary>Parses a low-level analysis clone using the caller's resolved shared limits.</summary>
    internal static IHtmlDocument ParseSourceDocumentForAnalysis(string html, HtmlConversionLimits limits) =>
        Parse(
            html,
            new HtmlLoadOptions {
                IncludeNormalizedHtml = false,
                Limits = (limits ?? HtmlConversionLimits.Default).Clone()
            })
        .CreateSourceDocumentForConversion();

    private static HtmlNormalizationOptions ConfigureNormalization(IHtmlDocument document, HtmlLoadOptions options) {
        HtmlNormalizationOptions source = options.NormalizationOptions ?? new HtmlNormalizationOptions();
        return new HtmlNormalizationOptions {
            BaseUri = source.BaseUri ?? HtmlDocumentParser.ResolveEffectiveBaseUri(document, options.BaseUri),
            BaseElementBaseUri = source.BaseElementBaseUri ?? source.BaseUri ?? options.BaseUri,
            UrlPolicy = (options.UrlPolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile()).Clone(),
            ResourceUrlPolicy = (options.ResourceUrlPolicy ?? HtmlUrlPolicy.CreateEmbeddedResourceProfile()).Clone(),
            Limits = options.Limits.Clone(),
            MaxResponsiveImageCandidates = options.Limits.MaxResponsiveImageCandidates,
            BodyContentsOnly = options.BodyContentsOnly,
            PreserveComments = source.PreserveComments,
            PreserveStyleElements = source.PreserveStyleElements,
            RemoveEventHandlerAttributes = source.RemoveEventHandlerAttributes,
            CollapseTextWhitespace = source.CollapseTextWhitespace
        };
    }

    private static HtmlNormalizationOptions ConfigureAdapterNormalization(IHtmlDocument document, HtmlLoadOptions options) {
        HtmlNormalizationOptions normalization = ConfigureNormalization(document, options);
        HtmlNormalizationOptions source = options.NormalizationOptions ?? new HtmlNormalizationOptions();
        normalization.BaseElementBaseUri = source.BaseElementBaseUri ?? source.BaseUri ?? options.BaseUri;
        normalization.BodyContentsOnly = false;
        // Target adapters still need source comments and significant whitespace so they can
        // apply their own supported-feature and diagnostic policies. The normalized review
        // representation may remain compact, but the adapter DOM must not be lossy.
        normalization.PreserveComments = true;
        normalization.PreserveSkippedElementMarkers = true;
        normalization.PreserveStyleElements = true;
        normalization.CollapseTextWhitespace = false;
        return normalization;
    }
}
