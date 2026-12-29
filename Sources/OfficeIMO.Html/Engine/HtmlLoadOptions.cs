namespace OfficeIMO.Html;

/// <summary>
/// Options for building the shared OfficeIMO HTML conversion document.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class HtmlLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Inert parser supplying the document contract. The current provider is retained by default.</summary>
    public Dom.IHtmlParserProvider ParserProvider { get; set; } = HtmlDocumentEngine.Default.ParserProvider;
    /// <summary>Charset labels used when loading source HTML bytes. Explicit encodings override sniffing.
    /// External resource decoders use their own configured/default provider.</summary>
    public Dom.IHtmlEncodingProvider EncodingProvider { get; set; } = Providers.AngleSharpEncodingProvider.Instance;
    /// <summary>Encoding used to decode source bytes when loading from a file or stream. When <see langword="null"/>
    /// (the default), the encoding is detected from the byte order mark and the document's charset declaration
    /// through <see cref="EncodingProvider"/>. Ignored when parsing a string.</summary>
    public Encoding? Encoding { get; set; }
    private HtmlInputTrust _trust = HtmlInputTrust.Untrusted;
    private HtmlUrlPolicy _urlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile();
    private HtmlUrlPolicy _resourceUrlPolicy = CreateResourcePolicy(HtmlUrlPolicy.CreateWebOnlyProfile());
    private HtmlConversionLimits _limits = HtmlConversionLimits.Default;
    private bool _urlPolicyExplicit;
    private bool _resourceUrlPolicyExplicit;
    private bool _limitsExplicit;

    /// <summary>Creates bounded, web-only options for untrusted HTML. They match the defaults, except that
    /// <see cref="HtmlConversionLimits.UntrustedDefaults"/> replaces the larger default limits.</summary>
    public static HtmlLoadOptions UntrustedDefaults => new HtmlLoadOptions { Limits = HtmlConversionLimits.UntrustedDefaults };

    /// <summary>Creates compatibility-oriented defaults for caller-trusted HTML.</summary>
    public static HtmlLoadOptions CreateTrustedProfile() => new HtmlLoadOptions {
        Trust = HtmlInputTrust.Trusted,
        UrlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile(),
        Limits = new HtmlConversionLimits()
    };

    /// <summary>Conversion profile the document should advertise to downstream adapters.</summary>
    public HtmlConversionProfile Profile { get; set; } = HtmlConversionProfile.Semantic;

    /// <summary>
    /// Caller-assigned input trust boundary. This is independent from the semantic or visual fidelity profile.
    /// </summary>
    public HtmlInputTrust Trust {
        get => _trust;
        set {
            _trust = value;
            if (!_urlPolicyExplicit) _urlPolicy = ResolveDefaultUrlPolicy(value);
            if (!_resourceUrlPolicyExplicit) _resourceUrlPolicy = CreateResourcePolicy(_urlPolicy);
            if (!_limitsExplicit) _limits = ResolveDefaultLimits(value);
        }
    }

    /// <summary>Optional base URI used for URL normalization and resource planning.</summary>
    public Uri? BaseUri { get; set; }

    // The file the document was loaded from, when it was. Local resources are bounded by its directory,
    // whatever base URI resolves the references.
    internal Uri? SourceFileUri { get; set; }

    /// <summary>URL policy used for hyperlinks, navigation targets, and normalized HTML output.</summary>
    public HtmlUrlPolicy UrlPolicy {
        get => _urlPolicy;
        set {
            _urlPolicy = value ?? ResolveDefaultUrlPolicy(Trust);
            _urlPolicyExplicit = value != null;
            if (!_resourceUrlPolicyExplicit) _resourceUrlPolicy = CreateResourcePolicy(_urlPolicy);
        }
    }

    /// <summary>Separate URL policy for images, stylesheets, fonts, media, and other non-navigation resources.</summary>
    public HtmlUrlPolicy ResourceUrlPolicy {
        get => _resourceUrlPolicy;
        set {
            _resourceUrlPolicy = value ?? ResolveDefaultResourceUrlPolicy(Trust);
            _resourceUrlPolicyExplicit = value != null;
        }
    }

    /// <summary>Shared limits applied before logical, style, resource, normalization, or adapter work.</summary>
    public HtmlConversionLimits Limits {
        get => _limits;
        set {
            _limits = value ?? ResolveDefaultLimits(Trust);
            _limitsExplicit = value != null;
        }
    }

    /// <summary>When true, logical analysis and normalized output use body contents as the conversion root.</summary>
    public bool BodyContentsOnly { get; set; } = true;

    /// <summary>When true, the builder emits a normalized HTML representation alongside the source HTML.</summary>
    public bool IncludeNormalizedHtml { get; set; } = true;

    /// <summary>Options used when producing normalized HTML.</summary>
    public HtmlNormalizationOptions NormalizationOptions {
        get => _normalizationOptions ??= new HtmlNormalizationOptions();
        set => _normalizationOptions = value;
    }

    private HtmlNormalizationOptions? _normalizationOptions;

    /// <summary>Creates a resource-pipeline options snapshot from this conversion-document configuration.</summary>
    public HtmlResourcePipelineOptions ToResourcePipelineOptions() {
        return new HtmlResourcePipelineOptions {
            BaseUri = BaseUri,
            UrlPolicy = (UrlPolicy ?? ResolveDefaultUrlPolicy(Trust)).Clone(),
            ResourceUrlPolicy = (ResourceUrlPolicy ?? ResolveDefaultResourceUrlPolicy(Trust)).Clone(),
            Limits = (Limits ?? HtmlConversionLimits.Default).Clone(),
            MaxResponsiveImageCandidates = (Limits ?? HtmlConversionLimits.Default).MaxResponsiveImageCandidates,
            MediaContext = Profile == HtmlConversionProfile.HighFidelityPrint
                ? HtmlCssMediaContext.Print
                : HtmlCssMediaContext.Screen
        };
    }

    /// <summary>Creates an independent options snapshot that can be safely adjusted for one load operation.</summary>
    public HtmlLoadOptions Clone() {
        HtmlNormalizationOptions? normalization = _normalizationOptions;
        var clone = new HtmlLoadOptions {
            OnReport = OnReport,
            ParserProvider = ParserProvider,
            EncodingProvider = EncodingProvider,
            Encoding = Encoding is { IsReadOnly: false } ? (System.Text.Encoding)Encoding.Clone() : Encoding,
            Profile = Profile,
            Trust = Trust,
            BaseUri = BaseUri,
            UrlPolicy = (UrlPolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile()).Clone(),
            ResourceUrlPolicy = (ResourceUrlPolicy ?? ResolveDefaultResourceUrlPolicy(Trust)).Clone(),
            Limits = (Limits ?? ResolveDefaultLimits(Trust)).Clone(),
            BodyContentsOnly = BodyContentsOnly,
            IncludeNormalizedHtml = IncludeNormalizedHtml,
            _normalizationOptions = normalization == null ? null : new HtmlNormalizationOptions {
                BaseUri = normalization.BaseUri,
                BaseElementBaseUri = normalization.BaseElementBaseUri,
                UrlPolicy = (normalization.UrlPolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile()).Clone(),
                ResourceUrlPolicy = normalization.ResourceUrlPolicy?.Clone(),
                Limits = (normalization.Limits ?? ResolveDefaultLimits(Trust)).Clone(),
                MaxResponsiveImageCandidates = normalization.MaxResponsiveImageCandidates,
                BodyContentsOnly = normalization.BodyContentsOnly,
                PreserveComments = normalization.PreserveComments,
                PreserveSkippedElementMarkers = normalization.PreserveSkippedElementMarkers,
                PreserveStyleElements = normalization.PreserveStyleElements,
                RemoveEventHandlerAttributes = normalization.RemoveEventHandlerAttributes,
                CollapseTextWhitespace = normalization.CollapseTextWhitespace
            }
        };
        clone.SourceFileUri = SourceFileUri;
        // A snapshot keeps whether the caller chose these values or they are the trust defaults.
        clone._urlPolicyExplicit = _urlPolicyExplicit;
        clone._resourceUrlPolicyExplicit = _resourceUrlPolicyExplicit;
        clone._limitsExplicit = _limitsExplicit;
        return clone;
    }

    /// <summary>True when the caller set neither <see cref="UrlPolicy"/> nor <see cref="ResourceUrlPolicy"/>.</summary>
    internal bool UsesDefaultResourceUrlPolicy => !_urlPolicyExplicit && !_resourceUrlPolicyExplicit;

    internal void Validate() {
        ArgumentNullException.ThrowIfNull(ParserProvider);
        ArgumentNullException.ThrowIfNull(EncodingProvider);
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(Trust)) throw new ArgumentOutOfRangeException(nameof(Trust));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(Profile)) throw new ArgumentOutOfRangeException(nameof(Profile));
        (Limits ?? ResolveDefaultLimits(Trust)).Validate();
    }

    private static HtmlConversionLimits ResolveDefaultLimits(HtmlInputTrust trust) =>
        trust == HtmlInputTrust.Trusted
            ? new HtmlConversionLimits()
            : HtmlConversionLimits.Default;

    private static HtmlUrlPolicy ResolveDefaultUrlPolicy(HtmlInputTrust trust) =>
        trust == HtmlInputTrust.Trusted
            ? HtmlUrlPolicy.CreateOfficeIMOProfile()
            : HtmlUrlPolicy.CreateWebOnlyProfile();

    private static HtmlUrlPolicy ResolveDefaultResourceUrlPolicy(HtmlInputTrust trust) =>
        CreateResourcePolicy(ResolveDefaultUrlPolicy(trust));

    private static HtmlUrlPolicy CreateResourcePolicy(HtmlUrlPolicy hyperlinkPolicy) {
        HtmlUrlPolicy resourcePolicy = HtmlResourceUrlPolicy.Create(hyperlinkPolicy);
        // Data URLs are not safe navigation targets, but bounded embedded resources are a core
        // offline conversion path. External HTTP(S) resources still require an explicit resolver.
        resourcePolicy.AllowDataUrls = true;
        if (resourcePolicy.RestrictUrlSchemes) resourcePolicy.AllowScheme("data");
        return resourcePolicy;
    }
}
