namespace OfficeIMO.Html;

/// <summary>
/// Shared URL policy used by OfficeIMO HTML ingestion adapters before links or resource references are materialized.
/// </summary>
public sealed class HtmlUrlPolicy {
    private static readonly string[] DefaultSchemes = { Uri.UriSchemeHttp, Uri.UriSchemeHttps, Uri.UriSchemeMailto };
    private static readonly string[] HyperlinkSchemes = { Uri.UriSchemeHttp, Uri.UriSchemeHttps, Uri.UriSchemeMailto, "tel" };

    // The allowed schemes: a list that copies of the policy share and never change, until a caller asks for the
    // set and may edit it. Policies are copied at every conversion boundary, and most are never edited.
    private string[] _sharedSchemes = DefaultSchemes;
    private HashSet<string>? _schemes;
    private Func<string, string?>? _composedResolvedUrlTransform;
    private HtmlUrlPolicy? _resolvedUrlTransformPrefix;

    /// <summary>
    /// Creates the default OfficeIMO URL policy for trusted compatibility-oriented HTML ingestion.
    /// </summary>
    public static HtmlUrlPolicy CreateOfficeIMOProfile() => new HtmlUrlPolicy();

    /// <summary>
    /// Creates a hyperlink policy that rejects script, file, and data URLs while allowing common web, mail, and telephone links.
    /// </summary>
    public static HtmlUrlPolicy CreateHyperlinkProfile() => new HtmlUrlPolicy {
        DisallowFileUrls = true,
        AllowDataUrls = false,
        RestrictUrlSchemes = true,
        _sharedSchemes = HyperlinkSchemes
    };

    /// <summary>
    /// Creates a restrictive web-only policy that accepts only HTTP, HTTPS, mail, and telephone links.
    /// </summary>
    public static HtmlUrlPolicy CreateWebOnlyProfile() => new HtmlUrlPolicy {
        DisallowFileUrls = true,
        AllowDataUrls = false,
        RestrictUrlSchemes = true,
        _sharedSchemes = HyperlinkSchemes
    };

    /// <summary>
    /// Creates a resource policy that accepts only HTTP and HTTPS network references.
    /// Mail, telephone, script, file, and data URLs are rejected.
    /// </summary>
    public static HtmlUrlPolicy CreateWebResourceProfile() {
        var policy = new HtmlUrlPolicy {
            DisallowFileUrls = true,
            AllowMailtoUrls = false,
            AllowDataUrls = false,
            RestrictUrlSchemes = true
        };
        policy.AllowedUrlSchemes.Clear();
        policy.AllowedUrlSchemes.Add(Uri.UriSchemeHttp);
        policy.AllowedUrlSchemes.Add(Uri.UriSchemeHttps);
        return policy;
    }

    /// <summary>
    /// Creates an offline resource policy that accepts bounded embedded data while rejecting file and network schemes.
    /// </summary>
    public static HtmlUrlPolicy CreateEmbeddedResourceProfile() {
        var policy = new HtmlUrlPolicy {
            DisallowFileUrls = true,
            AllowMailtoUrls = false,
            AllowDataUrls = true,
            AllowProtocolRelativeUrls = false,
            RestrictUrlSchemes = true
        };
        policy.AllowedUrlSchemes.Clear();
        policy.AllowedUrlSchemes.Add("data");
        return policy;
    }

    /// <summary>
    /// When true, script-like URL schemes such as <c>javascript:</c> and <c>vbscript:</c> are rejected.
    /// </summary>
    public bool DisallowScriptUrls { get; set; } = true;

    /// <summary>
    /// When true, <c>file:</c> URLs and Windows drive-path URL targets are rejected.
    /// </summary>
    public bool DisallowFileUrls { get; set; }

    /// <summary>
    /// When false, <c>mailto:</c> URLs are rejected.
    /// </summary>
    public bool AllowMailtoUrls { get; set; } = true;

    /// <summary>
    /// When false, <c>data:</c> URLs are rejected.
    /// </summary>
    public bool AllowDataUrls { get; set; } = true;

    /// <summary>
    /// When false, protocol-relative URLs such as <c>//example.com/image.png</c> are rejected unless callers resolve them first.
    /// </summary>
    public bool AllowProtocolRelativeUrls { get; set; } = true;

    /// <summary>
    /// When true, absolute URLs must use a scheme listed in <see cref="AllowedUrlSchemes"/>.
    /// Relative URLs and fragments are still allowed by the evaluator.
    /// </summary>
    public bool RestrictUrlSchemes { get; set; }

    /// <summary>
    /// Optional trusted transform applied after a URL passes policy checks and base-URI resolution.
    /// Return <see langword="null"/> or an empty string to reject the resolved URL. Transformed
    /// values are checked against this policy again before use.
    /// </summary>
    public Func<string, string?>? ResolvedUrlTransform { get; set; }

    /// <summary>
    /// URL schemes allowed when <see cref="RestrictUrlSchemes"/> is enabled.
    /// </summary>
    public ISet<string> AllowedUrlSchemes => _schemes ??= new HashSet<string>(_sharedSchemes, StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether <see cref="AllowedUrlSchemes"/> lists the scheme.</summary>
    internal bool AllowsScheme(string scheme) {
        if (_schemes != null) return _schemes.Contains(scheme);
        foreach (string allowed in _sharedSchemes) {
            if (string.Equals(allowed, scheme, StringComparison.OrdinalIgnoreCase)) return true;
        }

        return false;
    }

    /// <summary>Adds a scheme to <see cref="AllowedUrlSchemes"/>.</summary>
    internal void AllowScheme(string scheme) {
        if (_schemes != null) {
            _schemes.Add(scheme);
        } else if (!AllowsScheme(scheme)) {
            _sharedSchemes = [.. _sharedSchemes, scheme];
        }
    }

    private IEnumerable<string> Schemes => _schemes ?? (IEnumerable<string>)_sharedSchemes;

    /// <summary>
    /// Creates a copy of the current policy instance.
    /// </summary>
    public HtmlUrlPolicy Clone() {
        var clone = new HtmlUrlPolicy {
            DisallowScriptUrls = DisallowScriptUrls,
            DisallowFileUrls = DisallowFileUrls,
            AllowMailtoUrls = AllowMailtoUrls,
            AllowDataUrls = AllowDataUrls,
            AllowProtocolRelativeUrls = AllowProtocolRelativeUrls,
            RestrictUrlSchemes = RestrictUrlSchemes,
            ResolvedUrlTransform = ResolvedUrlTransform
        };

        if (_schemes == null) {
            clone._sharedSchemes = _sharedSchemes;
        } else {
            var schemes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string scheme in _schemes) {
                if (!string.IsNullOrWhiteSpace(scheme)) {
                    schemes.Add(scheme.Trim());
                }
            }

            clone._schemes = schemes;
        }

        clone._composedResolvedUrlTransform = _composedResolvedUrlTransform;
        clone._resolvedUrlTransformPrefix = _resolvedUrlTransformPrefix;

        return clone;
    }

    /// <summary>Creates the restrictive intersection of two independently supplied policy boundaries.</summary>
    internal static HtmlUrlPolicy Intersect(HtmlUrlPolicy? first, HtmlUrlPolicy? second) {
        HtmlUrlPolicy left = first ?? CreateOfficeIMOProfile();
        HtmlUrlPolicy right = second ?? CreateOfficeIMOProfile();
        var result = new HtmlUrlPolicy {
            DisallowScriptUrls = left.DisallowScriptUrls || right.DisallowScriptUrls,
            DisallowFileUrls = left.DisallowFileUrls || right.DisallowFileUrls,
            AllowMailtoUrls = left.AllowMailtoUrls && right.AllowMailtoUrls,
            AllowDataUrls = left.AllowDataUrls && right.AllowDataUrls,
            AllowProtocolRelativeUrls = left.AllowProtocolRelativeUrls && right.AllowProtocolRelativeUrls,
            RestrictUrlSchemes = left.RestrictUrlSchemes || right.RestrictUrlSchemes,
            ResolvedUrlTransform = ComposeTransforms(left.ResolvedUrlTransform, right.ResolvedUrlTransform)
        };

        if (left._schemes == null && right._schemes == null && ReferenceEquals(left._sharedSchemes, right._sharedSchemes)) {
            result._sharedSchemes = left._sharedSchemes;
        } else if (left.RestrictUrlSchemes != right.RestrictUrlSchemes && (left.RestrictUrlSchemes ? left : right) is { _schemes: null } restricted) {
            result._sharedSchemes = restricted._sharedSchemes;
        } else {
            IEnumerable<string> schemes = left.RestrictUrlSchemes && right.RestrictUrlSchemes
                ? left.Schemes.Intersect(right.Schemes, StringComparer.OrdinalIgnoreCase)
                : left.RestrictUrlSchemes ? left.Schemes
                : right.RestrictUrlSchemes ? right.Schemes
                : left.Schemes.Union(right.Schemes, StringComparer.OrdinalIgnoreCase);
            result._schemes = new HashSet<string>(schemes, StringComparer.OrdinalIgnoreCase);
        }
        if (result.ResolvedUrlTransform != null) {
            result._composedResolvedUrlTransform = result.ResolvedUrlTransform;
            result._resolvedUrlTransformPrefix = (left.ResolvedUrlTransform != null ? left : right).Clone();
        }
        return result;
    }

    // Resource planning retains its applied transform. A composed operation
    // policy may already include that boundary as its prefix; resolve its raw
    // input in that case rather than rewriting an already-transformed URI.
    internal bool BeginsWithResolvedUrlTransform(Func<string, string?> transform) =>
        ResolvedUrlTransform == transform
        || ReferenceEquals(ResolvedUrlTransform, _composedResolvedUrlTransform)
            && _resolvedUrlTransformPrefix?.BeginsWithResolvedUrlTransform(transform) == true;

    private static Func<string, string?>? ComposeTransforms(
        Func<string, string?>? first,
        Func<string, string?>? second) {
        if (first == null) return second;
        if (second == null) return first;
        if (first == second) return first;
        return value => {
            string? transformed = first(value);
            return string.IsNullOrWhiteSpace(transformed) ? null : second(transformed!);
        };
    }
}
