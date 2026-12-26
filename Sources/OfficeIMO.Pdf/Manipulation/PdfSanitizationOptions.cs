using OfficeIMO.Html;

namespace OfficeIMO.Pdf;

/// <summary>Explicit policy for removing active content and embedded payloads from a PDF.</summary>
internal sealed class PdfSanitizationOptions : IPdfOperationCancellation {
    private PdfSanitizationActionKind? _actionKindsToRemove;
    private PdfSanitizationContentKind? _contentKindsToRemove;

    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>Optional maximum byte count for the sanitized full-rewrite artifact.</summary>
    public long? MaxOutputBytes { get; set; }

    /// <summary>Action types that may remain. Values are PDF action names without a leading slash.</summary>
    public ISet<string> AllowedActionTypes { get; } = new HashSet<string>(StringComparer.Ordinal);

    /// <summary>
    /// Exact action kinds to remove. When null, the existing default policy removes known active-content
    /// actions and only URI targets whose schemes are not allowed. When set, unselected action kinds are
    /// preserved and selecting <see cref="PdfSanitizationActionKind.Uri"/> removes every URI target.
    /// </summary>
    public PdfSanitizationActionKind? ActionKindsToRemove {
        get => _actionKindsToRemove;
        set {
            if (value.HasValue && (value.Value & ~PdfSanitizationActionKind.All) != 0) {
                throw new ArgumentOutOfRangeException(nameof(ActionKindsToRemove), value, "Unsupported PDF sanitization action kind.");
            }
            _actionKindsToRemove = value;
        }
    }

    /// <summary>
    /// Exact before-sharing content categories to remove. When null, the established sanitizer behavior is
    /// retained. When set, unselected categories remain. Action selection is further narrowed by
    /// <see cref="ActionKindsToRemove"/> when the <see cref="PdfSanitizationContentKind.Actions"/> category is selected.
    /// </summary>
    public PdfSanitizationContentKind? ContentKindsToRemove {
        get => _contentKindsToRemove;
        set {
            if (value.HasValue && (value.Value & ~PdfSanitizationContentKind.All) != 0) {
                throw new ArgumentOutOfRangeException(nameof(ContentKindsToRemove), value, "Unsupported PDF sanitization content kind.");
            }
            _contentKindsToRemove = value;
        }
    }

    /// <summary>Absolute URI schemes that may remain. Relative URI targets are preserved.</summary>
    public ISet<string> AllowedUriSchemes { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "http", "https", "mailto", "tel"
    };

    /// <summary>How embedded and associated files are removed. Defaults to removal without retaining payload bytes.</summary>
    public PdfEmbeddedFileSanitizationMode EmbeddedFiles { get; set; } = PdfEmbeddedFileSanitizationMode.Remove;

    /// <summary>When true, rich-media and payload-bearing annotations are removed from page annotation arrays.</summary>
    public bool RemoveRichMedia { get; set; } = true;

    /// <summary>
    /// Hidden-data selection: rich-media annotations (RichMedia, Movie, Sound, Screen and 3D) belong to the selected
    /// <see cref="PdfSanitizationContentKind.Actions"/> category, as active content, instead of comments and markup;
    /// file attachment annotations belong to <see cref="PdfSanitizationContentKind.EmbeddedFiles"/>.
    /// </summary>
    internal bool SeparateRichMediaFromComments { get; set; }

    /// <summary>
    /// Whether user metadata removal keeps the Factur-X or ZUGFeRD identification. It follows whether embedded files stay, because the
    /// identification describes the attached invoice data. An inventory that lists every category sets it to match the removal it reports for.
    /// </summary>
    internal bool KeepsElectronicInvoiceMetadata {
        get => _keepsElectronicInvoiceMetadata ?? !ShouldRemoveEmbeddedFiles;
        set => _keepsElectronicInvoiceMetadata = value;
    }

    private bool? _keepsElectronicInvoiceMetadata;

    internal bool IsActionAllowed(string actionType) => AllowedActionTypes.Contains(actionType);

    internal bool ShouldRemoveContent(PdfSanitizationContentKind kind) => ContentKindsToRemove.HasValue
        ? (ContentKindsToRemove.Value & kind) == kind
        : kind == PdfSanitizationContentKind.EmbeddedFiles || kind == PdfSanitizationContentKind.Actions;

    internal bool ShouldRemoveAction(string actionType, string? uri = null) {
        if (!ShouldRemoveContent(PdfSanitizationContentKind.Actions)) return false;
        PdfSanitizationActionKind kind = GetActionKind(actionType);
        if (ActionKindsToRemove.HasValue) {
            if (IsActionAllowed(actionType)) return false;
            return kind != PdfSanitizationActionKind.None && (ActionKindsToRemove.Value & kind) == kind;
        }
        if (kind == PdfSanitizationActionKind.Uri) return uri != null && !IsUriAllowed(uri);
        if (IsActionAllowed(actionType)) return false;
        return PdfActiveContentPolicy.IsUnsafeActionType(actionType);
    }

    internal bool ShouldRemoveCatalogUriBase(string value) =>
        ShouldRemoveContent(PdfSanitizationContentKind.Actions) &&
        (ActionKindsToRemove.HasValue
            ? (ActionKindsToRemove.Value & PdfSanitizationActionKind.Uri) != 0
            : !IsUriAllowed(value));

    internal bool ShouldRemoveEmbeddedFiles => ShouldRemoveContent(PdfSanitizationContentKind.EmbeddedFiles);
    internal bool ShouldRemoveUserMetadata => ShouldRemoveContent(PdfSanitizationContentKind.UserMetadata);
    internal bool ShouldRemoveCommentsAndMarkup => ShouldRemoveContent(PdfSanitizationContentKind.CommentsAndMarkup);
    internal bool ShouldRemoveBookmarks => ShouldRemoveContent(PdfSanitizationContentKind.Bookmarks);
    internal bool ShouldRemoveOptionalContent => ShouldRemoveContent(PdfSanitizationContentKind.OptionalContent);

    internal bool ShouldRemoveCommentAnnotation(string subtype) => ShouldRemoveCommentsAndMarkup &&
        !string.Equals(subtype, "Link", StringComparison.Ordinal) &&
        !string.Equals(subtype, "Widget", StringComparison.Ordinal) &&
        !string.Equals(subtype, "FileAttachment", StringComparison.Ordinal) &&
        !(SeparateRichMediaFromComments && PdfSanitizer.IsRichAnnotationSubtype(subtype));

    internal bool ShouldRemoveRichAnnotation(string subtype) => RemovesRichAnnotations &&
        PdfSanitizer.IsRichAnnotationSubtype(subtype) &&
        !(SeparateRichMediaFromComments && string.Equals(subtype, "FileAttachment", StringComparison.Ordinal));

    /// <summary>Whether rich-media annotations are removed: always under the legacy policy, and with selected actions for a hidden-data selection.</summary>
    internal bool RemovesRichAnnotations => RemoveRichMedia &&
        (!ContentKindsToRemove.HasValue || (SeparateRichMediaFromComments && ShouldRemoveContent(PdfSanitizationContentKind.Actions)));

    internal static PdfSanitizationActionKind GetActionKind(string actionType) => actionType switch {
        "JavaScript" => PdfSanitizationActionKind.JavaScript,
        "URI" => PdfSanitizationActionKind.Uri,
        "Launch" => PdfSanitizationActionKind.Launch,
        "SubmitForm" => PdfSanitizationActionKind.SubmitForm,
        "GoToR" => PdfSanitizationActionKind.GoToR,
        "GoToE" => PdfSanitizationActionKind.GoToE,
        "ImportData" => PdfSanitizationActionKind.ImportData,
        "Movie" => PdfSanitizationActionKind.Movie,
        "Rendition" => PdfSanitizationActionKind.Rendition,
        "RichMedia" => PdfSanitizationActionKind.RichMedia,
        _ => PdfSanitizationActionKind.None
    };

    internal bool IsUriAllowed(string value) {
        // Viewers hand the address to a browser, which finds a scheme that .NET takes for part of a relative address.
        string address = HtmlWebAddress.Read(value.Trim(), null);
        string? scheme = HtmlWebAddress.IsUncPath(address) ? Uri.UriSchemeFile : HtmlWebAddress.GetScheme(address);
        if (scheme != null) return AllowedUriSchemes.Contains(scheme);
        if (!Uri.TryCreate(value, UriKind.RelativeOrAbsolute, out Uri? uri) || !uri.IsAbsoluteUri) {
            return true;
        }

        return AllowedUriSchemes.Contains(uri.Scheme);
    }
}
