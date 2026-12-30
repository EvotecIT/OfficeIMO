namespace OfficeIMO.Email;

/// <summary>Body source selected for a safe conversion projection.</summary>
public enum EmailBodySourceKind {
    /// <summary>No renderable body was present.</summary>
    None = 0,
    /// <summary>The MIME/Outlook HTML body was selected.</summary>
    Html = 1,
    /// <summary>The RTF body was projected through OfficeIMO.Html.Rtf.</summary>
    Rtf = 2,
    /// <summary>The plain-text body was HTML-encoded.</summary>
    PlainText = 3
}

/// <summary>Deterministic body preference shared by email consumers.</summary>
public enum EmailBodySelectionPolicy {
    /// <summary>Select HTML, then RTF, then plain text.</summary>
    Richest = 0,
    /// <summary>Select plain text first, then HTML, then RTF.</summary>
    PlainTextFirst = 1,
    /// <summary>Select RTF, then plain text, then HTML.</summary>
    RtfFirst = 2
}

/// <summary>Policy for non-embedded resource references in email HTML.</summary>
public enum EmailRemoteResourcePolicy {
    /// <summary>Remove network resource references from the safe projection.</summary>
    Block = 0,
    /// <summary>Retain HTTP(S) references for a downstream policy-aware resolver.</summary>
    AllowByConsumerResolver = 1
}

/// <summary>Controls concealed text in a derived body view; the original message is never edited.</summary>
public enum EmailConcealedTextPolicy {
    /// <summary>Retain source text and report inspection findings when requested.</summary>
    Preserve = 0,
    /// <summary>Omit exact removable HTML concealment findings. Omit the HTML body when inspection cannot complete.</summary>
    ExcludeRemovable = 1
}

/// <summary>Options for the dependency-isolated email body projection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailBodyProjectionOptions {
    /// <summary>Inspect the selected body for bounded instruction and concealment evidence.</summary>
    public bool InspectContentSafety { get; set; }
    /// <summary>Concealed-text policy. Exclusion also enables content-safety inspection.</summary>
    public EmailConcealedTextPolicy ConcealedTextPolicy { get; set; }
    /// <summary>Controls whether inline attachment resources are indexed.</summary>
    public bool IncludeResources { get; set; } = true;
    /// <summary>Retain resource references in projected markup. False removes them through the shared URL policy.</summary>
    public bool IncludeResourceReferences { get; set; } = true;
    /// <summary>Optional original-body character bound, checked before encoding, RTF reading and fallback projection.</summary>
    public int? MaxBodySourceCharacters { get; set; }
    /// <summary>Body preference.</summary>
    public EmailBodySelectionPolicy SelectionPolicy { get; set; } = EmailBodySelectionPolicy.Richest;
    /// <summary>Remote resource policy. Network access is never performed by this package.</summary>
    public EmailRemoteResourcePolicy RemoteResourcePolicy { get; set; } = EmailRemoteResourcePolicy.Block;
    /// <summary>Maximum bytes read from one inline resource.</summary>
    public long MaxResourceBytes { get; set; } = 128L * 1024 * 1024;
    /// <summary>Maximum inline resources indexed by one projection.</summary>
    public int MaxResourceCount { get; set; } = 10_000;
    /// <summary>Maximum bytes read across all inline resources in one projection.</summary>
    public long MaxTotalResourceBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Optional base URI used for content-location resolution.</summary>
    public Uri? BaseUri { get; set; }
    /// <summary>Optional shared HTML policy. An untrusted profile is used when null.</summary>
    public HtmlLoadOptions? HtmlOptions { get; set; }

    internal EmailBodyProjectionOptions CloneAndValidate() {
        if (!Enum.IsDefined(typeof(EmailConcealedTextPolicy), ConcealedTextPolicy)) {
            throw new ArgumentOutOfRangeException(nameof(ConcealedTextPolicy));
        }
        if (!Enum.IsDefined(typeof(EmailBodySelectionPolicy), SelectionPolicy)) {
            throw new ArgumentOutOfRangeException(nameof(SelectionPolicy));
        }
        if (!Enum.IsDefined(typeof(EmailRemoteResourcePolicy), RemoteResourcePolicy)) {
            throw new ArgumentOutOfRangeException(nameof(RemoteResourcePolicy));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxResourceBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxResourceCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalResourceBytes);
        if (MaxBodySourceCharacters <= 0) throw new ArgumentOutOfRangeException(nameof(MaxBodySourceCharacters));
        return new EmailBodyProjectionOptions {
            InspectContentSafety = InspectContentSafety,
            ConcealedTextPolicy = ConcealedTextPolicy,
            IncludeResources = IncludeResources,
            IncludeResourceReferences = IncludeResourceReferences,
            MaxBodySourceCharacters = MaxBodySourceCharacters,
            SelectionPolicy = SelectionPolicy,
            RemoteResourcePolicy = RemoteResourcePolicy,
            MaxResourceBytes = MaxResourceBytes,
            MaxResourceCount = MaxResourceCount,
            MaxTotalResourceBytes = MaxTotalResourceBytes,
            BaseUri = BaseUri,
            HtmlOptions = HtmlOptions?.Clone()
        };
    }
}

/// <summary>One safe, reusable body/resource projection shared by transport consumers.</summary>
public sealed class EmailBodyProjectionResult {
    private readonly IReadOnlyList<EmailBodyResource> _resources;
    private readonly Uri? _baseUri;
    private readonly EmailBodyResourceIdentityIndex _resourceIdentity;

    internal EmailBodyProjectionResult(EmailBodySourceKind sourceKind, string html,
        string? text, HtmlConversionDocument document, IReadOnlyList<EmailBodyResource> resources,
        IReadOnlyList<EmailDiagnostic> diagnostics, Uri? baseUri,
        EmailBodyResourceIdentityIndex resourceIdentity, EmailBodyContentSafetyReport? contentSafety) {
        SourceKind = sourceKind;
        Html = html;
        Text = text;
        Document = document;
        _resources = resources;
        Diagnostics = diagnostics;
        _baseUri = baseUri;
        _resourceIdentity = resourceIdentity ?? throw new ArgumentNullException(nameof(resourceIdentity));
        ContentSafety = contentSafety;
    }

    /// <summary>Selected source body.</summary>
    public EmailBodySourceKind SourceKind { get; }
    /// <summary>Policy-normalized safe HTML.</summary>
    public string Html { get; }
    /// <summary>Original plain text when selected or available as a safe fallback.</summary>
    public string? Text { get; }
    /// <summary>Prepared canonical HTML conversion document for downstream adapters.</summary>
    public HtmlConversionDocument Document { get; }
    /// <summary>Operation-scoped embedded resources.</summary>
    public IReadOnlyList<EmailBodyResource> Resources => _resources;
    /// <summary>Stable selection, RTF fallback, and safety diagnostics.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
    /// <summary>Bounded evidence for the selected body, without private text or decoded payloads. Null when inspection was not requested.</summary>
    public EmailBodyContentSafetyReport? ContentSafety { get; }
    /// <summary>Whether the message declares that it runs from right to left. <see cref="Html"/> has only what is in its body, so it does not say it.</summary>
    internal bool IsRightToLeft { get; init; }

    /// <summary>Resolves CID, content-location, resolved absolute URI, or filename without opening content.</summary>
    public EmailBodyResource? ResolveResource(string? reference, Uri? resolvedUri = null) =>
        _resourceIdentity.Resolve(_resources, _baseUri, reference, resolvedUri);
}

/// <summary>Builds the canonical dependency-isolated safe email body projection.</summary>
internal static class EmailBodyProjection {
    /// <summary>Projects HTML, RTF, or text and indexes embedded resources under one policy.</summary>
    public static EmailBodyProjectionResult Create(EmailDocument source,
        EmailBodyProjectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(source);
        EmailBodyProjectionOptions effective = (options ?? new EmailBodyProjectionOptions()).CloneAndValidate();
        var diagnostics = new List<EmailDiagnostic>();
        EmailBodySourceKind sourceKind;
        string selectedHtml;
        if (effective.SelectionPolicy == EmailBodySelectionPolicy.PlainTextFirst &&
            !string.IsNullOrEmpty(source.Body.Text)) {
            sourceKind = EmailBodySourceKind.PlainText;
            selectedHtml = PlainTextHtml(CheckBodySource(source.Body.Text!, effective.MaxBodySourceCharacters));
        } else if (effective.SelectionPolicy == EmailBodySelectionPolicy.RtfFirst &&
            !string.IsNullOrWhiteSpace(source.Body.Rtf)) {
            selectedHtml = ProjectRtf(source, diagnostics, out sourceKind, effective.MaxBodySourceCharacters);
        } else if (effective.SelectionPolicy == EmailBodySelectionPolicy.RtfFirst &&
            !string.IsNullOrEmpty(source.Body.Text)) {
            sourceKind = EmailBodySourceKind.PlainText;
            selectedHtml = PlainTextHtml(CheckBodySource(source.Body.Text!, effective.MaxBodySourceCharacters));
        } else if (!string.IsNullOrWhiteSpace(source.Body.Html)) {
            sourceKind = EmailBodySourceKind.Html;
            selectedHtml = CheckBodySource(source.Body.Html!, effective.MaxBodySourceCharacters);
        } else if (!string.IsNullOrWhiteSpace(source.Body.Rtf)) {
            selectedHtml = ProjectRtf(source, diagnostics, out sourceKind, effective.MaxBodySourceCharacters);
        } else if (!string.IsNullOrEmpty(source.Body.Text)) {
            sourceKind = EmailBodySourceKind.PlainText;
            selectedHtml = PlainTextHtml(CheckBodySource(source.Body.Text!, effective.MaxBodySourceCharacters));
        } else {
            sourceKind = EmailBodySourceKind.None;
            selectedHtml = EmptyHtml();
            diagnostics.Add(new EmailDiagnostic("EMAIL_BODY_MISSING",
                "The message has no renderable HTML, RTF, or plain-text body.",
                OfficeDiagnosticSeverity.Warning, "message/body"));
        }

        EmailBodyContentSafetyReport? contentSafety = null;
        if (sourceKind != EmailBodySourceKind.None &&
            (effective.InspectContentSafety || effective.ConcealedTextPolicy != EmailConcealedTextPolicy.Preserve)) {
            selectedHtml = EmailBodyContentSafety.InspectAndProject(selectedHtml,
                sourceKind == EmailBodySourceKind.PlainText ? source.Body.Text : null,
                effective.ConcealedTextPolicy, diagnostics, out contentSafety);
        }

        EmailAttachment[] resourceAttachments = effective.IncludeResources
            ? source.Attachments
                .Where(attachment => attachment.IsInline ||
                    !string.IsNullOrWhiteSpace(attachment.ContentId) ||
                    !string.IsNullOrWhiteSpace(attachment.ContentLocation))
                .ToArray()
            : Array.Empty<EmailAttachment>();
        if (resourceAttachments.Length > effective.MaxResourceCount) {
            throw EmailLimit.Exceeded("EmailBodyProjectionOptions.MaxResourceCount",
                resourceAttachments.Length, effective.MaxResourceCount);
        }

        var resourceBudget = new EmailBodyResourceBudget(effective.MaxTotalResourceBytes);
        EmailBodyResource[] projectedResources = resourceAttachments
            .Select(attachment => new EmailBodyResource(
                attachment,
                effective.MaxResourceBytes,
                resourceBudget))
            .ToArray();
        var resourceIdentity = new EmailBodyResourceIdentityIndex(projectedResources);
        Uri? baseUri = effective.BaseUri ?? ResolveBaseUri(source.Body.HtmlContentLocation);
        HtmlLoadOptions htmlOptions = effective.HtmlOptions?.Clone() ??
            HtmlLoadOptions.UntrustedDefaults;
        htmlOptions.BaseUri ??= baseUri;
        baseUri = htmlOptions.BaseUri;
        htmlOptions.BodyContentsOnly = true;
        HtmlUrlPolicy resources = HtmlUrlPolicy.CreateWebResourceProfile();
        resources.AllowDataUrls = true;
        resources.AllowedUrlSchemes.Add("data");
        resources.AllowedUrlSchemes.Add("cid");
        if (!effective.IncludeResourceReferences) {
            resources.ResolvedUrlTransform = _ => null;
        } else if (effective.RemoteResourcePolicy == EmailRemoteResourcePolicy.Block) {
            resources.ResolvedUrlTransform = value => resourceIdentity.Rewrite(value, baseUri);
        }
        htmlOptions.ResourceUrlPolicy = resources;
        HtmlConversionDocument sourceDocument = HtmlConversionDocument.Parse(selectedHtml, htmlOptions);
        baseUri = sourceDocument.BaseUri;
        htmlOptions.BaseUri = baseUri;
        string safeHtml = CreateSafeEmailHtml(sourceDocument, keepDoctype: true);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(safeHtml, htmlOptions);
        // Invalid nesting around SVG, MathML and lists can parse into other elements once it is written out again.
        // Repeat until the output reads back as itself, and leave those elements out of a message that never does.
        for (int pass = 1; pass <= MaxReparsePasses && document.ProjectSourceDocument(EmailHtmlActiveContent.CanReparseDifferently); pass++) {
            string repeated = CreateSafeEmailHtml(document, keepDoctype: true, removeReparsedContent: pass == MaxReparsePasses);
            if (string.Equals(repeated, safeHtml, StringComparison.Ordinal)) break;
            safeHtml = repeated;
            if (pass == MaxReparsePasses) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_BODY_UNSTABLE_CONTENT_REMOVED",
                    "SVG, MathML or selection list content was left out because its invalid nesting reads differently each time.",
                    OfficeDiagnosticSeverity.Warning, "message/body"));
            }
            document = HtmlConversionDocument.Parse(safeHtml, htmlOptions);
        }
        long declaredResourceBytes = 0;
        foreach (EmailBodyResource resource in projectedResources) {
            if (resource.Length <= 0) continue;
            if (resource.Length > effective.MaxTotalResourceBytes - declaredResourceBytes) {
                long actual = resource.Length > long.MaxValue - declaredResourceBytes
                    ? long.MaxValue
                    : declaredResourceBytes + resource.Length;
                throw EmailLimit.Exceeded("EmailBodyProjectionOptions.MaxTotalResourceBytes",
                    actual, effective.MaxTotalResourceBytes);
            }
            declaredResourceBytes += resource.Length;
        }
        return new EmailBodyProjectionResult(sourceKind, safeHtml, source.Body.Text,
            document, projectedResources, diagnostics.AsReadOnly(), baseUri, resourceIdentity, contentSafety) {
            IsRightToLeft = sourceDocument.ProjectSourceDocument(html => string.Equals(
                (html.Body?.GetAttribute("dir") ?? html.DocumentElement?.GetAttribute("dir"))?.Trim(), "rtl", StringComparison.OrdinalIgnoreCase))
        };
    }

    private static string PlainTextHtml(string text) =>
        "<pre class=\"officeimo-email-plain\">" + WebUtility.HtmlEncode(text) + "</pre>";

    private static string EmptyHtml() =>
        "<p class=\"officeimo-email-empty\">This message has no renderable body.</p>";

    private static string ProjectRtf(EmailDocument source, ICollection<EmailDiagnostic> diagnostics,
        out EmailBodySourceKind sourceKind, int? maximumCharacters) {
        string rtf = CheckBodySource(source.Body.Rtf!, maximumCharacters);
        try {
            sourceKind = EmailBodySourceKind.Rtf;
            string html = RtfDocument.Parse(rtf).ToHtml(new RtfHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } });
            diagnostics.Add(new EmailDiagnostic("EMAIL_BODY_RTF_PROJECTED",
                "The RTF body was projected through OfficeIMO.Html.Rtf.",
                OfficeDiagnosticSeverity.Information, "message/body"));
            return html;
        } catch (Exception exception) when (exception is InvalidDataException ||
            exception is ArgumentException || exception is NotSupportedException) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_BODY_RTF_UNREADABLE",
                "The RTF body could not be projected: " + exception.Message,
                OfficeDiagnosticSeverity.Warning, "message/body"));
            sourceKind = string.IsNullOrEmpty(source.Body.Text)
                ? EmailBodySourceKind.None
                : EmailBodySourceKind.PlainText;
            return sourceKind == EmailBodySourceKind.PlainText
                ? PlainTextHtml(CheckBodySource(source.Body.Text!, maximumCharacters))
                : EmptyHtml();
        }
    }

    private static string CheckBodySource(string value, int? maximumCharacters) {
        if (maximumCharacters.HasValue && value.Length > maximumCharacters.Value)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxBodySourceCharacters", maximumCharacters.Value, value.Length, "The selected email body exceeds MaxBodySourceCharacters.");
        return value;
    }

    private static Uri? ResolveBaseUri(string? value) =>
        Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) ? uri : null;

    private const int MaxReparsePasses = 4;

    internal static string CreateSafeEmailHtml(HtmlConversionDocument document, bool keepDoctype = false, bool removeReparsedContent = false) {
        AngleSharp.Html.Dom.IHtmlDocument safe = document.CreateNativeDocumentForConversion();
        EmailHtmlActiveContent.Remove(safe);
        if (removeReparsedContent) EmailHtmlActiveContent.RemoveReparsedContent(safe);
        string styles = string.Concat(safe.Head?.QuerySelectorAll("style")
            .Select(element => element.OuterHtml) ?? Enumerable.Empty<string>());
        // The doctype selects the browser rendering mode, so a standards-mode message has to keep it.
        string doctype = keepDoctype && !document.ProjectSourceDocument(HtmlComputedStyleEngine.UsesQuirksRendering)
            ? "<!DOCTYPE html>" : string.Empty;
        return doctype + styles + (safe.Body?.InnerHtml ?? string.Empty);
    }
}
