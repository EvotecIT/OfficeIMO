using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using OfficeIMO.Html;
using System.Text;

namespace OfficeIMO.Mhtml;

/// <summary>
/// Represents an MHTML web archive as an HTML document plus its decoded MIME related resources.
/// </summary>
public sealed partial class MhtmlDocument : IDisposable {
    /// <summary>Releases the archive's underlying MIME document.</summary>
    public void Dispose() => _mimeDocument.Dispose();

    private static readonly Uri FallbackBaseUri = new Uri("mhtml://archive/");
    private readonly EmailDocument _mimeDocument;
    private readonly IReadOnlyList<MhtmlResource> _resources;
    private readonly IReadOnlyList<EmailDiagnostic> _mimeDiagnostics;
    private readonly HtmlUrlPolicy _imageResourceUrlPolicy;
    private readonly int? _editableSourceCharacterLimit;
    // The archive this document was read from and the MIME options that read it; null for a document created in memory.
    private byte[]? _archiveBytes;
    private EmailLoadOptions? _mimeOptions;

    /// <summary>Creates an MHTML document from HTML and the related resources, root location and subject on the options.</summary>
    public static MhtmlDocument Create(string html, MhtmlCreateOptions? options = null) =>
        new MhtmlDocument(html, options?.Resources, options?.ContentLocation, options?.RootContentId, options?.Subject, options?.HtmlOptions);

    private MhtmlDocument(string html, IEnumerable<MhtmlResource>? resources,
        string? contentLocation, string? rootContentId, string? subject,
        HtmlLoadOptions? htmlOptions) {
        ArgumentNullException.ThrowIfNull(html);
        _resources = (resources ?? Enumerable.Empty<MhtmlResource>()).ToArray();
        ContentLocation = NormalizeOptional(contentLocation);
        RootContentId = NormalizeContentId(rootContentId);
        Subject = NormalizeOptional(subject);
        BaseUri = ResolveBaseUri(ContentLocation, null);
        _mimeDiagnostics = BuildResourceDiagnostics(_resources, BaseUri, RootContentId, ContentLocation);
        HtmlLoadOptions preparedOptions = PrepareHtmlOptions(htmlOptions, BaseUri, _resources);
        _imageResourceUrlPolicy = preparedOptions.ResourceUrlPolicy;
        _editableSourceCharacterLimit = preparedOptions.Limits.MaxInputCharacters;
        HtmlDocument = HtmlConversionDocument.Parse(html, preparedOptions);
        _mimeDocument = CreateMimeDocument(html, _resources, ContentLocation, RootContentId, Subject);
    }

    private MhtmlDocument(EmailReadResult readResult, Uri? sourceBaseUri,
        HtmlLoadOptions? htmlOptions) {
        ArgumentNullException.ThrowIfNull(readResult);
        if (readResult.HasErrors) throw CreateReadException(readResult.Diagnostics);
        _mimeDocument = readResult.Document;
        string? html = _mimeDocument.Body.Html;
        if (html == null) throw new InvalidDataException("The MHTML archive does not contain an HTML root part.");
        html = DecodeHtmlRootWithWebCharsetAliases(_mimeDocument.Body, html);
        _mimeDocument.Body.Html = html;
        if (!IsMultipartRelated(_mimeDocument.Headers)) {
            throw new InvalidDataException("The artifact is an RFC message but its root is not multipart/related MHTML.");
        }
        // The MIME projection can select an HTML body from a nested multipart/alternative and
        // thereby lose the outer related-root marker. MHTML serialization must retain the
        // validated top-level multipart/related contract even when no related resources exist.
        _mimeDocument.Body.IsHtmlRelatedRoot = true;

        string? rootContentLocation = NormalizeOptional(_mimeDocument.Body.HtmlContentLocation);
        string? snapshotContentLocation = NormalizeOptional(
            GetHeaderValue(_mimeDocument.Headers, "Snapshot-Content-Location"));
        string? messageContentLocation = NormalizeOptional(
            GetHeaderValue(_mimeDocument.Headers, "Content-Location"));
        ContentLocation = rootContentLocation ?? snapshotContentLocation ?? messageContentLocation;
        RootContentId = NormalizeContentId(_mimeDocument.Body.HtmlContentId);
        Subject = NormalizeOptional(_mimeDocument.Subject);
        Uri archiveBaseUri = ResolveBaseUri(snapshotContentLocation ?? messageContentLocation, sourceBaseUri);
        BaseUri = ResolveBaseUri(rootContentLocation, archiveBaseUri);
        _resources = _mimeDocument.Attachments
            .Where(static attachment => attachment.IsMimeRelated)
            .Select(MhtmlResource.FromEmailAttachment)
            .ToArray();
        _mimeDiagnostics = readResult.Diagnostics
            .Concat(BuildResourceDiagnostics(_resources, BaseUri, RootContentId, ContentLocation))
            .ToArray();
        HtmlLoadOptions preparedOptions = PrepareHtmlOptions(htmlOptions, BaseUri, _resources);
        _imageResourceUrlPolicy = preparedOptions.ResourceUrlPolicy;
        _editableSourceCharacterLimit = preparedOptions.Limits.MaxInputCharacters;
        HtmlDocument = HtmlConversionDocument.Parse(html, preparedOptions);
    }

    private static string DecodeHtmlRootWithWebCharsetAliases(EmailBody body, string fallback) {
        if (body.HtmlDecodedBytes == null) return fallback;
        try {
            using var source = new MemoryStream(body.HtmlDecodedBytes, writable: false);
            Encoding encoding = string.IsNullOrWhiteSpace(body.HtmlCharset)
                ? HtmlTextEncodingResolver.Default.ResolveHtmlEncoding(source)
                : HtmlTextEncodingResolver.Default.ResolveHtmlTransportEncoding(source, body.HtmlCharset!);
            var strict = (Encoding)encoding.Clone();
            strict.DecoderFallback = DecoderFallback.ExceptionFallback;
            strict.EncoderFallback = EncoderFallback.ExceptionFallback;
            using var reader = new StreamReader(source, strict, detectEncodingFromByteOrderMarks: true);
            string html = reader.ReadToEnd();
            body.HtmlEncodingOverride = strict;
            body.HtmlEncodingPreamble = GetEncodingPreamble(body.HtmlDecodedBytes);
            return html;
        } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException
                                            || exception is DecoderFallbackException) {
            body.HtmlWebDecodingWasAmbiguous = true;
            return fallback;
        }
    }

    private static byte[] GetEncodingPreamble(byte[] bytes) {
        if (bytes.Length >= 4 && bytes[0] == 0x00 && bytes[1] == 0x00 && bytes[2] == 0xfe && bytes[3] == 0xff) {
            return new byte[] { 0x00, 0x00, 0xfe, 0xff };
        }
        if (bytes.Length >= 4 && bytes[0] == 0xff && bytes[1] == 0xfe && bytes[2] == 0x00 && bytes[3] == 0x00) {
            return new byte[] { 0xff, 0xfe, 0x00, 0x00 };
        }
        if (bytes.Length >= 3 && bytes[0] == 0xef && bytes[1] == 0xbb && bytes[2] == 0xbf) {
            return new byte[] { 0xef, 0xbb, 0xbf };
        }
        if (bytes.Length >= 2 && bytes[0] == 0xfe && bytes[1] == 0xff) {
            return new byte[] { 0xfe, 0xff };
        }
        if (bytes.Length >= 2 && bytes[0] == 0xff && bytes[1] == 0xfe) {
            return new byte[] { 0xff, 0xfe };
        }
        return Array.Empty<byte>();
    }

    /// <summary>Parsed HTML root document.</summary>
    public HtmlConversionDocument HtmlDocument { get; }

    /// <summary>Original HTML root source.</summary>
    public string Html => HtmlDocument.SourceHtml;

    /// <summary>Decoded related resources in archive order.</summary>
    public IReadOnlyList<MhtmlResource> Resources => _resources;

    /// <summary>Root content location, when declared.</summary>
    public string? ContentLocation { get; }

    /// <summary>Root Content-ID without angle brackets, when declared.</summary>
    public string? RootContentId { get; }

    /// <summary>Optional archive subject.</summary>
    public string? Subject { get; }

    /// <summary>Base URI used for HTML and related-resource resolution.</summary>
    public Uri BaseUri { get; }

    /// <summary>Diagnostics produced by the shared bounded MIME reader.</summary>
    public IReadOnlyList<EmailDiagnostic> MimeDiagnostics => _mimeDiagnostics;

    /// <summary>Loads an MHTML archive from a file.</summary>
    public static MhtmlDocument Load(string path, MhtmlLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Mhtml, options?.OnReport, () => {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return ReadArchive(EmailByteReader.ReadAll(stream, MimeInputLimit(options), cancellationToken), path, options, cancellationToken);
    }, static document => document.MimeDiagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message)));

    /// <summary>Loads an MHTML archive from a caller-owned stream.</summary>
    public static MhtmlDocument Load(Stream stream, MhtmlLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Mhtml, options?.OnReport, () => {
        return ReadArchive(EmailByteReader.ReadAll(stream, MimeInputLimit(options), cancellationToken), null, options, cancellationToken);
    }, static document => document.MimeDiagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message)));

    /// <summary>Asynchronously loads an MHTML archive from a file.</summary>
    public static Task<MhtmlDocument> LoadAsync(string path, MhtmlLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Mhtml, options?.OnReport, async () => {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920,
            FileOptions.Asynchronous | FileOptions.SequentialScan);
        byte[] bytes = await EmailByteReader.ReadAllAsync(stream, MimeInputLimit(options), cancellationToken).ConfigureAwait(false);
        return ReadArchive(bytes, path, options, cancellationToken);
    }, static document => document.MimeDiagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message)));

    /// <summary>Asynchronously loads an MHTML archive from a caller-owned stream.</summary>
    public static Task<MhtmlDocument> LoadAsync(Stream stream, MhtmlLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Mhtml, options?.OnReport, async () => {
        byte[] bytes = await EmailByteReader.ReadAllAsync(stream, MimeInputLimit(options), cancellationToken).ConfigureAwait(false);
        return ReadArchive(bytes, null, options, cancellationToken);
    }, static document => document.MimeDiagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message)));

    private static long MimeInputLimit(MhtmlLoadOptions? options) => (options?.MimeOptions ?? EmailLoadOptions.Defaults).MaxInputBytes;

    // Takes ownership of the bytes.
    private static MhtmlDocument ReadArchive(byte[] bytes, string? path, MhtmlLoadOptions? options, CancellationToken cancellationToken) {
        EmailLoadOptions mimeOptions = options?.MimeOptions ?? EmailLoadOptions.Defaults;
        using EmailReadResult result = new EmailDocumentReader(mimeOptions).ReadDocument(bytes, path, cancellationToken);
        return new MhtmlDocument(result, path == null ? null : CreateFileBaseUri(path), options?.HtmlOptions) {
            FilePath = path == null ? null : Path.GetFullPath(path),
            _archiveBytes = bytes,
            _mimeOptions = mimeOptions
        };
    }

    /// <summary>Creates a resolver that serves only resources embedded in this archive.</summary>
    public HtmlRenderResourceResolver CreateResourceResolver() => ResolveResourceAsync;

    /// <summary>
    /// Applies the archive base URI, resource-only URL policy, and embedded-resource resolver to render options.
    /// The hyperlink policy is left unchanged. Remote resources absent from the archive are fetched only
    /// through the policy's one-hop resolver so every redirect destination is approved before it is requested.
    /// </summary>
    public void ConfigureRenderOptions(HtmlRenderOptions options) => ConfigureRenderOptions(options, null);

    /// <summary>
    /// Applies the archive base URI, resource-only URL policy, embedded-resource resolver, and explicit
    /// bounded remote-resource policy to render options.
    /// </summary>
    public void ConfigureRenderOptions(HtmlRenderOptions options,
        MhtmlRemoteResourcePolicy? remoteResourcePolicy) {
        ArgumentNullException.ThrowIfNull(options);
        remoteResourcePolicy ??= MhtmlRemoteResourcePolicy.CreateEmbeddedOnlyProfile();
        remoteResourcePolicy.ApplyLimits(options);
        if (options.SerializedShadowRoots == HtmlSerializedShadowRoots.Auto) options.SerializedShadowRoots = HtmlSerializedShadowRoots.Enabled;
        options.BaseUri ??= BaseUri;
        options.UrlPolicy ??= HtmlUrlPolicy.CreateOfficeIMOProfile();
        HtmlUrlPolicy fallbackResourceUrlPolicy = (options.ResourceUrlPolicy ?? options.UrlPolicy).Clone();
        bool includeEmbeddedResources = true;
        IHtmlPrintRenderOptions? pdfOptions = options is IHtmlPrintRenderOptions { UsesPrintResourcePolicy: true } print ? print : null;
        if (pdfOptions != null) {
            // Image requests prepare PDF-capable options too. Keep archive bytes separate
            // from host resolution so the PDF policy can allow one without allowing the other.
            if (options.ResourceResolver?.Target is ManagedResourceResolver previous
                && ReferenceEquals(previous.Document, this)) {
                fallbackResourceUrlPolicy = HtmlUrlPolicy.Intersect(
                    previous.FallbackResourceUrlPolicy, fallbackResourceUrlPolicy);
            }
            includeEmbeddedResources = pdfOptions.AllowsEmbeddedPackageResources;
            pdfOptions.EmbeddedPackageResourceResolver = includeEmbeddedResources
                ? CreateResourceResolver()
                : null;
            pdfOptions.EmbeddedPackageHostResourceUrlPolicy = fallbackResourceUrlPolicy.Clone();
        }
        HtmlUrlPolicy resourceUrlPolicy = fallbackResourceUrlPolicy.Clone();
        if (resourceUrlPolicy.RestrictUrlSchemes) {
            resourceUrlPolicy.AllowedUrlSchemes.Add("cid");
            resourceUrlPolicy.AllowedUrlSchemes.Add(BaseUri.Scheme);
        }
        resourceUrlPolicy.DisallowFileUrls = false;
        options.ResourceUrlPolicy = resourceUrlPolicy;
        var resolver = new ManagedResourceResolver(
            this,
            fallbackResourceUrlPolicy,
            remoteResourcePolicy,
            includeEmbeddedResources);
        options.ResourceResolver = resolver.ResolveAsync;
        if (pdfOptions != null) {
            pdfOptions.EmbeddedPackageConfiguredResourceResolver = options.ResourceResolver;
            // Display-list callers retain the general archive resolver. PDF and image
            // preparation use this host-only view after checking package permission.
            pdfOptions.EmbeddedPackageHostResourceResolver = resolver.WithEmbeddedResolution(false).ResolveAsync;
        }
    }

    /// <summary>
    /// Reuses only a resolver created by this archive while selecting whether embedded MIME resources remain visible.
    /// This lets optional bridge packages retain the policy-owned one-hop remote resolver without trusting arbitrary delegates.
    /// </summary>
    internal bool TryReconfigureOwnedResourceResolver(
        HtmlRenderResourceResolver? resolver,
        bool includeEmbeddedResources,
        out HtmlRenderResourceResolver? configuredResolver) {
        if (resolver?.Target is ManagedResourceResolver managed
            && ReferenceEquals(managed.Document, this)) {
            configuredResolver = managed.WithEmbeddedResolution(includeEmbeddedResources).ResolveAsync;
            return true;
        }

        configuredResolver = null;
        return false;
    }

    private async Task<HtmlResolvedResource?> ResolveRemoteResourceAsync(
        HtmlRenderResourceRequest request,
        HtmlUrlPolicy resourceUrlPolicy,
        MhtmlRemoteResourcePolicy remoteResourcePolicy,
        CancellationToken cancellationToken) {
        Uri current = request.Uri;
        for (int redirectNumber = 0; ; redirectNumber++) {
            string approvedSource = HtmlUrlPolicyEvaluator.ResolveUrl(
                current.AbsoluteUri,
                baseUri: null,
                resourceUrlPolicy);
            if (!Uri.TryCreate(approvedSource, UriKind.Absolute, out Uri? approvedUri)
                || !approvedUri.Equals(current)
                || !remoteResourcePolicy.AllowsRequest(current, BaseUri)) return null;
            if (redirectNumber > 0 && !request.TryReserveAdditionalRequest()) return null;
            MhtmlRemoteResourceResponse? response = await remoteResourcePolicy.ResourceFetcher!(
                new MhtmlRemoteResourceRequest(current, request.Source, request.Kind, redirectNumber),
                cancellationToken).ConfigureAwait(false);
            if (response == null) return null;
            if (response.RedirectLocation == null) {
                byte[]? bytes = response.EncodedBytes;
                return bytes == null
                    ? null
                    : new HtmlResolvedResource(bytes, response.ContentType, current, redirectNumber);
            }
            if (redirectNumber >= remoteResourcePolicy.MaxRedirects) return null;
            current = response.RedirectLocation.IsAbsoluteUri
                ? response.RedirectLocation
                : new Uri(current, response.RedirectLocation);
        }
    }

    /// <summary>Gets the file this archive was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Saves the archive back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The archive has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the archive to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "MHTML", new[] { ".mht", ".mhtml" }, FilePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailSaveReport written = _mimeDocument.Save(path, MimeOptions(options), cancellationToken);
        FilePath = written.OutputPath;
        return Describe(written);
    }

    /// <summary>Saves the archive to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Describe(_mimeDocument.Save(stream, MimeOptions(options), cancellationToken));

    /// <summary>Asynchronously saves the archive back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The archive has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the archive to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "MHTML", new[] { ".mht", ".mhtml" }, FilePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailSaveReport written = await _mimeDocument.SaveAsync(path, MimeOptions(options), cancellationToken).ConfigureAwait(false);
        FilePath = written.OutputPath;
        return Describe(written);
    }

    /// <summary>Asynchronously saves the archive to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Describe(await _mimeDocument.SaveAsync(stream, MimeOptions(options), cancellationToken).ConfigureAwait(false));

    /// <summary>Returns the archive as deterministic MHTML bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(MhtmlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        // The callback gets the MHTML report Save returns, not the report of the MIME message inside.
        if (options?.OnReport is { } onReport)
            return OfficeIMO.Core.Internal.OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        return _mimeDocument.ToBytes(MimeOptions(options), cancellationToken);
    }

    private static EmailSaveOptions MimeOptions(MhtmlSaveOptions? options) => (options ?? new MhtmlSaveOptions()).ToMimeOptions();

    private static OfficeConversionReport Describe(EmailSaveReport written) =>
        new("MHTML", "MHTML", written.OutputPath, 1, written.Elapsed, written.Diagnostics);

    private Task<HtmlResolvedResource?> ResolveResourceAsync(HtmlRenderResourceRequest request,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        MhtmlResource? resource = FindResource(request.Source, request.Uri);
        if (resource != null
            && request.Kind == HtmlResourceKind.Stylesheet
            && resource.HasAmbiguousMimeDecoding) {
            throw new InvalidDataException(
                "MHTML cannot resolve a stylesheet whose MIME transfer decoding is ambiguous.");
        }
        return Task.FromResult(resource == null
            ? null
            : new HtmlResolvedResource(resource.EncodedContent, resource.ContentTypeWithParameters));
    }

    private static string DecodeContentId(string source) =>
        Uri.UnescapeDataString(RemoveUriFragment(source).Substring("cid:".Length)).Trim().Trim('<', '>');

    private MhtmlResource? FindResource(string sourceValue, Uri uri) {
        string source = sourceValue.Trim();
        int fragmentIndex = source.IndexOf('#');
        string retrievalSource = fragmentIndex >= 0 ? source.Substring(0, fragmentIndex) : source;
        var retrievalUriBuilder = new UriBuilder(uri) { Fragment = string.Empty };
        Uri retrievalUri = retrievalUriBuilder.Uri;
        if (uri.Scheme.Equals("cid", StringComparison.OrdinalIgnoreCase)) {
            string contentId = DecodeContentId(retrievalUri.AbsoluteUri);
            MhtmlResource? byContentId = _resources.FirstOrDefault(resource => string.Equals(
                resource.ContentId, contentId, StringComparison.OrdinalIgnoreCase));
            if (byContentId != null) return byContentId;

            // Chromium MHTML can use a cid: Content-Location without a Content-ID.
            return _resources.FirstOrDefault(resource => !string.IsNullOrWhiteSpace(resource.ContentLocation)
                && HtmlResourceIdentityComparer.Instance.Equals(
                    RemoveUriFragment(resource.ContentLocation!), retrievalUri.AbsoluteUri));
        }

        foreach (MhtmlResource resource in _resources) {
            if (!string.IsNullOrWhiteSpace(resource.ContentLocation)) {
                string storedLocation = RemoveUriFragment(resource.ContentLocation!);
                if (string.Equals(storedLocation, retrievalSource, StringComparison.Ordinal)) return resource;
                if (Uri.TryCreate(BaseUri, storedLocation, out Uri? resolved) &&
                    HtmlResourceIdentityComparer.Equals(RemoveUriFragment(resolved), retrievalUri)) return resource;
            }
        }
        return null;
    }

    private static EmailDocument CreateMimeDocument(string html, IEnumerable<MhtmlResource> resources,
        string? contentLocation, string? rootContentId, string? subject) {
        // EmailDocument.Create notes the time for the Date header, which would make every save of the same page different.
        var document = new EmailDocument()
            .Format(EmailFileFormat.Eml)
            .OutlookItemKind(OutlookItemKind.Message)
            .Subject(subject);
        document.Body.Html = html;
        document.Body.HtmlCharset = "utf-8";
        document.Body.HtmlContentId = rootContentId;
        document.Body.HtmlContentLocation = contentLocation;
        document.Body.IsHtmlRelatedRoot = true;
        if (!string.IsNullOrWhiteSpace(contentLocation)) {
            document.AddHeader(new EmailHeader("Snapshot-Content-Location", contentLocation!));
        }
        foreach (MhtmlResource resource in resources) document.AddAttachment(resource.ToEmailAttachment());
        return document;
    }

    private static HtmlLoadOptions PrepareHtmlOptions(
        HtmlLoadOptions? source,
        Uri baseUri,
        IReadOnlyList<MhtmlResource> resources) {
        HtmlLoadOptions options = source?.Clone() ?? new HtmlLoadOptions();
        options.BaseUri ??= baseUri;
        HtmlUrlPolicy resourcePolicy = options.ResourceUrlPolicy.Clone();
        var contentIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var archiveUris = new HashSet<string>(HtmlResourceIdentityComparer.Instance);
        foreach (MhtmlResource resource in resources) {
            if (!string.IsNullOrWhiteSpace(resource.ContentId)) {
                contentIds.Add(resource.ContentId!);
            }
            AddArchiveUri(archiveUris, resource.ContentLocation, baseUri);
        }

        if (resourcePolicy.RestrictUrlSchemes) {
            resourcePolicy.AllowedUrlSchemes.Add("cid");
            resourcePolicy.AllowedUrlSchemes.Add(baseUri.Scheme);
        }
        if (baseUri.IsFile) resourcePolicy.DisallowFileUrls = false;
        Func<string, string?>? callerTransform = resourcePolicy.ResolvedUrlTransform;
        resourcePolicy.ResolvedUrlTransform = resolved => {
            string? transformed = callerTransform == null ? resolved : callerTransform(resolved);
            if (string.IsNullOrWhiteSpace(transformed)
                || !Uri.TryCreate(transformed, UriKind.Absolute, out Uri? uri)) {
                return transformed;
            }

            bool isCid = uri.Scheme.Equals("cid", StringComparison.OrdinalIgnoreCase);
            if (isCid && contentIds.Contains(DecodeContentId(uri.AbsoluteUri))) return transformed;
            bool archiveOnlyScheme = isCid || baseUri.IsFile && uri.IsFile
                || (!baseUri.Scheme.Equals(Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)
                    && !baseUri.Scheme.Equals(Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)
                    && !baseUri.Scheme.Equals("data", StringComparison.OrdinalIgnoreCase)
                    && uri.Scheme.Equals(baseUri.Scheme, StringComparison.OrdinalIgnoreCase));
            return !archiveOnlyScheme || archiveUris.Contains(uri.AbsoluteUri) ? transformed : null;
        };
        options.ResourceUrlPolicy = resourcePolicy;
        return options;
    }

    private static void AddArchiveUri(HashSet<string> archiveUris, string? value, Uri baseUri) {
        if (string.IsNullOrWhiteSpace(value)) return;
        if (Uri.TryCreate(baseUri, RemoveUriFragment(value!), out Uri? resolved)) {
            archiveUris.Add(RemoveUriFragment(resolved).AbsoluteUri);
        }
    }

    private static IReadOnlyList<EmailDiagnostic> BuildResourceDiagnostics(
        IReadOnlyList<MhtmlResource> resources,
        Uri baseUri,
        string? rootContentId,
        string? rootContentLocation) {
        var diagnostics = new List<EmailDiagnostic>();
        var contentIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var contentLocations = new HashSet<string>(HtmlResourceIdentityComparer.Instance);
        var resolverIdentities = new Dictionary<string, int>(HtmlResourceIdentityComparer.Instance);
        if (!string.IsNullOrWhiteSpace(rootContentId)) contentIds.Add(rootContentId!);
        if (!string.IsNullOrWhiteSpace(rootContentLocation)) {
            string rawRootLocation = RemoveUriFragment(rootContentLocation!.Trim());
            if (Uri.TryCreate(baseUri, rawRootLocation, out _)) {
                string absoluteRootLocation = RemoveUriFragment(baseUri).AbsoluteUri;
                contentLocations.Add(absoluteRootLocation);
                resolverIdentities[rawRootLocation] = -1;
                resolverIdentities[absoluteRootLocation] = -1;
            } else {
                diagnostics.Add(new EmailDiagnostic(
                    MhtmlDiagnosticCodes.InvalidContentLocation,
                    "The selected HTML root Content-Location could not be resolved against the archive base URI.",
                    location: "root"));
            }
        }
        for (int index = 0; index < resources.Count; index++) {
            MhtmlResource resource = resources[index];
            if (!string.IsNullOrWhiteSpace(resource.ContentId) && !contentIds.Add(resource.ContentId!)) {
                diagnostics.Add(new EmailDiagnostic(
                    MhtmlDiagnosticCodes.DuplicateContentId,
                    "Duplicate Content-ID was retained in archive order; the first resource is used for resolution.",
                    location: "resource[" + index + "]"));
            }
            if (!string.IsNullOrWhiteSpace(resource.ContentLocation)) {
                string rawLocation = RemoveUriFragment(resource.ContentLocation!.Trim());
                RegisterResolverIdentity(rawLocation, index, resolverIdentities, diagnostics);
                if (!Uri.TryCreate(baseUri, rawLocation, out Uri? resolved)) {
                    diagnostics.Add(new EmailDiagnostic(
                        MhtmlDiagnosticCodes.InvalidContentLocation,
                        "Content-Location could not be resolved against the archive base URI.",
                        location: "resource[" + index + "]"));
                    continue;
                }
                string absoluteLocation = RemoveUriFragment(resolved).AbsoluteUri;
                RegisterResolverIdentity(absoluteLocation, index, resolverIdentities, diagnostics);
                if (!contentLocations.Add(absoluteLocation)) {
                    diagnostics.Add(new EmailDiagnostic(
                        MhtmlDiagnosticCodes.DuplicateContentLocation,
                        "Duplicate Content-Location was retained in archive order; the first resource is used for resolution.",
                        location: "resource[" + index + "]"));
                }
            }
        }
        return diagnostics;
    }

    private static void RegisterResolverIdentity(
        string identity,
        int resourceIndex,
        Dictionary<string, int> identities,
        List<EmailDiagnostic> diagnostics) {
        if (identities.TryGetValue(identity, out int existingIndex)) {
            if (existingIndex != resourceIndex) {
                diagnostics.Add(new EmailDiagnostic(
                    MhtmlDiagnosticCodes.DuplicateResourceIdentity,
                    "A filename or Content-Location resolver identity selects more than one MIME part.",
                    location: "resource[" + resourceIndex + "]"));
            }
            return;
        }
        identities.Add(identity, resourceIndex);
    }

    private static string RemoveUriFragment(string value) {
        int fragmentIndex = value.IndexOf('#');
        return fragmentIndex < 0 ? value : value.Substring(0, fragmentIndex);
    }

    private static Uri RemoveUriFragment(Uri value) => string.IsNullOrEmpty(value.Fragment)
        ? value
        : new UriBuilder(value) { Fragment = string.Empty }.Uri;

    private static Uri ResolveBaseUri(string? contentLocation, Uri? sourceBaseUri) {
        if (!string.IsNullOrWhiteSpace(contentLocation)) {
            if (Uri.TryCreate(contentLocation, UriKind.Absolute, out Uri? absolute)) return absolute;
            Uri relativeBase = sourceBaseUri ?? FallbackBaseUri;
            if (Uri.TryCreate(relativeBase, contentLocation, out Uri? resolved)) return resolved;
        }
        return sourceBaseUri ?? FallbackBaseUri;
    }

    private static Uri? CreateFileBaseUri(string path) {
        try {
            return new Uri(Path.GetFullPath(path));
        } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException ||
                                           exception is PathTooLongException) {
            return null;
        }
    }

    private static bool IsMultipartRelated(IEnumerable<EmailHeader> headers) {
        string? contentType = GetHeaderValue(headers, "Content-Type");
        if (contentType == null) return false;
        var diagnostics = new List<EmailDiagnostic>();
        MimeValue parsed = MimeValueParser.Parse(contentType, "text/plain", diagnostics, "Content-Type");
        return string.Equals(parsed.Value, "multipart/related", StringComparison.OrdinalIgnoreCase);
    }

    private static string? GetHeaderValue(IEnumerable<EmailHeader> headers, string name) =>
        headers.FirstOrDefault(header => string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase))?.Value;

    private static InvalidDataException CreateReadException(IEnumerable<EmailDiagnostic> diagnostics) {
        EmailDiagnostic? error = diagnostics.FirstOrDefault(diagnostic =>
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        return error == null
            ? new InvalidDataException("The MHTML archive could not be read.")
            : new InvalidDataException(string.Concat("The MHTML archive could not be read: ", error.Code,
                ": ", error.Message));
    }

    private static string? NormalizeOptional(string? value) =>
        string.IsNullOrWhiteSpace(value) ? null : value!.Trim();

    private static string? NormalizeContentId(string? value) =>
        string.IsNullOrWhiteSpace(value) ? null : value!.Trim().Trim('<', '>');

    private sealed class ManagedResourceResolver {
        private readonly HtmlUrlPolicy _fallbackResourceUrlPolicy;
        private readonly MhtmlRemoteResourcePolicy _remoteResourcePolicy;
        private readonly bool _includeEmbeddedResources;

        internal ManagedResourceResolver(
            MhtmlDocument document,
            HtmlUrlPolicy fallbackResourceUrlPolicy,
            MhtmlRemoteResourcePolicy remoteResourcePolicy,
            bool includeEmbeddedResources) {
            Document = document;
            _fallbackResourceUrlPolicy = fallbackResourceUrlPolicy;
            _remoteResourcePolicy = remoteResourcePolicy;
            _includeEmbeddedResources = includeEmbeddedResources;
        }

        internal MhtmlDocument Document { get; }
        internal HtmlUrlPolicy FallbackResourceUrlPolicy => _fallbackResourceUrlPolicy;

        internal ManagedResourceResolver WithEmbeddedResolution(bool includeEmbeddedResources) =>
            includeEmbeddedResources == _includeEmbeddedResources
                ? this
                : new ManagedResourceResolver(
                    Document,
                    _fallbackResourceUrlPolicy,
                    _remoteResourcePolicy,
                    includeEmbeddedResources);

        internal async Task<HtmlResolvedResource?> ResolveAsync(
            HtmlRenderResourceRequest request,
            CancellationToken cancellationToken) {
            HtmlResolvedResource? embedded = _includeEmbeddedResources
                ? await Document.ResolveResourceAsync(request, cancellationToken).ConfigureAwait(false)
                : null;
            if (embedded != null || _remoteResourcePolicy.ResourceFetcher == null) return embedded;
            return await Document.ResolveRemoteResourceAsync(
                request,
                _fallbackResourceUrlPolicy,
                _remoteResourcePolicy,
                cancellationToken).ConfigureAwait(false);
        }
    }
}
