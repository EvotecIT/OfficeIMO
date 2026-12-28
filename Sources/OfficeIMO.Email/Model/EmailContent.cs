namespace OfficeIMO.Email;

/// <summary>Contains the available body alternatives for an email or Outlook item.</summary>
public sealed class EmailBody {
    private readonly List<EmailHeader> _htmlMimeHeaders = new List<EmailHeader>();
    private readonly Dictionary<string, string> _relatedContentTypeParameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    /// <summary>Plain-text alternative.</summary>
    public string? Text { get; set; }

    /// <summary>HTML alternative.</summary>
    public string? Html { get; set; }

    /// <summary>Decompressed, byte-preserving RTF source when present.</summary>
    public string? Rtf { get; set; }

    /// <summary>Declared charset for the selected plain-text body.</summary>
    public string? TextCharset { get; set; }

    /// <summary>Declared charset for the selected HTML body.</summary>
    public string? HtmlCharset { get; set; }

    /// <summary>Content-ID attached to the selected HTML MIME body part, without angle brackets.</summary>
    public string? HtmlContentId { get; set; }

    /// <summary>Content location attached to the selected HTML MIME body part.</summary>
    public string? HtmlContentLocation { get; set; }

    /// <summary>
    /// True when the selected HTML part is the root of a MIME <c>multipart/related</c> entity. Writers preserve the
    /// related container even when it currently has no resource parts.
    /// </summary>
    public bool IsHtmlRelatedRoot { get; set; }

    internal IList<EmailHeader> HtmlMimeHeaders => _htmlMimeHeaders;
    internal IDictionary<string, string> RelatedContentTypeParameters => _relatedContentTypeParameters;
    internal string? HtmlTransferEncoding { get; set; }
    internal byte[]? HtmlDecodedBytes { get; set; }
    internal Encoding? HtmlEncodingOverride { get; set; }
    internal byte[]? HtmlEncodingPreamble { get; set; }
    internal bool HtmlWebDecodingWasAmbiguous { get; set; }
    internal bool HtmlMimeDecodingWasAmbiguous { get; set; }
    internal bool HtmlMimeTransferDecodingWasAmbiguous { get; set; }
    internal bool PreserveHtmlMimeHeadersOnWrite { get; set; }

    internal MimeUndecodedBody? UndecodedTextSource { private get; set; }
    internal MimeUndecodedBody? UndecodedHtmlSource { private get; set; }
    internal MimeUndecodedBody? UndecodedRtfSource { private get; set; }

    internal MimeBodySequence? SequenceSource { private get; set; }

    /// <summary>The separate parts that this body was joined from, until the caller sets another body.</summary>
    internal MimeBodySequence? Sequence => SequenceSource?.IfUnchanged(this);

    internal void MoveSequenceAfterRemoval(int attachmentIndex) => SequenceSource = SequenceSource?.WithoutAttachment(attachmentIndex);

    /// <summary>The encoded source of a body that could not be decoded, until the caller sets another body.</summary>
    internal MimeUndecodedBody? UndecodedText => UndecodedTextSource?.IfUnchanged(Text);
    internal MimeUndecodedBody? UndecodedHtml => UndecodedHtmlSource?.IfUnchanged(Html);
    internal MimeUndecodedBody? UndecodedRtf => UndecodedRtfSource?.IfUnchanged(Rtf);

    // One form joined from several parts, of which at least one could not be decoded.
    internal string? JoinedUndecodedText { private get; set; }
    internal string? JoinedUndecodedHtml { private get; set; }

    /// <summary>Whether the text is or contains the encoded source of a part that could not be decoded.</summary>
    internal bool HasUndecodedText => UndecodedText != null || Text != null && Text == JoinedUndecodedText || Text != null && Sequence?.Blocks.Any(block => block.Body.SuppliesUndecodedText) == true;
    internal bool HasUndecodedHtml => UndecodedHtml != null || Html != null && Html == JoinedUndecodedHtml || Html != null && Sequence?.Blocks.Any(block =>
        block.Body.Html != null ? block.Body.HasUndecodedHtml : block.Body.SuppliesUndecodedText) == true;

    // A joined body takes the text of a part that has none from its HTML or rich text.
    private bool SuppliesUndecodedText => Text != null ? HasUndecodedText : HasUndecodedHtml || UndecodedRtf != null;

    /// <summary>
    /// Copies the bodies into a new message. The retained part headers and source bytes of the HTML part describe the
    /// original part, so they are left out and the copy is written as a new one.
    /// </summary>
    internal void CopyTo(EmailBody target) {
        target.Text = Text;
        target.Html = Html;
        target.Rtf = Rtf;
        target.TextCharset = TextCharset;
        target.HtmlCharset = HtmlCharset;
        target.HtmlContentId = HtmlContentId;
        target.HtmlContentLocation = HtmlContentLocation;
        target.IsHtmlRelatedRoot = IsHtmlRelatedRoot;
        target.UndecodedTextSource = UndecodedTextSource;
        target.UndecodedHtmlSource = UndecodedHtmlSource;
        target.UndecodedRtfSource = UndecodedRtfSource;
        target.JoinedUndecodedText = JoinedUndecodedText;
        target.JoinedUndecodedHtml = JoinedUndecodedHtml;
        target.SequenceSource = SequenceSource;
        foreach (KeyValuePair<string, string> parameter in _relatedContentTypeParameters)
            target._relatedContentTypeParameters[parameter.Key] = parameter.Value;
    }
}

/// <summary>Represents a file, inline resource, or embedded item attachment.</summary>
public sealed partial class EmailAttachment {
    private readonly List<MapiProperty> _mapiProperties = new List<MapiProperty>();
    private MapiPropertyBag? _mapi;
    private readonly Dictionary<string, string> _contentTypeParameters = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, byte[]> _structuredStorageStreams = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
    private readonly List<TnefAttribute> _tnefAttributes = new List<TnefAttribute>();
    private readonly List<EmailHeader> _mimeHeaders = new List<EmailHeader>();
    internal bool IsProjectedSemanticContent { get; set; }
    /// <summary>Whether this is the picture that the vCard of the document holds.</summary>
    internal bool IsReadFromVCard { get; set; }
    internal bool IsMimeAttachment { get; set; }
    internal bool IsMimeBodyPart { get; set; }
    // Location of the multipart entity that holds this part; null for sources without a MIME structure.
    internal string? MimeContainerLocation { get; set; }
    // Location of the part itself while its message is being read.
    internal string? MimeLocation { get; set; }
    internal IList<EmailHeader> MimeHeaders => _mimeHeaders;
    internal string? MimeTransferEncoding { get; set; }
    internal bool MimeDecodingWasAmbiguous { get; set; }
    internal bool PreserveMimeHeadersOnWrite { get; set; }
    /// <summary>Whether this is the second part of a multipart/signed entity, which holds the signature of the first.</summary>
    internal bool IsDetachedSignature { get; set; }
    private byte[]? _originalMessageState;
    private byte[]? _originalContentHash;
    private byte[]? _content;
    private byte[]? _undecodedContent;
    private byte[]? _undecodedHash;
    private IEmailContentSource? _undecodedSource;
    private EmailDocument? _undecodedMessage;
    private byte[]? _undecodedMessageState;

    /// <summary>Copies the attachment. Content, content sources and embedded messages are shared, not duplicated.</summary>
    internal EmailAttachment CreateCopy() {
        var copy = new EmailAttachment {
            IsProjectedSemanticContent = IsProjectedSemanticContent,
            IsReadFromVCard = IsReadFromVCard,
            IsMimeAttachment = IsMimeAttachment,
            IsMimeBodyPart = IsMimeBodyPart,
            MimeTransferEncoding = MimeTransferEncoding,
            MimeDecodingWasAmbiguous = MimeDecodingWasAmbiguous,
            PreserveMimeHeadersOnWrite = PreserveMimeHeadersOnWrite,
            IsDetachedSignature = IsDetachedSignature,
            _originalMessageState = _originalMessageState,
            _originalContentHash = _originalContentHash,
            FileName = FileName,
            ContentType = ContentType,
            ContentId = ContentId,
            ContentLocation = ContentLocation,
            IsInline = IsInline,
            IsMimeRelated = IsMimeRelated,
            IsHidden = IsHidden,
            IsContactPhoto = IsContactPhoto,
            RenderingPosition = RenderingPosition,
            CreatedDate = CreatedDate,
            ModifiedDate = ModifiedDate,
            LinkedPath = LinkedPath,
            Content = Content,
            Length = Length,
            ContentSource = ContentSource,
            EmbeddedDocument = EmbeddedDocument,
            MapiAttachMethod = MapiAttachMethod,
            _undecodedContent = _undecodedContent,
            _undecodedHash = _undecodedHash,
            _undecodedSource = _undecodedSource,
            _undecodedMessage = _undecodedMessage,
            _undecodedMessageState = _undecodedMessageState
        };
        copy._mimeHeaders.AddRange(_mimeHeaders.Select(header => new EmailHeader(header.Name, header.Value, header.RawValue)));
        copy._mapiProperties.AddRange(_mapiProperties.Select(Store.MapiPropertySnapshot.Clone));
        copy._tnefAttributes.AddRange(_tnefAttributes);
        foreach (KeyValuePair<string, string> parameter in _contentTypeParameters) copy._contentTypeParameters[parameter.Key] = parameter.Value;
        foreach (KeyValuePair<string, byte[]> stream in _structuredStorageStreams) copy._structuredStorageStreams[stream.Key] = stream.Value;
        return copy;
    }

    /// <summary>
    /// Lets MIME output write <see cref="Content"/> as the attached message, when <see cref="HoldsOriginalMessage"/> is true.
    /// Content that a message part cannot carry unchanged is kept only for a signed message, which cannot be written again.
    /// Either way a later replacement of the content is noticed.
    /// </summary>
    /// <param name="source">The attachment this one shares its content with. What is known about its content also holds here.</param>
    internal void KeepOriginalMessage(EmailAttachment? source = null) {
        if (EmbeddedDocument == null || Content == null) return;
        if (source?._originalContentHash != null) {
            _originalMessageState = source._originalMessageState;
            _originalContentHash = source._originalContentHash;
            return;
        }
        _originalContentHash = ComputeHash(Content);
        byte[]? state = GetOriginalMessageState(out bool isSigned);
        if (state != null && (isSigned || MimeWriter.CarriesMessageUnchanged(Content))) _originalMessageState = state;
    }

    /// <summary>
    /// True when the content is the EML source of the attached message as it is now, so that using it keeps signatures valid.
    /// An edited message, or one with a Bcc field that regeneration would leave out, does not count.
    /// </summary>
    internal bool HoldsOriginalMessage(EmailLoadOptions limits, CancellationToken cancellationToken) =>
        GetOriginalMessageState(out _, limits, cancellationToken) != null;

    private byte[]? GetOriginalMessageState(out bool isSigned, EmailLoadOptions? limits = null, CancellationToken cancellationToken = default) {
        isSigned = false;
        if (EmbeddedDocument == null || Content == null || !CanComeFromEml(EmbeddedDocument, out bool hasBcc, out isSigned) || hasBcc) return null;
        long binaryLimit = limits?.MaxTotalAttachmentBytes ?? long.MaxValue;
        byte[]? state = EmailDocumentStateFingerprint.TryCompute(EmbeddedDocument, maximumBinaryBytes: binaryLimit, cancellationToken: cancellationToken);
        if (state == null) return null;
        try {
            using EmailDocument original = EmailDocument.Load(Content, limits, cancellationToken);
            return original.Format == EmailFileFormat.Eml && EmailDocumentStateFingerprint.Matches(original, state,
                maximumBinaryBytes: binaryLimit, cancellationToken: cancellationToken) ? state : null;
        } catch (Exception exception) when (exception is IOException or InvalidDataException) {
            return null;
        }
    }

    /// <summary>
    /// Looks at the message and the messages in it without recursion. A cycle, a shared message or nesting beyond the read
    /// limit cannot come from EML, and must not reach the recursive fingerprint.
    /// </summary>
    private static bool CanComeFromEml(EmailDocument message, out bool hasBcc, out bool isSigned) {
        hasBcc = isSigned = false;
        var visited = new HashSet<EmailDocument>();
        var pending = new Stack<(EmailDocument Document, int Depth)>();
        pending.Push((message, 0));
        while (pending.Count > 0) {
            (EmailDocument document, int depth) = pending.Pop();
            if (depth > EmailLoadOptions.Defaults.MaxNestedMessageDepth || !visited.Add(document) ||
                document.TaskCommunication?.EmbeddedTask != null) return false;
            isSigned |= document.Protection.Kind != EmailProtectionKind.None;
            foreach (EmailHeader header in document.Headers) {
                hasBcc |= string.Equals(header.Name, "Bcc", StringComparison.OrdinalIgnoreCase);
                isSigned |= EmailTransportIntegrity.IsBodySignature(header.Name);
            }
            foreach (EmailAttachment attachment in document.Attachments) {
                if (attachment.EmbeddedDocument != null) pending.Push((attachment.EmbeddedDocument, depth + 1));
                // An attached message that was not read can have a Bcc field too.
                else hasBcc |= attachment.MapiAttachMethod == 5;
            }
        }
        return true;
    }

    /// <summary>True when the content is written as the attached message. An edit of the message or the content turns this off.</summary>
    internal bool WritesOriginalMessage => _originalMessageState != null && EmbeddedDocument != null && Content != null &&
        !HasReplacedOriginalContent && CanComeFromEml(EmbeddedDocument, out _, out _) &&
        EmailDocumentStateFingerprint.Matches(EmbeddedDocument, _originalMessageState);

    /// <summary>True when the content was changed after <see cref="KeepOriginalMessage"/>, so it is no longer the attached message.</summary>
    internal bool HasReplacedOriginalContent => _originalContentHash != null && EmbeddedDocument != null && Content != null &&
        !ComputeHash(Content).AsSpan().SequenceEqual(_originalContentHash);

    /// <summary>Records that the current content is the encoded source, because it could not be decoded.</summary>
    internal void MarkContentUndecoded() {
        _undecodedContent = Content;
        _undecodedHash = Content == null ? null : ComputeHash(Content);
        _undecodedSource = ContentSource;
        _undecodedMessage = EmbeddedDocument;
        _undecodedMessageState = EmbeddedDocument == null ? null : EmailDocumentStateFingerprint.TryCompute(EmbeddedDocument);
    }

    /// <summary>True while the message read from the encoded source was not edited.</summary>
    internal bool HasUneditedUndecodedMessage => EmbeddedDocument == null ||
        _undecodedMessageState != null && EmailDocumentStateFingerprint.Matches(EmbeddedDocument, _undecodedMessageState);

    /// <summary>True while the content still is the encoded source that could not be decoded.</summary>
    internal bool HasUndecodedContent {
        get {
            if (_undecodedContent == null && _undecodedSource == null) return false;
            if (EmbeddedDocument != null && !ReferenceEquals(EmbeddedDocument, _undecodedMessage)) return false;
            // The caller can also edit the retained array in place.
            return ReferenceEquals(Content, _undecodedContent) && ReferenceEquals(ContentSource, _undecodedSource) &&
                (_undecodedHash == null || ComputeHash(_undecodedContent!).AsSpan().SequenceEqual(_undecodedHash));
        }
    }

    private static byte[] ComputeHash(byte[] content) {
        using var algorithm = System.Security.Cryptography.SHA256.Create();
        return algorithm.ComputeHash(content);
    }

    /// <summary>Attachment filename.</summary>
    public string? FileName { get; set; }

    /// <summary>Declared MIME content type.</summary>
    public string? ContentType { get; set; }

    /// <summary>Declared MIME content-type parameters other than the attachment filename.</summary>
    public IDictionary<string, string> ContentTypeParameters => _contentTypeParameters;

    /// <summary>Content-ID used by inline references.</summary>
    public string? ContentId { get; set; }

    /// <summary>Content location used by inline references.</summary>
    public string? ContentLocation { get; set; }

    /// <summary>True when the source marks the attachment as inline.</summary>
    public bool IsInline { get; set; }

    /// <summary>
    /// True when the source places this part inside the MIME related-resource set. Writers also infer related
    /// membership from exact HTML Content-ID and Content-Location references.
    /// </summary>
    public bool IsMimeRelated { get; set; }

    /// <summary>True when Outlook marks the attachment hidden.</summary>
    public bool IsHidden { get; set; }

    /// <summary>True when the attachment is the picture for an Outlook contact.</summary>
    public bool IsContactPhoto { get; set; }

    /// <summary>RTF rendering position, or -1 when not rendered in the body.</summary>
    public int RenderingPosition { get; set; } = -1;

    /// <summary>Attachment creation timestamp.</summary>
    public DateTimeOffset? CreatedDate { get; set; }

    /// <summary>Attachment modification timestamp.</summary>
    public DateTimeOffset? ModifiedDate { get; set; }

    /// <summary>Linked attachment path for by-reference attachment methods.</summary>
    public string? LinkedPath { get; set; }

    /// <summary>
    /// Decoded payload length. Setting <see cref="Content"/> updates it. A reader that leaves the content out still sets the length.
    /// </summary>
    public long Length { get; set; }

    /// <summary>Decoded content when requested by reader options. Setting it also sets <see cref="Length"/>.</summary>
    public byte[]? Content {
        get => _content;
        set {
            _content = value;
            if (value != null) Length = value.LongLength;
        }
    }

    /// <summary>
    /// Reopenable decoded content used when retaining a byte array is undesirable. Writers prefer
    /// <see cref="Content"/> when both representations are present.
    /// </summary>
    public IEmailContentSource? ContentSource { get; set; }

    /// <summary>Opens decoded attachment content without transferring ownership of the attachment.</summary>
    public Stream OpenContentStream() {
        if (Content != null) return new MemoryStream(Content, writable: false);
        if (ContentSource != null) {
            Stream stream = ContentSource.OpenRead();
            if (stream == null || !stream.CanRead) {
                stream?.Dispose();
                throw new InvalidDataException("The attachment content source did not return a readable stream.");
            }
            return stream;
        }
        return new MemoryStream(Array.Empty<byte>(), writable: false);
    }

    /// <summary>Asynchronously opens decoded attachment content.</summary>
    public async Task<Stream> OpenContentStreamAsync(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (Content != null) return new MemoryStream(Content, writable: false);
        if (ContentSource != null) {
            Stream stream = await ContentSource.OpenReadAsync(cancellationToken).ConfigureAwait(false);
            if (stream == null || !stream.CanRead) {
                stream?.Dispose();
                throw new InvalidDataException("The attachment content source did not return a readable stream.");
            }
            return stream;
        }
        return new MemoryStream(Array.Empty<byte>(), writable: false);
    }

    /// <summary>Embedded message or Outlook item when the attachment is structured.</summary>
    public EmailDocument? EmbeddedDocument { get; set; }

    /// <summary>MSG attachment method, such as 1 for by-value or 5 for embedded message.</summary>
    public int? MapiAttachMethod { get; set; }

    /// <summary>Attachment-level MAPI properties. Use <see cref="Mapi"/>, <see cref="AddMapiProperty"/> or <see cref="RemoveMapiProperty"/> to change them.</summary>
    public IReadOnlyList<MapiProperty> MapiProperties => _mapiProperties;

    internal List<MapiProperty> MapiPropertyList => _mapiProperties;
    internal List<TnefAttribute> TnefAttributeList => _tnefAttributes;

    /// <summary>Appends an attachment-level MAPI property and returns it.</summary>
    public MapiProperty AddMapiProperty(MapiProperty property) {
        ArgumentNullException.ThrowIfNull(property);
        _mapiProperties.Add(property);
        return property;
    }

    /// <summary>Removes an attachment-level MAPI property. Returns false when it is not on this attachment.</summary>
    public bool RemoveMapiProperty(MapiProperty property) => _mapiProperties.Remove(property);

    /// <summary>Appends a raw attachment-level TNEF attribute and returns it.</summary>
    public TnefAttribute AddTnefAttribute(TnefAttribute attribute) {
        ArgumentNullException.ThrowIfNull(attribute);
        _tnefAttributes.Add(attribute);
        return attribute;
    }

    /// <summary>Removes a raw attachment-level TNEF attribute. Returns false when it is not on this attachment.</summary>
    public bool RemoveTnefAttribute(TnefAttribute attribute) => _tnefAttributes.Remove(attribute);

    /// <summary>Typed MAPI access backed by the exact <see cref="MapiProperties"/> collection.</summary>
    public MapiPropertyBag Mapi => _mapi ?? (_mapi = new MapiPropertyBag(_mapiProperties));

    /// <summary>Relative CFB streams retained for an OLE, embedded MSG, or custom-storage attachment.</summary>
    public IDictionary<string, byte[]> StructuredStorageStreams => _structuredStorageStreams;

    /// <summary>Ordered raw attachment-level TNEF attributes.</summary>
    public IReadOnlyList<TnefAttribute> TnefAttributes => _tnefAttributes;
}
