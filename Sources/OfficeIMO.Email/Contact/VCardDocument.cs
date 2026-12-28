using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Supported vCard syntax versions.</summary>
public enum VCardVersion {
    /// <summary>Legacy vCard 2.1 compatibility syntax.</summary>
    V2_1 = 21,
    /// <summary>vCard 3.0 syntax.</summary>
    V3_0 = 30,
    /// <summary>RFC 6350 vCard 4.0 syntax.</summary>
    V4_0 = 40
}

/// <summary>The card version for <see cref="VCardDocument.Create(VCardCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class VCardCreateOptions {
    /// <summary>The version of the first card. Defaults to <see cref="VCardVersion.V4_0"/>.</summary>
    public VCardVersion Version { get; set; } = VCardVersion.V4_0;
}

/// <summary>A standalone vCard stream containing one or more ordered VCARD objects.</summary>
public sealed partial class VCardDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.VCard;

    /// <summary>Releases the document. Its in-memory model holds no open files or streams.</summary>
    public void Dispose() { }

    private readonly List<ContentLineComponent> _cards = new List<ContentLineComponent>();

    /// <summary>Creates a document with one card of the version on the options, vCard 4.0 by default.</summary>
    public static VCardDocument Create(VCardCreateOptions? options = null) {
        var document = new VCardDocument();
        document.AddCard(options?.Version ?? VCardVersion.V4_0);
        return document;
    }

    private VCardDocument() { }

    /// <summary>Ordered VCARD roots. Repeated, grouped, unknown, and extension properties are retained.</summary>
    public IList<ContentLineComponent> Cards => _cards;

    /// <summary>Adds an empty card with an explicit VERSION property.</summary>
    public ContentLineComponent AddCard(VCardVersion version = VCardVersion.V4_0) {
        var card = new ContentLineComponent("VCARD");
        card.AddProperty("VERSION", FormatVersion(version));
        _cards.Add(card);
        return card;
    }

    /// <summary>Adds an RFC 6350 group card with ordered MEMBER URI properties.</summary>
    public ContentLineComponent AddGroup(string formattedName, IEnumerable<string> memberUris) {
        ArgumentNullException.ThrowIfNull(formattedName);
        ArgumentNullException.ThrowIfNull(memberUris);
        ContentLineComponent card;
        if (_cards.Count == 1 && _cards[0].Properties.Count == 1 &&
            string.Equals(_cards[0].Properties[0].Name, "VERSION", StringComparison.OrdinalIgnoreCase)) {
            card = _cards[0];
            SetVersion(card, VCardVersion.V4_0);
        } else card = AddCard(VCardVersion.V4_0);
        card.SetVCardText("FN", formattedName);
        card.AddProperty("KIND", "group");
        foreach (string memberUri in memberUris) {
            if (string.IsNullOrWhiteSpace(memberUri))
                throw new ArgumentException("A group MEMBER URI cannot be empty.", nameof(memberUris));
            card.AddProperty("MEMBER", memberUri);
        }
        return card;
    }

    /// <summary>Gets a card's declared syntax version.</summary>
    public static VCardVersion GetVersion(ContentLineComponent card) {
        ArgumentNullException.ThrowIfNull(card);
        ContentLineProperty? property = card.GetFirstProperty("VERSION");
        if (property == null) throw new InvalidDataException("A VCARD component does not declare VERSION.");
        return ParseVersion(property.Value);
    }

    /// <summary>Replaces a card's declared syntax version.</summary>
    public static void SetVersion(ContentLineComponent card, VCardVersion version) {
        ArgumentNullException.ThrowIfNull(card);
        for (int index = card.Properties.Count - 1; index >= 0; index--) {
            if (string.Equals(card.Properties[index].Name, "VERSION", StringComparison.OrdinalIgnoreCase))
                card.Properties.RemoveAt(index);
        }
        card.Properties.Insert(0, new ContentLineProperty("VERSION", FormatVersion(version)));
    }

    /// <summary>Parses a vCard stream from text.</summary>
    /// <param name="text">The vCard text.</param>
    /// <param name="options">Limits, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the parse.</param>
    public static VCardDocument Parse(string text, ContentLineLoadOptions? options = null, CancellationToken cancellationToken = default) => ContentLineDocumentIO.Load("vCard", options, diagnostics => {
        cancellationToken.ThrowIfCancellationRequested();
        return Parse(text, options, diagnostics);
    });

    internal static VCardDocument Parse(string text, ContentLineLoadOptions? options, ICollection<EmailDiagnostic> diagnostics) =>
        FromComponents(ContentLineCodec.Parse(text, (options ?? ContentLineLoadOptions.Defaults).Validated(),
            decodeRfc6868Parameters: false, diagnostics));

    /// <summary>Loads a vCard stream from memory.</summary>
    /// <param name="bytes">The encoded vCard bytes.</param>
    /// <param name="options">Limits and the source encoding, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static VCardDocument Load(ReadOnlyMemory<byte> bytes, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) => ContentLineDocumentIO.Load("vCard", options, diagnostics => {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => FromComponents(ContentLineCodec.Parse(EmailBytes.AsArray(bytes), (options ?? ContentLineLoadOptions.Defaults).Validated(),
            decodeRfc6868Parameters: false, diagnostics)));
    });

    /// <summary>Loads a vCard file.</summary>
    public static VCardDocument Load(string path, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        VCardDocument document = Load(ContentLineDocumentIO.Read(path, effective, cancellationToken), effective, cancellationToken);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Loads from a caller-owned stream without closing it.</summary>
    public static VCardDocument Load(Stream stream, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        return Load(ContentLineDocumentIO.Read(stream, effective, cancellationToken), effective, cancellationToken);
    }

    /// <summary>Asynchronously loads a vCard file.</summary>
    public static async Task<VCardDocument> LoadAsync(string path, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        VCardDocument document = Load(await ContentLineDocumentIO.ReadAsync(path, effective, cancellationToken)
            .ConfigureAwait(false), effective, cancellationToken);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Asynchronously loads from a caller-owned stream without closing it.</summary>
    public static async Task<VCardDocument> LoadAsync(Stream stream, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        return Load(await ContentLineDocumentIO.ReadAsync(stream, effective, cancellationToken)
            .ConfigureAwait(false), effective, cancellationToken);
    }

    /// <summary>Serializes this document to text using the configured output encoding.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public string ToVCard(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ContentLineSaveOptions effective = ContentLineSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var saved = new OfficeSaveReport("vCard");
            string text = effective.Encoding.GetString(SerializeCore(effective, saved));
            report = saved.ToStream("vCard", Cards.Count);
            return text;
        });
    }

    /// <summary>Gets the file this document was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("vCard", path, options, Cards.Count, saved => SerializeCore(options, saved), cancellationToken);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("vCard", stream, options, Cards.Count, saved => SerializeCore(options, saved), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("vCard", path, options, Cards.Count, saved => SerializeCore(options, saved), cancellationToken).ConfigureAwait(false);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("vCard", stream, options, Cards.Count, saved => SerializeCore(options, saved), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = ContentLineSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(SerializeCore(options, new OfficeSaveReport("vCard")), options);
    }

    private byte[] SerializeCore(ContentLineSaveOptions options, OfficeSaveReport saved) {
        ValidateCards(_cards);
        return ContentLineCodec.Serialize(_cards, options, "vCard", saved,
            card => GetVersion(card) == VCardVersion.V4_0
                ? ContentLineParameterEncoding.Rfc6868
                : ContentLineParameterEncoding.Legacy);
    }

    private static VCardDocument FromComponents(IReadOnlyList<ContentLineComponent> components) {
        if (components.Count == 0) throw new InvalidDataException("The vCard stream does not contain VCARD.");
        ValidateCards(components);
        var document = new VCardDocument();
        foreach (ContentLineComponent component in components) {
            if (GetVersion(component) == VCardVersion.V4_0)
                ContentLineCodec.DecodeRfc6868Parameters(component);
            document._cards.Add(component);
        }
        return document;
    }

    private static void ValidateCards(IEnumerable<ContentLineComponent> cards) {
        int count = 0;
        foreach (ContentLineComponent card in cards) {
            count++;
            if (!string.Equals(card.Name, "VCARD", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The vCard stream contains a non-VCARD root component.");
            GetVersion(card);
        }
        if (count == 0) throw new InvalidDataException("The vCard document does not contain a card.");
    }

    private static VCardVersion ParseVersion(string value) {
        if (string.Equals(value, "2.1", StringComparison.Ordinal)) return VCardVersion.V2_1;
        if (string.Equals(value, "3.0", StringComparison.Ordinal)) return VCardVersion.V3_0;
        if (string.Equals(value, "4.0", StringComparison.Ordinal)) return VCardVersion.V4_0;
        throw new InvalidDataException("Unsupported vCard VERSION '" + value + "'.");
    }

    private static string FormatVersion(VCardVersion version) {
        switch (version) {
            case VCardVersion.V2_1: return "2.1";
            case VCardVersion.V3_0: return "3.0";
            case VCardVersion.V4_0: return "4.0";
            default: throw new ArgumentOutOfRangeException(nameof(version));
        }
    }
}
