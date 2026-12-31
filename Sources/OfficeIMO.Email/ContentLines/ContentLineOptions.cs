namespace OfficeIMO.Email;

/// <summary>Limits and decoding settings shared by the iCalendar and vCard readers.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ContentLineLoadOptions {
    // The default options below use it, so it comes first.
    private static readonly Encoding DefaultEncoding = new UTF8Encoding(false, true);

    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal static ContentLineLoadOptions Defaults { get; } = new ContentLineLoadOptions();

    /// <summary>The default limits for a part of a message, which keeps its source when it does not follow the format.</summary>
    internal static ContentLineLoadOptions StrictDefaults { get; } = new ContentLineLoadOptions { StrictParsing = true };

    /// <summary>Maximum source bytes accepted. Defaults to 16 MiB.</summary>
    public long MaxInputBytes { get; set; } = 16L * 1024L * 1024L;
    /// <summary>Maximum UTF-8 byte length of one unfolded logical line. Defaults to 16 MiB, like the source: the picture of a contact is one line.</summary>
    public int MaxUnfoldedLineBytes { get; set; } = 16 * 1024 * 1024;
    /// <summary>Maximum components accepted across the document.</summary>
    public int MaxComponents { get; set; } = 100000;
    /// <summary>Maximum properties accepted across the document.</summary>
    public int MaxProperties { get; set; } = 1000000;
    /// <summary>Maximum component nesting depth, up to the model traversal limit of 256. Defaults to 32.</summary>
    public int MaxNestingDepth { get; set; } = 32;
    /// <summary>
    /// Encoding used to decode the source. With the default, strict UTF-8, a byte order mark selects UTF-16, and a source that is
    /// not valid UTF-8 is read with the CHARSET of each property, or as Windows-1252.
    /// </summary>
    public Encoding Encoding { get; set; } = DefaultEncoding;

    /// <summary>
    /// Whether one line that does not follow the format refuses the whole document. By default such a line is left out, the
    /// valid entries are kept, and the report given to <see cref="OnReport"/> says where the line stands. Set this to true to
    /// get an exception instead. The limits always apply.
    /// </summary>
    public bool StrictParsing { get; set; }

    /// <summary>Whether the source decides about its encoding, because the caller did not.</summary>
    internal bool DetectsEncoding => ReferenceEquals(Encoding, DefaultEncoding);

    /// <summary>Limits for one source size, so that a line can be as long as the source. A part of a message has to follow the format, because the message keeps its source otherwise.</summary>
    internal static ContentLineLoadOptions ForSize(long maxBytes) => new ContentLineLoadOptions {
        StrictParsing = true, MaxInputBytes = Math.Max(1, maxBytes), MaxUnfoldedLineBytes = (int)Math.Min(int.MaxValue, Math.Max(1, maxBytes))
    };

    /// <summary>Limits for a document that this library has just written from objects in memory.</summary>
    internal static ContentLineLoadOptions ForOwnOutput(byte[] content) => ForOwnOutput(content.LongLength);

    /// <summary>Limits for a text of this many UTF-8 bytes that this library has just written from objects in memory.</summary>
    internal static ContentLineLoadOptions ForOwnOutput(long bytes) {
        ContentLineLoadOptions limits = ForSize(bytes);
        limits.MaxComponents = limits.MaxProperties = int.MaxValue;
        limits.MaxNestingDepth = ContentLineComponent.MaxTraversalDepth;
        return limits;
    }

    /// <summary>Creates an independent copy.</summary>
    public ContentLineLoadOptions Clone() {
        var copy = (ContentLineLoadOptions)MemberwiseClone();
        if (Encoding is { IsReadOnly: false }) copy.Encoding = (System.Text.Encoding)Encoding.Clone();
        return copy;
    }

    internal ContentLineLoadOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxUnfoldedLineBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxComponents);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxProperties);
        if (MaxNestingDepth <= 0 || MaxNestingDepth > ContentLineComponent.MaxTraversalDepth)
            throw new ArgumentOutOfRangeException(nameof(MaxNestingDepth));
        ArgumentNullException.ThrowIfNull(Encoding, nameof(Encoding));
        return this;
    }
}

/// <summary>Settings for writing iCalendar and vCard documents.</summary>
/// <remarks>The document is already in content-line form, so writing it loses nothing and <see cref="OfficeOutputOptions.LossPolicy"/> has no effect.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class ContentLineSaveOptions : OfficeOutputOptions {
    /// <summary>Creates writer options with the RFC-compatible defaults: UTF-8, lines folded at 75 octets and at most 16 MiB.</summary>
    public ContentLineSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 16L * 1024L * 1024L;
    }

    /// <summary>Maximum physical line length in encoded octets before folding. At least 4; defaults to 75.</summary>
    public int FoldAtOctets { get; set; } = 75;

    /// <summary>Output encoding. UTF-8 without a byte-order mark is the default.</summary>
    public Encoding Encoding { get; set; } = new UTF8Encoding(false);

    /// <summary>Creates an independent copy.</summary>
    public ContentLineSaveOptions Clone() => (ContentLineSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ContentLineSaveOptions { FoldAtOctets = FoldAtOctets, Encoding = Encoding is { IsReadOnly: false } ? (System.Text.Encoding)Encoding.Clone() : Encoding };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Calendar and contact");
        ArgumentOutOfRangeException.ThrowIfLessThan(FoldAtOctets, 4, nameof(FoldAtOctets));
        ArgumentNullException.ThrowIfNull(Encoding, nameof(Encoding));
    }

    /// <summary>The validated copy one save works with.</summary>
    internal static ContentLineSaveOptions Snapshot(ContentLineSaveOptions? options) {
        ContentLineSaveOptions copy = options?.Clone() ?? new ContentLineSaveOptions();
        copy.Validate();
        return copy;
    }
}
