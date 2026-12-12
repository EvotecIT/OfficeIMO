namespace OfficeIMO.Email;

/// <summary>Bounded parser policy shared by first-class iCalendar and vCard readers.</summary>
public sealed class ContentLineReaderOptions {
    /// <summary>Default bounded reader policy.</summary>
    public static ContentLineReaderOptions Default { get; } = new ContentLineReaderOptions();

    /// <summary>Creates a bounded content-line reader policy.</summary>
    public ContentLineReaderOptions(long maxInputBytes = 16L * 1024L * 1024L,
        int maxUnfoldedLineBytes = 1024 * 1024, int maxComponents = 100000,
        int maxProperties = 1000000, int maxNestingDepth = 32, Encoding? encoding = null) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxUnfoldedLineBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxComponents);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxProperties);
        if (maxNestingDepth <= 0 || maxNestingDepth > ContentLineComponent.MaximumTraversalDepth)
            throw new ArgumentOutOfRangeException(nameof(maxNestingDepth));
        MaxInputBytes = maxInputBytes;
        MaxUnfoldedLineBytes = maxUnfoldedLineBytes;
        MaxComponents = maxComponents;
        MaxProperties = maxProperties;
        MaxNestingDepth = maxNestingDepth;
        Encoding = encoding ?? new UTF8Encoding(false, true);
    }

    /// <summary>Maximum source bytes accepted.</summary>
    public long MaxInputBytes { get; }
    /// <summary>Maximum UTF-8 byte length of one unfolded logical line.</summary>
    public int MaxUnfoldedLineBytes { get; }
    /// <summary>Maximum components accepted across the document.</summary>
    public int MaxComponents { get; }
    /// <summary>Maximum properties accepted across the document.</summary>
    public int MaxProperties { get; }
    /// <summary>Maximum component nesting depth, up to the model traversal limit of 256.</summary>
    public int MaxNestingDepth { get; }
    /// <summary>Encoding used to decode the source. UTF-8 without replacement fallback is the default.</summary>
    public Encoding Encoding { get; }
}

/// <summary>Settings for writing iCalendar and vCard documents.</summary>
/// <remarks>The document is already in content-line form, so writing it loses nothing and <see cref="OfficeOutputOptions.LossPolicy"/> has no effect.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class ContentLineWriterOptions : OfficeOutputOptions {
    /// <summary>Creates writer options with the RFC-compatible defaults: UTF-8, lines folded at 75 octets and at most 16 MiB.</summary>
    public ContentLineWriterOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = 16L * 1024L * 1024L;
    }

    /// <summary>Maximum physical line length in encoded octets before folding. At least 4; defaults to 75.</summary>
    public int FoldAtOctets { get; set; } = 75;

    /// <summary>Output encoding. UTF-8 without a byte-order mark is the default.</summary>
    public Encoding Encoding { get; set; } = new UTF8Encoding(false);

    /// <summary>Creates an independent copy.</summary>
    public ContentLineWriterOptions Clone() => (ContentLineWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ContentLineWriterOptions { FoldAtOctets = FoldAtOctets, Encoding = Encoding };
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
    internal static ContentLineWriterOptions Snapshot(ContentLineWriterOptions? options) {
        ContentLineWriterOptions copy = options?.Clone() ?? new ContentLineWriterOptions();
        copy.Validate();
        return copy;
    }
}
