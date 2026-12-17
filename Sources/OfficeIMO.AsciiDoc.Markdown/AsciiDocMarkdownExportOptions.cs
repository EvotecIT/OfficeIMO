namespace OfficeIMO.AsciiDoc.Markdown;

/// <summary>AsciiDoc-to-Markdown conversion behavior.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocMarkdownExportOptions : OfficeOutputOptions {
    private MarkdownSaveOptions _output = new MarkdownSaveOptions();

    /// <summary>Includes active and inactive document attributes in YAML front matter.</summary>
    public bool IncludeDocumentAttributesAsFrontMatter { get; set; } = true;

    /// <summary>What to write for unsupported AsciiDoc blocks: their source in fenced <c>asciidoc</c> code, or nothing.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; }

    /// <summary>Retains AsciiDoc comments as fenced source; otherwise records omission diagnostics.</summary>
    public bool PreserveCommentsAsSource { get; set; }

    /// <summary>Resolves document attributes in order before projecting semantic text, targets, and tables.</summary>
    public bool ExpandDocumentAttributes { get; set; } = true;

    /// <summary>Behavior for references that are undefined at their document position.</summary>
    public AsciiDocUndefinedAttributeBehavior UndefinedAttributeBehavior { get; set; } = AsciiDocUndefinedAttributeBehavior.Preserve;

    /// <summary>Maximum nested delimited-container projection depth.</summary>
    public int MaxBlockNestingDepth { get; set; } = 64;

    /// <summary>References used when converting a contextual block; document conversion creates this when null.</summary>
    public AsciiDocReferenceCatalog? References { get; set; }

    /// <summary>
    /// Markdown writer settings, including the encoding and line break, used when the conversion saves. The shared settings of
    /// this object (loss policy, file conflict, output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public MarkdownSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    internal HashSet<string> UsedFootnotes { get; } = new HashSet<string>(StringComparer.Ordinal);

    /// <summary>Creates an independent copy; the reference catalog is shared.</summary>
    public AsciiDocMarkdownExportOptions Clone() => (AsciiDocMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AsciiDocMarkdownExportOptions {
            IncludeDocumentAttributesAsFrontMatter = IncludeDocumentAttributesAsFrontMatter,
            UnsupportedContent = UnsupportedContent,
            PreserveCommentsAsSource = PreserveCommentsAsSource,
            ExpandDocumentAttributes = ExpandDocumentAttributes,
            UndefinedAttributeBehavior = UndefinedAttributeBehavior,
            MaxBlockNestingDepth = MaxBlockNestingDepth,
            References = References,
            Output = _output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown");
        if (Progress != null) throw new ArgumentException("AsciiDoc to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        if (!Enum.IsDefined(typeof(AsciiDocUndefinedAttributeBehavior), UndefinedAttributeBehavior)) throw new ArgumentOutOfRangeException(nameof(UndefinedAttributeBehavior));
        if (MaxBlockNestingDepth < 1) throw new ArgumentOutOfRangeException(nameof(MaxBlockNestingDepth), "MaxBlockNestingDepth must be positive.");
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested writer options take this object's shared settings.</summary>
    internal static AsciiDocMarkdownExportOptions CreateEffective(AsciiDocMarkdownExportOptions? options) {
        AsciiDocMarkdownExportOptions effective = options?.Clone() ?? new AsciiDocMarkdownExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective.Validate();
        return effective;
    }

    internal AsciiDocMarkdownExportOptions WithReferences(AsciiDocReferenceCatalog? references) {
        AsciiDocMarkdownExportOptions copy = Clone();
        copy.References ??= references;
        return copy;
    }
}
