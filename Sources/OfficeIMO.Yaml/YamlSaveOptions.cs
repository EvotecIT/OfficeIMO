namespace OfficeIMO.Yaml;

/// <summary>
/// Settings for saving a <see cref="YamlDocument"/>. The default save changes only edited text; everything else is
/// copied from the source byte for byte.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save: a
/// <see cref="Reformat"/> that would drop a comment throws <see cref="OfficeConversionException"/> and writes nothing, and
/// <see cref="OfficeLossPolicy.Report"/> drops it. Other saves keep everything.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the encoded output. YAML saves format no culture-dependent values and report no progress, so
/// <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class YamlSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public YamlSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>
    /// Gets or sets whether to write the whole document anew through the emitter instead of copying untouched text, to
    /// normalize indentation. Values, scalar spellings and styles, anchors, tags, comments and the blank lines above
    /// entries are kept; multi-line plain and folded scalars are laid out again, and comments inside flow collections
    /// are dropped, which <see cref="OfficeOutputOptions.LossPolicy"/> must allow. Documents loaded with <see cref="YamlDialect.Unity"/> cannot be reformatted.
    /// Defaults to <see langword="false"/>.
    /// </summary>
    public bool Reformat { get; set; }

    /// <summary>
    /// Gets or sets the mapping indentation a reformat uses (1 to 9), or <see langword="null"/> (the default) for the one
    /// inferred from the document. See <see cref="YamlWriterOptions.MappingIndent"/>.
    /// </summary>
    public int? MappingIndent { get; set; }

    /// <summary>
    /// Gets or sets the sequence indentation a reformat uses (2 to 10), or <see langword="null"/> (the default) for the one
    /// inferred from the document. See <see cref="YamlWriterOptions.SequenceIndent"/>.
    /// </summary>
    public int? SequenceIndent { get; set; }

    /// <summary>
    /// Gets or sets the sequence dash offset a reformat uses (0 to 8), or <see langword="null"/> (the default) for the one
    /// inferred from the document. See <see cref="YamlWriterOptions.SequenceDashOffset"/>.
    /// </summary>
    public int? SequenceDashOffset { get; set; }

    /// <summary>
    /// Gets or sets the line break a reformat writes, <c>"\n"</c> or <c>"\r\n"</c>, or <see langword="null"/> (the default)
    /// for the one the document uses most.
    /// </summary>
    public string? NewLine { get; set; }

    /// <summary>
    /// Gets or sets the quotes a reformat gives quoted scalars: <see cref="YamlStyle.SingleQuoted"/> (except where a value
    /// needs double-quoted escapes) or <see cref="YamlStyle.DoubleQuoted"/>. <see cref="YamlStyle.None"/> (the default)
    /// keeps each scalar's own quotes. Plain scalars stay plain, and strings that would read as another type stay quoted.
    /// </summary>
    public YamlStyle QuoteStyle { get; set; }

    /// <summary>
    /// Gets or sets whether a reformat ends the text with a line break. Defaults to <see langword="true"/>. With
    /// <see langword="false"/> the final break is left out unless a block scalar at the end needs it for its value.
    /// </summary>
    public bool FinalNewline { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public YamlSaveOptions Clone() => (YamlSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new YamlSaveOptions {
            Reformat = Reformat,
            MappingIndent = MappingIndent,
            SequenceIndent = SequenceIndent,
            SequenceDashOffset = SequenceDashOffset,
            NewLine = NewLine,
            QuoteStyle = QuoteStyle,
            FinalNewline = FinalNewline
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("YAML");
        if (Progress != null) throw new ArgumentException("YAML saves report no progress, so Progress must stay null.", nameof(Progress));
        // Each set value is checked here; the indent and dash-offset combination is checked against the layout a reformat
        // resolves from the document, because an unset value comes from the inferred layout.
        CheckRange(MappingIndent, 1, 9, nameof(MappingIndent));
        CheckRange(SequenceIndent, 2, 10, nameof(SequenceIndent));
        CheckRange(SequenceDashOffset, 0, 8, nameof(SequenceDashOffset));
        if (SequenceIndent is int indent && SequenceDashOffset is int offset && indent < offset + 2)
            throw new ArgumentException("SequenceIndent (" + indent + ") must be at least SequenceDashOffset (" + offset + ") + 2.", nameof(SequenceIndent));
        if (NewLine is not (null or "\n" or "\r\n")) throw new ArgumentException("The line break must be \"\\n\" or \"\\r\\n\".", nameof(NewLine));
        if (QuoteStyle is not (YamlStyle.None or YamlStyle.SingleQuoted or YamlStyle.DoubleQuoted))
            throw new ArgumentException("QuoteStyle must be None, SingleQuoted or DoubleQuoted.", nameof(QuoteStyle));
    }

    private static void CheckRange(int? value, int min, int max, string name) {
        if (value is int set && (set < min || set > max))
            throw new ArgumentOutOfRangeException(name, set, name + " must be between " + min + " and " + max + ".");
    }

    /// <summary>The layout a reformat writes: <paramref name="inferred"/> with the set values applied.</summary>
    internal YamlWriterOptions ResolveLayout(YamlWriterOptions inferred) {
        YamlWriterOptions layout = inferred.Clone();
        if (MappingIndent is int mapping) layout.MappingIndent = mapping;
        if (SequenceIndent is int sequence) layout.SequenceIndent = sequence;
        if (SequenceDashOffset is int offset) layout.SequenceDashOffset = offset;
        if (NewLine is not null) layout.NewLine = NewLine;
        return layout;
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static YamlSaveOptions Snapshot(YamlSaveOptions? options) {
        YamlSaveOptions copy = options?.Clone() ?? new YamlSaveOptions();
        copy.Validate();
        return copy;
    }
}
