namespace OfficeIMO.Yaml;

/// <summary>
/// Layout settings for <see cref="YamlWriter"/>. Indentation follows the three numbers ruamel.yaml made familiar:
/// <see cref="MappingIndent"/>, <see cref="SequenceIndent"/> and <see cref="SequenceDashOffset"/>.
/// </summary>
/// <remarks>
/// <para>The defaults write <c>key:\n- item</c>, the compact form most real files use (mapping 2, sequence 2, offset 0).
/// Kubernetes manifests and Helm charts usually indent sequences under their key (mapping 2, sequence 4, offset 2), which
/// writes <c>key:\n  - item</c>.</para>
/// <para>Output is deterministic: the same calls with the same options always produce the same text. The writer never
/// folds long lines and always ends the stream with a line break.</para>
/// <para>The writer drops nothing, so <see cref="OfficeOutputOptions.LossPolicy"/> has nothing to block.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits what a writer over a stream encodes. The writer has no path, formats
/// no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.FileConflict"/> stays
/// <see cref="OfficeFileConflictPolicy.Replace"/> and <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> stay null.</para>
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class YamlWriterOptions : OfficeOutputOptions {
    /// <summary>Gets the shared default options. The instance must not be modified.</summary>
    internal static YamlWriterOptions Default { get; } = new YamlWriterOptions();

    /// <summary>Gets or sets how far the keys of a nested mapping are indented from their parent key. Defaults to 2; 1 to 9.</summary>
    public int MappingIndent { get; set; } = 2;

    /// <summary>
    /// Gets or sets how far the content of a sequence item under a mapping key is indented from that key. Defaults to 2;
    /// 2 to 10, and at least <see cref="SequenceDashOffset"/> + 2 so the dash and a space fit before the content.
    /// </summary>
    public int SequenceIndent { get; set; } = 2;

    /// <summary>
    /// Gets or sets how far the dash of a sequence item under a mapping key is indented from that key. Defaults to 0,
    /// which writes <c>key:\n- item</c>; 2 with a sequence indent of 4 writes <c>key:\n  - item</c>. 0 to 8.
    /// </summary>
    public int SequenceDashOffset { get; set; }

    /// <summary>Gets or sets the line break, <c>"\n"</c> (the default) or <c>"\r\n"</c>.</summary>
    public string NewLine { get; set; } = "\n";

    /// <summary>The spaces between a dash and its item's content, at least one.</summary>
    internal int ItemPadding => Math.Max(1, SequenceIndent - SequenceDashOffset - 1);

    /// <summary>Creates an independent copy.</summary>
    public YamlWriterOptions Clone() => (YamlWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new YamlWriterOptions {
            MappingIndent = MappingIndent,
            SequenceIndent = SequenceIndent,
            SequenceDashOffset = SequenceDashOffset,
            NewLine = NewLine
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        CheckRange(MappingIndent, 1, 9, nameof(MappingIndent));
        CheckRange(SequenceIndent, 2, 10, nameof(SequenceIndent));
        CheckRange(SequenceDashOffset, 0, 8, nameof(SequenceDashOffset));
        if (SequenceIndent < SequenceDashOffset + 2) {
            throw new ArgumentException("SequenceIndent (" + SequenceIndent + ") must be at least SequenceDashOffset (" + SequenceDashOffset + ") + 2.", nameof(SequenceIndent));
        }
        if (NewLine is not ("\n" or "\r\n")) throw new ArgumentException("The line break must be \"\\n\" or \"\\r\\n\".", nameof(NewLine));
        if (FileConflict != OfficeFileConflictPolicy.Replace) throw new ArgumentException("The YAML writer has no path, so FileConflict must stay Replace.", nameof(FileConflict));
        if (Progress != null) throw new ArgumentException("The YAML writer reports no progress, so Progress must stay null.", nameof(Progress));
        RejectCulture("YAML");
    }

    private static void CheckRange(int value, int min, int max, string name) {
        if (value < min || value > max) throw new ArgumentOutOfRangeException(name, value, name + " must be between " + min + " and " + max + ".");
    }
}
