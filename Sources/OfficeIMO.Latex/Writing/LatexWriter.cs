namespace OfficeIMO.Latex;

/// <summary>LaTeX writer mode.</summary>
public enum LatexWriterMode {
    /// <summary>Retain original characters outside edited spans.</summary>
    Preserve = 0,
    /// <summary>Normalize line endings while retaining supported syntax.</summary>
    Canonical
}

/// <summary>Options controlling LaTeX writing and saving.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output.
/// The only loss a save can cause is a character that <see cref="Encoding"/> cannot represent: <see cref="OfficeLossPolicy.Fail"/> throws,
/// and <see cref="OfficeLossPolicy.Report"/> writes the encoding's replacement character.
/// LaTeX saves format no culture-dependent values and report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class LatexSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public LatexSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Writer mode. Defaults to source preservation.</summary>
    public LatexWriterMode Mode { get; set; } = LatexWriterMode.Preserve;

    /// <summary>Canonical output line break: <c>"\n"</c>, <c>"\r\n"</c> or <c>"\r"</c>. Null uses the source document's preferred line break.</summary>
    public string? NewLine { get; set; }

    /// <summary>The text encoding of saved bytes. Null writes UTF-8 without a byte-order mark.</summary>
    public Encoding? Encoding { get; set; }

    /// <summary>The encoding a save writes.</summary>
    internal Encoding EffectiveEncoding => Encoding ?? Utf8WithoutBom;

    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);

    /// <summary>Creates an independent copy.</summary>
    public LatexSaveOptions Clone() => (LatexSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new LatexSaveOptions {
            Mode = Mode,
            NewLine = NewLine,
            Encoding = Encoding is { IsReadOnly: false } ? (Encoding)Encoding.Clone() : Encoding
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("LaTeX");
        if (Progress != null) throw new ArgumentException("LaTeX saves report no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(LatexWriterMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        if (NewLine is not (null or "\n" or "\r\n" or "\r")) throw new ArgumentException("NewLine must be LF, CR, or CRLF.", nameof(NewLine));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static LatexSaveOptions Snapshot(LatexSaveOptions? options) {
        LatexSaveOptions copy = options?.Clone() ?? new LatexSaveOptions();
        copy.Validate();
        return copy;
    }
}

/// <summary>Applies non-overlapping semantic source edits without reformatting untouched syntax.</summary>
internal static class LatexWriter {
    /// <summary>Writes a document.</summary>
    internal static string Write(LatexDocument document, LatexSaveOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        options = LatexSaveOptions.Snapshot(options);
        string lineEnding = options.NewLine ?? document.Source.PreferredLineEnding;
        ValidateLineEnding(lineEnding);

        string output = document.Source.Text;
        ILatexSourceEdit[] edits = document.GetSourceEdits().Where(static edit => edit.IsModified)
            .GroupBy(static edit => new { Start = edit.EditSpan.Start.Offset, End = edit.EditSpan.End.Offset })
            .Select(static group => {
                ILatexSourceEdit first = group.First();
                if (group.Any(edit => !string.Equals(edit.Replacement, first.Replacement, StringComparison.Ordinal))) {
                    throw new InvalidOperationException("Modified LaTeX semantic regions have conflicting replacements for the same span.");
                }
                return first;
            })
            .OrderBy(static edit => edit.EditSpan.Start.Offset)
            .ToArray();
        ValidateNonOverlapping(edits);
        if (edits.Length > 0) {
            var builder = new StringBuilder(output.Length);
            int cursor = 0;
            for (int index = 0; index < edits.Length; index++) {
                ILatexSourceEdit edit = edits[index];
                builder.Append(output, cursor, edit.EditSpan.Start.Offset - cursor);
                builder.Append(edit.Replacement);
                cursor = edit.EditSpan.End.Offset;
            }
            builder.Append(output, cursor, output.Length - cursor);
            output = builder.ToString();
        }
        return options.Mode == LatexWriterMode.Canonical ? NormalizeLineEndings(output, lineEnding) : output;
    }

    private static void ValidateNonOverlapping(IReadOnlyList<ILatexSourceEdit> edits) {
        for (int index = 1; index < edits.Count; index++) {
            if (edits[index].EditSpan.Start.Offset < edits[index - 1].EditSpan.End.Offset) {
                throw new InvalidOperationException("Modified LaTeX semantic regions overlap. Edit either the container or its child, not both.");
            }
        }
    }

    private static string NormalizeLineEndings(string value, string lineEnding) {
        var output = new StringBuilder(value.Length);
        for (int index = 0; index < value.Length; index++) {
            if (value[index] == '\r') {
                if (index + 1 < value.Length && value[index + 1] == '\n') index++;
                output.Append(lineEnding);
            } else if (value[index] == '\n') output.Append(lineEnding);
            else output.Append(value[index]);
        }
        return output.ToString();
    }

    private static void ValidateLineEnding(string value) {
        if (value != "\n" && value != "\r" && value != "\r\n") throw new ArgumentException("NewLine must be LF, CR, or CRLF.");
    }
}
