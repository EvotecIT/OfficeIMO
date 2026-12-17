using System.Text;

namespace OfficeIMO.AsciiDoc;

/// <summary>AsciiDoc writer behavior.</summary>
public enum AsciiDocWriterMode {
    /// <summary>Reuse exact original source for unchanged subtrees.</summary>
    Preserve = 0,
    /// <summary>Emit stable OfficeIMO formatting for recognized nodes.</summary>
    Canonical = 1
}
/// <summary>Options controlling AsciiDoc writing and saving.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output.
/// The only loss a save can cause is a character that <see cref="Encoding"/> cannot represent: <see cref="OfficeLossPolicy.Fail"/> throws,
/// and <see cref="OfficeLossPolicy.Report"/> writes the encoding's replacement character.
/// AsciiDoc saves format no culture-dependent values and report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public AsciiDocSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Writer mode. Defaults to source preservation.</summary>
    public AsciiDocWriterMode Mode { get; set; } = AsciiDocWriterMode.Preserve;

    /// <summary>Canonical output line break: <c>"\n"</c>, <c>"\r\n"</c> or <c>"\r"</c>. Null uses the source document's preferred line break.</summary>
    public string? NewLine { get; set; }

    /// <summary>The text encoding of saved bytes. Null writes UTF-8 without a byte-order mark.</summary>
    public Encoding? Encoding { get; set; }

    /// <summary>The encoding a save writes.</summary>
    internal Encoding EffectiveEncoding => Encoding ?? Utf8WithoutBom;

    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);

    /// <summary>Creates an independent copy.</summary>
    public AsciiDocSaveOptions Clone() => (AsciiDocSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AsciiDocSaveOptions {
            Mode = Mode,
            NewLine = NewLine,
            Encoding = Encoding is { IsReadOnly: false } ? (Encoding)Encoding.Clone() : Encoding
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("AsciiDoc");
        if (Progress != null) throw new ArgumentException("AsciiDoc saves report no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(AsciiDocWriterMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        if (NewLine is not (null or "\n" or "\r\n" or "\r")) throw new ArgumentException("NewLine must be LF, CR, or CRLF.", nameof(NewLine));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static AsciiDocSaveOptions Snapshot(AsciiDocSaveOptions? options) {
        AsciiDocSaveOptions copy = options?.Clone() ?? new AsciiDocSaveOptions();
        copy.Validate();
        return copy;
    }
}
