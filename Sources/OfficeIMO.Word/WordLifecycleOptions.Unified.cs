using OfficeIMO.Word.LegacyDoc;

namespace OfficeIMO.Word;

[PowerForge.Fluent.Fluent]
public sealed partial class WordCreateOptions {
    /// <summary>Theme for a new document. Null retains native blank-document defaults or an existing template.</summary>
    public OfficeTheme? Theme { get; set; }

    /// <summary>Optional Word template copied into the new document.</summary>
    public string? Template { get; set; }
}

[PowerForge.Fluent.Fluent]
public sealed partial class WordLoadOptions {

    /// <summary>
    /// What happens when the editable model cannot carry all of the source. <see cref="OfficeLossPolicy.Report"/>, the default,
    /// loads the document and lists the loss in the report; <see cref="OfficeLossPolicy.Fail"/> refuses it.
    /// </summary>
    public OfficeLossPolicy LossPolicy { get; set; }
    /// <summary>Password for an encrypted Office source.</summary>
    public string? Password { get; set; }
    /// <summary>Maximum binary DOC, Word 2003 XML and Flat OPC source bytes. Default: 512 MiB.</summary>
    public long MaxLegacyInputBytes { get; set; } = LegacyDocImportOptions.DefaultMaxInputBytes;
    /// <summary>Maximum aggregate decoded legacy image bytes. Default: 512 MiB.</summary>
    public int MaxDecodedImageBytes { get; set; } = LegacyDocImportOptions.DefaultMaxInputBytes;
    /// <summary>Maximum legacy text characters decoded from the piece table. Default: 128 Mi.</summary>
    public int MaxDecodedCharacters { get; set; } = LegacyDocImportOptions.DefaultMaxDecodedCharacters;
    /// <summary>Maximum legacy paragraph-property traversal work, in bytes. Each paragraph takes at least 512. Default: 1 GiB.</summary>
    public int MaxParagraphPropertyWorkBytes { get; set; } = LegacyDocImportOptions.DefaultMaxParagraphPropertyWorkBytes;
    /// <summary>Maximum legacy Data records followed by one paragraph-property chain.</summary>
    public int MaxDataPropertyChainLength { get; set; } = 256;
    /// <summary>Reports recognized unsupported content during legacy projection.</summary>
    public bool ReportUnsupportedContent { get; set; } = true;

    internal LegacyDocImportOptions CreateLegacyDocOptions() => new LegacyDocImportOptions {
        MaxInputBytes = (int)Math.Min(Math.Min(MaxInputBytes, MaxLegacyInputBytes), int.MaxValue),
        InputLimitName = MaxLegacyInputBytes < MaxInputBytes ? nameof(MaxLegacyInputBytes) : nameof(MaxInputBytes),
        MaxDecodedImageBytes = MaxDecodedImageBytes,
        MaxDecodedCharacters = MaxDecodedCharacters,
        MaxParagraphPropertyWorkBytes = MaxParagraphPropertyWorkBytes,
        MaxDataPropertyChainLength = MaxDataPropertyChainLength,
        ReportUnsupportedContent = ReportUnsupportedContent
    };
}
