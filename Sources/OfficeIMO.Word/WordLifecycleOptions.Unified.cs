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
    /// <summary>Maximum binary DOC stream size accepted by the native decoder.</summary>
    public long MaxLegacyInputBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Maximum aggregate decoded legacy image bytes.</summary>
    public int MaxDecodedImageBytes { get; set; } = 64 * 1024 * 1024;
    /// <summary>Maximum legacy text characters decoded from the piece table.</summary>
    public int MaxDecodedCharacters { get; set; } = 16 * 1024 * 1024;
    /// <summary>Maximum legacy paragraph-property traversal work, in bytes.</summary>
    public int MaxParagraphPropertyWorkBytes { get; set; } = 64 * 1024 * 1024;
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
