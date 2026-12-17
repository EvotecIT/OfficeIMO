namespace OfficeIMO.AsciiDoc;

/// <summary>Named bounded AsciiDoc document profile.</summary>
public enum AsciiDocDocumentProfile {
    /// <summary>OfficeIMO AsciiDoc interoperability profile with typed common constructs.</summary>
    OfficeIMO = 0,
    /// <summary>Lossless source preservation without enabling preprocessing or custom extensions.</summary>
    PreserveOnly
}

/// <summary>Options controlling lossless AsciiDoc parsing.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocLoadOptions {
    /// <summary>Creates parsing options for the requested named profile.</summary>
    public static AsciiDocLoadOptions CreateProfile(AsciiDocDocumentProfile profile) =>
        profile switch {
            AsciiDocDocumentProfile.OfficeIMO => CreateOfficeIMOProfile(),
            AsciiDocDocumentProfile.PreserveOnly => CreatePreserveOnlyProfile(),
            _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unknown AsciiDoc document profile.")
        };

    /// <summary>Creates the OfficeIMO interoperability profile.</summary>
    public static AsciiDocLoadOptions CreateOfficeIMOProfile() => new AsciiDocLoadOptions();

    /// <summary>Creates the source-preserving profile.</summary>
    public static AsciiDocLoadOptions CreatePreserveOnlyProfile() => new AsciiDocLoadOptions {
        Profile = AsciiDocDocumentProfile.PreserveOnly
    };

    /// <summary>Selected bounded document profile. Defaults to OfficeIMO.</summary>
    public AsciiDocDocumentProfile Profile { get; set; } = AsciiDocDocumentProfile.OfficeIMO;

    /// <summary>
    /// Maximum accepted UTF-16 source length. Defaults to 64 MiB of characters. Set to null to disable the limit.
    /// </summary>
    public int? MaxInputCharacters { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum encoded bytes accepted by file and stream loading APIs. Defaults to 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = 64L * 1024 * 1024;

    /// <summary>
    /// Maximum number of top-level source blocks. Defaults to 1,000,000. Set to null to disable the limit.
    /// </summary>
    public int? MaxBlockCount { get; set; } = 1_000_000;

    /// <summary>Maximum nested inline formatting depth. Defaults to 64.</summary>
    public int MaxInlineNestingDepth { get; set; } = 64;

    /// <summary>Maximum inline nodes created for one document. Defaults to 1,000,000.</summary>
    public int MaxInlineNodeCount { get; set; } = 1_000_000;
    /// <summary>Maximum table cells scanned in one document, across all tables. Defaults to 1,000,000.</summary>
    public int MaxTableCellCount { get; set; } = 1_000_000;
    /// <summary>Maximum declared or inferred columns in one table. Defaults to 10,000.</summary>
    public int MaxTableColumnCount { get; set; } = 10_000;
    /// <summary>Maximum row or column span in one cell. Defaults to 10,000.</summary>
    public int MaxTableSpan { get; set; } = 10_000;

    /// <summary>Encoding used to decode streams and files. Null detects a Unicode byte-order mark and otherwise uses UTF-8.</summary>
    public Encoding? Encoding { get; set; }

    /// <summary>Receives the read report, with the parser and recovery diagnostics, once for each load or parse.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal AsciiDocLoadOptions Copy() => (AsciiDocLoadOptions)MemberwiseClone();
}
