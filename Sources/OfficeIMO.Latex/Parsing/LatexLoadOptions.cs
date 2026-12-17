namespace OfficeIMO.Latex;

/// <summary>Named bounded LaTeX document profile.</summary>
public enum LatexDocumentProfile {
    /// <summary>OfficeIMO LaTeX2e interoperability profile.</summary>
    OfficeIMO = 0,
    /// <summary>Only lossless structure; no profile-specific semantic assumptions.</summary>
    PreserveOnly
}

/// <summary>Opt-in macro expansion behavior.</summary>
public enum LatexMacroExpansion {
    /// <summary>Never expand macros.</summary>
    None = 0,
    /// <summary>Expand only document-local, structurally safe simple definitions under hard limits.</summary>
    SafeSimpleDefinitions
}

/// <summary>Options for dependency-free LaTeX parsing.</summary>
[PowerForge.Fluent.Fluent]
public sealed class LatexLoadOptions {
    private HashSet<string> _verbatimEnvironmentNames = new HashSet<string>(StringComparer.Ordinal) {
        "verbatim", "verbatim*", "Verbatim", "lstlisting", "minted", "comment"
    };

    /// <summary>Creates bounded parsing options for the requested named profile.</summary>
    public static LatexLoadOptions CreateProfile(LatexDocumentProfile profile) =>
        profile switch {
            LatexDocumentProfile.OfficeIMO => new LatexLoadOptions(),
            LatexDocumentProfile.PreserveOnly => new LatexLoadOptions {
                Profile = LatexDocumentProfile.PreserveOnly
            },
            _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unknown LaTeX document profile.")
        };

    /// <summary>Semantic profile. Defaults to OfficeIMO.</summary>
    public LatexDocumentProfile Profile { get; set; } = LatexDocumentProfile.OfficeIMO;
    /// <summary>Maximum input characters.</summary>
    public int? MaxInputCharacters { get; set; } = 64 * 1024 * 1024;
    /// <summary>Maximum encoded bytes accepted by file and stream loading APIs. Defaults to 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = 64L * 1024 * 1024;
    /// <summary>Maximum tokens.</summary>
    public int MaxTokenCount { get; set; } = 2_000_000;
    /// <summary>Maximum nested groups and environments.</summary>
    public int MaxNestingDepth { get; set; } = 128;

    /// <summary>
    /// Environment names whose bodies are opaque. Commands, comments, groups, math, and table separators
    /// inside these environments are retained as source but never interpreted semantically.
    /// </summary>
    public ISet<string> VerbatimEnvironmentNames => _verbatimEnvironmentNames;

    /// <summary>Macro expansion mode. Parsing itself never expands macros.</summary>
    public LatexMacroExpansion MacroExpansion { get; set; } = LatexMacroExpansion.None;

    /// <summary>Maximum recursive safe macro expansion depth.</summary>
    public int MaxExpansionDepth { get; set; } = 16;

    /// <summary>Maximum characters produced by explicit safe macro expansion.</summary>
    public int MaxExpansionLength { get; set; } = 16 * 1024 * 1024;

    /// <summary>Maximum input characters accepted by one explicit safe macro expansion step.</summary>
    public int MaxExpansionInputLength { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum tokens consumed across one explicit safe macro expansion.</summary>
    public int MaxExpansionTokenCount { get; set; } = 2_000_000;

    /// <summary>Encoding used to decode streams and files. Null detects a Unicode byte-order mark and otherwise uses UTF-8.</summary>
    public Encoding? Encoding { get; set; }

    /// <summary>Receives the read report, with the parser and recovery diagnostics, once for each load or parse.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal LatexLoadOptions Clone() {
        var copy = (LatexLoadOptions)MemberwiseClone();
        // The opaque environment set is mutable and must belong to the snapshot.
        copy._verbatimEnvironmentNames = new HashSet<string>(_verbatimEnvironmentNames, StringComparer.Ordinal);
        return copy;
    }

    internal void ValidateNamedModes() {
        if (Profile != LatexDocumentProfile.OfficeIMO && Profile != LatexDocumentProfile.PreserveOnly) {
            throw new ArgumentOutOfRangeException(nameof(Profile), Profile, "Unknown LaTeX document profile.");
        }
        if (MacroExpansion != LatexMacroExpansion.None
            && MacroExpansion != LatexMacroExpansion.SafeSimpleDefinitions) {
            throw new ArgumentOutOfRangeException(nameof(MacroExpansion), MacroExpansion,
                "Unknown LaTeX macro expansion mode.");
        }
    }
}
