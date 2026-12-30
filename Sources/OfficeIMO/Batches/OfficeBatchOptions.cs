using System.Text.Json.Serialization;

namespace OfficeIMO;

/// <summary>Portable conversion selection, output policy and bounded execution settings for one batch.</summary>
[PowerForge.Fluent.Fluent]
public sealed partial record OfficeBatchOptions {
    /// <summary>Options that convert the given files. Set anything else with a <c>with</c> expression.</summary>
    /// <param name="sources">Local files to convert.</param>
    /// <param name="outputDirectory">Folder that receives the converted files.</param>
    /// <param name="target">Format to convert to, under its usual extension. Set <see cref="TargetExtension"/> for another one, such as <c>.docm</c>.</param>
    public static OfficeBatchOptions ForFiles(IEnumerable<string> sources, string outputDirectory, OfficeDocumentFormat target) {
        ArgumentNullException.ThrowIfNull(sources);
        return ForTarget(outputDirectory, target) with { InputPaths = sources.ToArray() };
    }

    /// <summary>Options that convert a directory and its subdirectories. Set anything else with a <c>with</c> expression.</summary>
    /// <param name="sourceDirectory">Directory to search for files to convert.</param>
    /// <param name="outputDirectory">Folder that receives the converted files under their relative paths.</param>
    /// <param name="target">Format to convert to, under its usual extension. Set <see cref="TargetExtension"/> for another one, such as <c>.docm</c>.</param>
    public static OfficeBatchOptions ForDirectory(string sourceDirectory, string outputDirectory, OfficeDocumentFormat target) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceDirectory);
        return ForTarget(outputDirectory, target) with { InputDirectory = sourceDirectory };
    }

    private static OfficeBatchOptions ForTarget(string outputDirectory, OfficeDocumentFormat target) {
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
        return new() { OutputDirectory = outputDirectory, TargetExtension = OfficeConverter.DefaultExtension(target) };
    }

    /// <summary>Optional display name retained in saved jobs.</summary>
    public string? Name { get; set; }
    /// <summary>Source directory discovered incrementally without following links.</summary>
    public string? InputDirectory { get; set; }
    /// <summary>Explicit local files, retaining paths relative to InputDirectory when supplied.</summary>
    public string[]? InputPaths { get; set; }
    /// <summary>Destination tree. Source and output trees must not overlap.</summary>
    public string OutputDirectory { get; set; } = string.Empty;
    /// <summary>Physical destination extension replacing the final source extension. Relative folders are retained when InputDirectory is supplied. Defaults to PDF.</summary>
    public string TargetExtension { get; set; } = ".pdf";
    /// <summary>Optional exact canonical route identifier.</summary>
    public string? ConversionRouteId { get; set; }
    /// <summary>Format-owned settings selected independently for each route.</summary>
    [JsonIgnore]
    public OfficeConversionOptions ConversionOptions { get; set; } = new();
    /// <summary>Cross-format output intent. Explicit adapter settings take precedence.</summary>
    public OfficeConversionProfile OutputProfile { get; set; } = OfficeConversionProfile.Faithful;
    /// <summary>What happens to a file that existed before the run. Durable checkpoint execution requires Fail. Two inputs with one output
    /// name, such as report.docx and report.xlsx, are a conflict under every policy: Rename numbers them, and the other policies refuse
    /// the run before anything is written.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Fail;
    /// <summary>Skip eligible inputs whose regular-file destination already exists, without claiming checkpoint reuse.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool SkipExistingOutputs { get; set; }
    /// <summary>Skip regular-file inputs whose regular-file output has a strictly newer UTC modification time.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool SkipUpToDate { get; set; }
    /// <summary>Whether directory discovery includes descendants.</summary>
    public bool Recursive { get; set; } = true;
    /// <summary>Optional source-extension filter, including leading dots.</summary>
    public string[]? Extensions { get; set; }
    /// <summary>Checkpoint manifest path. Private receipts and its lease live beside it in a .state directory.</summary>
    public string? ResumeFrom { get; set; }
    /// <summary>Maximum simultaneous files, from one through 32.</summary>
    public int MaxParallelism { get; set; } = 2;
    /// <summary>Maximum discovered files, including skipped inputs.</summary>
    public int MaxFiles { get; set; } = 1_000_000;
    /// <summary>Maximum source bytes per file.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum serialized output bytes per file.</summary>
    public long MaxOutputBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum XML characters per package part.</summary>
    public long MaxXmlCharactersInPart { get; set; } = 256L * 1024 * 1024;
    /// <summary>Retries recorded failures. Completed entries still require hash verification.</summary>
    public bool RetryFailed { get; set; }
    /// <summary>Admitted environment-variable reference for a source password. Its value is never saved.</summary>
    public string? SourcePasswordEnvironmentVariable { get; set; }
    /// <summary>Separate admitted environment-variable reference for PDF source passwords in mixed-format jobs.</summary>
    public string? PdfPasswordEnvironmentVariable { get; set; }
    /// <summary>Runtime resolver for explicitly admitted secret references.</summary>
    [JsonIgnore]
    public Func<string, string?>? ResolveEnvironmentVariable { get; set; }
    /// <summary>Optional new run report path. Checkpoint receipts remain the sole reuse authority.</summary>
    public string? ReportPath { get; set; }
    /// <summary>Whether an intentionally empty selection counts as a successful attempt.</summary>
    public bool AllowEmpty { get; set; }
    /// <summary>Host publication ownership policy, checked before staging and final publication.</summary>
    [JsonIgnore]
    public IOfficePublicationGuard? PublicationGuard { get; set; }
    /// <summary>Optional host retention policy for recorded reports.</summary>
    [JsonIgnore]
    public Func<bool>? RetainReport { get; set; }

    internal string? CheckpointDirectory => ResumeFrom == null ? null : ResumeFrom + ".state";
    /// <summary>
    /// The routes this host lets the batch use, by route identifier; null allows every executable route. Inputs whose only
    /// routes are refused are skipped. It is host policy, so saved jobs do not keep it.
    /// </summary>
    [JsonIgnore]
    public Func<string, bool>? RouteFilter { get; set; }
    internal string? JobPath { get; set; }
    internal string? JobSha256 { get; set; }
}
