namespace OfficeIMO.Pdf;

/// <summary>Controls fail-closed creation of normalized PDF repair artifacts.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfRepairArtifactOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>Rejects a clean source that has no recovered structural defects.</summary>
    public bool RequireRecoveredDefects { get; set; } = true;

    /// <summary>Rejects sources containing ambiguous defects that were detected but not recovered.</summary>
    public bool RejectDetectedOnlyDefects { get; set; } = true;

    /// <summary>Optional maximum byte count for the rewritten artifact.</summary>
    public long? MaxOutputBytes { get; set; }
}

/// <summary>Normalized repaired PDF with before/after diagnostics and preservation evidence.</summary>
public sealed class PdfRepairArtifactResult {
    private readonly byte[] _pdf;
    private readonly PdfLoadOptions _readOptions;

    internal PdfRepairArtifactResult(
        byte[] pdf,
        long sourceSizeBytes,
        PdfRepairReport sourceRepairReport,
        PdfRepairReport strictOutputRepairReport,
        PdfRewritePreservationReport preservation,
        PdfLoadOptions readOptions) {
        _pdf = (byte[])pdf.Clone();
        SourceSizeBytes = sourceSizeBytes;
        SourceRepairReport = sourceRepairReport;
        StrictOutputRepairReport = strictOutputRepairReport;
        Preservation = preservation;
        _readOptions = readOptions;
    }

    /// <summary>Original source size in bytes.</summary>
    public long SourceSizeBytes { get; }
    /// <summary>Normalized artifact size in bytes.</summary>
    public long OutputSizeBytes => _pdf.LongLength;
    /// <summary>Every recovered and detected-only defect reported while opening the source.</summary>
    public PdfRepairReport SourceRepairReport { get; }
    /// <summary>Repair report from reopening the artifact under strict parsing. It must be empty.</summary>
    public PdfRepairReport StrictOutputRepairReport { get; }
    /// <summary>User-visible and structural preservation comparison.</summary>
    public PdfRewritePreservationReport Preservation { get; }
    /// <summary>True when strict reopening and preservation checks both succeeded.</summary>
    public bool IsVerified => !StrictOutputRepairReport.HasRepairs && Preservation.IsPreserved;
    /// <summary>Returns an independent copy of the normalized artifact.</summary>
    public byte[] ToBytes() => (byte[])_pdf.Clone();
    /// <summary>Opens the normalized artifact through the public document API.</summary>
    public PdfDocument ToDocument(PdfLoadOptions? readOptions = null) =>
        PdfDocument.LoadSnapshot(_pdf, readOptions ?? _readOptions, readOptions?.OnReport);
}

/// <summary>Creates bounded repair artifacts only for defects the parser recovered explicitly.</summary>
public static class PdfRepairArtifact {
    /// <summary>Normalizes recovered source defects, then proves strict reopen and structural preservation.</summary>
    /// <remarks>The document is read with the settings it was loaded with, in lenient parsing mode, and is not changed.</remarks>
    public static PdfRepairArtifactResult Create(
        PdfDocument document,
        PdfRepairArtifactOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(document, nameof(document));
        return Create(document.GetBytesForOperation(cancellationToken), options, document.ReadOptions, cancellationToken);
    }

    internal const string NothingToRepair = "The source PDF has no recovered structural defects to persist.";

    internal static PdfRepairArtifactResult Create(
        byte[] pdf,
        PdfRepairArtifactOptions? options,
        PdfLoadOptions? readOptions, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        Guard.NotNull(pdf, nameof(pdf));
        PdfRepairArtifactOptions effective = options ?? new PdfRepairArtifactOptions();
        cancellationToken = effective.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        if (effective.MaxOutputBytes <= 0L) throw new ArgumentOutOfRangeException(nameof(options), "Maximum repair-artifact bytes must be positive.");

        PdfLoadOptions lenientOptions = CreateReadOptions(readOptions, PdfParsingMode.Lenient);
        PdfReadDocument source = PdfReadDocument.Open(pdf, lenientOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfRepairReport sourceRepairs = source.RepairReport;
        if (effective.RequireRecoveredDefects && sourceRepairs.RepairCount == 0 && sourceRepairs.DetectionOnlyCount == 0) {
            throw new InvalidOperationException(NothingToRepair);
        }
        if (sourceRepairs.DetectionOnlyCount > 0 && (effective.RejectDetectedOnlyDefects || effective.RequireRecoveredDefects && sourceRepairs.RepairCount == 0)) {
            throw new InvalidOperationException("The source PDF contains detected-only structural defects and cannot be repaired automatically.");
        }

        // Optimize is the existing full-rewrite authorization for normalized object graphs. The
        // repair artifact does not apply optimizer transforms; it only serializes the recovered graph.
        _ = PdfMutationPlanner.RequireFullRewriteDocument(
            pdf,
            PdfMutationOperation.Optimize,
            source,
            lenientOptions,
            cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (source.Security.HasEncryption) throw new NotSupportedException("Repair artifacts do not silently remove or replace source encryption.");
        if (source.Security.HasSignatures || source.Security.HasDocMdpPermissions || source.Security.HasUsageRights) {
            throw new NotSupportedException("Repair artifacts cannot preserve signatures, certification permissions, or usage rights through a full rewrite.");
        }

        PdfFileVersion writtenVersion = default;
        // The repairs made while reading are in the parsed objects, not in the source bytes.
        byte[] output = PdfDocumentObjectGraphRewriter.Rewrite(
            pdf,
            source,
            lenientOptions,
            outputEncryption: null,
            mutateObjectGraph: null,
            maximumOutputBytes: effective.MaxOutputBytes,
            captureFileVersion: version => writtenVersion = version,
            cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions strictOptions = CreateReadOptions(
            PdfLoadOptions.ForGeneratedOutput(readOptions, pdf, output),
            PdfParsingMode.Strict);
        PdfReadDocument strictOutput = PdfReadDocument.Open(output, strictOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (strictOutput.RepairReport.HasRepairs) throw new InvalidOperationException("The repaired artifact still requires parser recovery.");

        PdfRewritePreservationReport preservation = PdfRewritePreservation.Assess(
            pdf,
            output,
            new PdfRewritePreservationOptions { WriterFileVersion = writtenVersion },
            originalReadOptions: lenientOptions,
            rewrittenReadOptions: strictOptions,
            cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        preservation.ThrowIfFailed();
        return new PdfRepairArtifactResult(
            output,
            pdf.LongLength,
            sourceRepairs,
            strictOutput.RepairReport,
            preservation,
            strictOptions);
    }

    private static PdfLoadOptions CreateReadOptions(PdfLoadOptions? readOptions, PdfParsingMode parsingMode) {
        PdfLoadOptions effective = PdfLoadOptions.Resolve(readOptions);
        return new PdfLoadOptions {
            ParsingMode = parsingMode,
            Limits = effective.Limits,
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText
        };
    }
}
