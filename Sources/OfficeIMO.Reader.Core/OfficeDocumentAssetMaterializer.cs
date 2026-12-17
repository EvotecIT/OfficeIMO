namespace OfficeIMO.Reader;

/// <summary>
/// Options controlling how read-result assets are materialized outside the read result envelope.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDocumentAssetMaterializationOptions {
    /// <summary>
    /// Creates the destination directory when it does not exist. Defaults to true.
    /// </summary>
    public bool CreateDirectory { get; set; } = true;

    /// <summary>
    /// What happens when a file with the same deterministic filename exists. <see cref="OfficeFileConflictPolicy.Replace"/>,
    /// the default, replaces it; <see cref="OfficeFileConflictPolicy.Fail"/> leaves it and records the item as skipped.
    /// <see cref="OfficeFileConflictPolicy.Rename"/> is not supported, because the filenames are deterministic.
    /// </summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Replace;

    /// <summary>
    /// When true, validates an asset payload against <see cref="OfficeDocumentAsset.PayloadHash"/> when the hash is present.
    /// </summary>
    public bool ValidatePayloadHash { get; set; }

    /// <summary>
    /// Optional asset predicate used to materialize only selected assets.
    /// </summary>
    public Func<OfficeDocumentAsset, bool>? Predicate { get; set; }
}

/// <summary>
/// Result for a single asset materialization attempt.
/// </summary>
public sealed class OfficeDocumentMaterializedAsset {
    /// <summary>
    /// Asset from the source read result.
    /// </summary>
    public OfficeDocumentAsset Asset { get; set; } = new OfficeDocumentAsset();

    /// <summary>
    /// Deterministic filename used for this materialization attempt.
    /// </summary>
    public string? FileName { get; set; }

    /// <summary>
    /// Full output path when assets are written to a directory.
    /// </summary>
    public string? Path { get; set; }

    /// <summary>
    /// True when the asset payload was written or streamed.
    /// </summary>
    public bool Written { get; set; }

    /// <summary>
    /// Explanation when the asset was skipped.
    /// </summary>
    public string? SkippedReason { get; set; }
}

/// <summary>
/// Helpers for writing or streaming materializable assets from a shared read result.
/// </summary>
public static class OfficeDocumentAssetMaterializer {
    /// <summary>
    /// Writes materializable asset payloads to <paramref name="directoryPath"/> using each asset's deterministic filename.
    /// </summary>
    /// <param name="result">Read result that owns the assets.</param>
    /// <param name="directoryPath">Destination directory.</param>
    /// <param name="options">Materialization options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static IReadOnlyList<OfficeDocumentMaterializedAsset> WriteAssetsToDirectory(
        this OfficeDocumentReadResult result,
        string directoryPath,
        OfficeDocumentAssetMaterializationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(result);
        ArgumentException.ThrowIfNullOrWhiteSpace(directoryPath);

        OfficeDocumentAssetMaterializationOptions effectiveOptions = options ?? new OfficeDocumentAssetMaterializationOptions();

        RequireSupportedConflict(effectiveOptions.FileConflict);
        List<OfficeDocumentAsset> selectedAssets = ReaderMaterializationPreflight.ToList(
            SelectAssets(result, effectiveOptions),
            cancellationToken);
        if (effectiveOptions.CreateDirectory) {
            Directory.CreateDirectory(directoryPath);
        } else if (!Directory.Exists(directoryPath)) {
            throw new DirectoryNotFoundException("Directory '" + directoryPath + "' does not exist.");
        }
        EnsureUniqueMaterializableFileNames(
            selectedAssets,
            effectiveOptions,
            ReaderFileSystemSemantics.GetFileNameComparer(directoryPath),
            cancellationToken);

        var results = new List<OfficeDocumentMaterializedAsset>();
        foreach (OfficeDocumentAsset asset in selectedAssets) {
            cancellationToken.ThrowIfCancellationRequested();
            string fileName = ResolveFileName(asset);
            string outputPath = System.IO.Path.Combine(directoryPath, fileName);
            byte[]? payload = asset.PayloadBytes;

            if (payload == null || payload.Length == 0) {
                results.Add(Skipped(asset, fileName, outputPath, "Asset has no in-memory payload."));
                continue;
            }

            if (HasPayloadHashMismatch(asset, effectiveOptions)) {
                results.Add(Skipped(asset, fileName, outputPath, "Asset payload hash does not match PayloadHash."));
                continue;
            }

            if (effectiveOptions.FileConflict != OfficeFileConflictPolicy.Replace && File.Exists(outputPath)) {
                results.Add(Skipped(asset, fileName, outputPath, "Destination file already exists."));
                continue;
            }

            if (!ReaderFileCommit.WriteAllBytes(outputPath, payload, effectiveOptions.FileConflict == OfficeFileConflictPolicy.Replace)) {
                results.Add(Skipped(asset, fileName, outputPath, "Destination file exists or is being committed."));
                continue;
            }
            results.Add(new OfficeDocumentMaterializedAsset {
                Asset = asset,
                FileName = fileName,
                Path = outputPath,
                Written = true
            });
        }

        return results;
    }

    /// <summary>
    /// Streams materializable asset payloads to a caller-owned callback without writing files.
    /// </summary>
    /// <param name="result">Read result that owns the assets.</param>
    /// <param name="writeAsset">Callback that receives each asset and a readable payload stream.</param>
    /// <param name="options">Materialization options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static IReadOnlyList<OfficeDocumentMaterializedAsset> StreamAssets(
        this OfficeDocumentReadResult result,
        Action<OfficeDocumentAsset, Stream> writeAsset,
        OfficeDocumentAssetMaterializationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(result);
        ArgumentNullException.ThrowIfNull(writeAsset);

        OfficeDocumentAssetMaterializationOptions effectiveOptions = options ?? new OfficeDocumentAssetMaterializationOptions();

        RequireSupportedConflict(effectiveOptions.FileConflict);
        var results = new List<OfficeDocumentMaterializedAsset>();
        foreach (OfficeDocumentAsset asset in SelectAssets(result, effectiveOptions)) {
            cancellationToken.ThrowIfCancellationRequested();
            string fileName = ResolveFileName(asset);
            byte[]? payload = asset.PayloadBytes;

            if (payload == null || payload.Length == 0) {
                results.Add(Skipped(asset, fileName, null, "Asset has no in-memory payload."));
                continue;
            }

            if (HasPayloadHashMismatch(asset, effectiveOptions)) {
                results.Add(Skipped(asset, fileName, null, "Asset payload hash does not match PayloadHash."));
                continue;
            }

            using var stream = new MemoryStream(payload, writable: false);
            writeAsset(asset, stream);
            results.Add(new OfficeDocumentMaterializedAsset {
                Asset = asset,
                FileName = fileName,
                Written = true
            });
        }

        return results;
    }

    private static IEnumerable<OfficeDocumentAsset> SelectAssets(OfficeDocumentReadResult result, OfficeDocumentAssetMaterializationOptions options) {
        IReadOnlyList<OfficeDocumentAsset> assets = result.Assets ?? Array.Empty<OfficeDocumentAsset>();
        return options.Predicate == null ? assets : assets.Where(options.Predicate);
    }

    /// <summary>
    /// Returns the file name the materializer writes <paramref name="asset"/> as: its <see cref="OfficeDocumentAsset.FileName"/>
    /// without any directory part, or a deterministic name built from its id and extension.
    /// </summary>
    public static string GetFileName(OfficeDocumentAsset asset) {
        ArgumentNullException.ThrowIfNull(asset);
        return ResolveFileName(asset);
    }

    private static string ResolveFileName(OfficeDocumentAsset asset) {
        string fileName = string.IsNullOrWhiteSpace(asset.FileName)
            ? OfficeDocumentAssetNaming.BuildFileName(asset.Id, asset.Extension)
            : asset.FileName!;
        fileName = System.IO.Path.GetFileName(fileName);
        return string.IsNullOrWhiteSpace(fileName) ? OfficeDocumentAssetNaming.BuildFileName(asset.Id, asset.Extension) : fileName;
    }

    private static bool HasPayloadHashMismatch(OfficeDocumentAsset asset, OfficeDocumentAssetMaterializationOptions options) {
        if (!options.ValidatePayloadHash || string.IsNullOrWhiteSpace(asset.PayloadHash)) {
            return false;
        }

        return !asset.PayloadHashMatches(out _);
    }

    private static void EnsureUniqueMaterializableFileNames(
        IEnumerable<OfficeDocumentAsset> assets,
        OfficeDocumentAssetMaterializationOptions options,
        IEqualityComparer<string> fileNameComparer,
        CancellationToken cancellationToken) {
        var fileNames = new HashSet<string>(fileNameComparer);
        foreach (OfficeDocumentAsset asset in assets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (asset.PayloadBytes == null || asset.PayloadBytes.Length == 0 || HasPayloadHashMismatch(asset, options)) {
                continue;
            }
            string fileName = ResolveFileName(asset);
            if (!fileNames.Add(fileName)) {
                throw new InvalidOperationException(
                    "Multiple materializable assets target the same filename: " + fileName);
            }
        }
    }

    private static OfficeDocumentMaterializedAsset Skipped(OfficeDocumentAsset asset, string fileName, string? path, string reason) {
        return new OfficeDocumentMaterializedAsset {
            Asset = asset,
            FileName = fileName,
            Path = path,
            Written = false,
            SkippedReason = reason
        };
    }

    private static void RequireSupportedConflict(OfficeFileConflictPolicy conflict) {
        if (conflict != OfficeFileConflictPolicy.Replace && conflict != OfficeFileConflictPolicy.Fail)
            throw new ArgumentOutOfRangeException(nameof(conflict), conflict, "Materialized files have deterministic names, so FileConflict must be Replace or Fail.");
    }
}
