using OfficeIMO.Reader;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Tool.Commands.Reader;

internal static class ReaderToolOutput {
    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    // Match WriteFileAsync without allocating another complete encoded document.
    internal static (long LengthBytes, string Sha256) FingerprintText(string content, CancellationToken token) {
        using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        Encoder encoder = Utf8WithoutBom.GetEncoder();
        ReadOnlySpan<char> remaining = content.AsSpan();
        Span<byte> buffer = stackalloc byte[4096];
        long length = 0;
        bool completed;
        do {
            token.ThrowIfCancellationRequested();
            encoder.Convert(remaining, buffer, flush: true, out int charsUsed, out int bytesUsed, out completed);
            hash.AppendData(buffer.Slice(0, bytesUsed));
            length = checked(length + bytesUsed);
            remaining = remaining.Slice(charsUsed);
        } while (!completed);
        return (length, System.Convert.ToHexString(hash.GetHashAndReset()).ToLowerInvariant());
    }

    internal static string FormatDocument(OfficeDocumentReadResult document, ReaderToolOutputFormat format) {
        if (format == ReaderToolOutputFormat.Json) {
            return OfficeDocumentReadResultJson.Serialize(document, indented: true);
        }

        if (!string.IsNullOrEmpty(document.Markdown)) {
            return document.Markdown!;
        }

        return string.Join(
            Environment.NewLine + Environment.NewLine,
            (document.Chunks ?? Array.Empty<ReaderChunk>())
                .Select(chunk => chunk.Markdown ?? chunk.Text)
                .Where(value => !string.IsNullOrWhiteSpace(value)));
    }

    internal static async Task WriteSingleAsync(
        string content,
        string? outputPath,
        TextWriter standardOutput,
        bool overwrite,
        CancellationToken cancellationToken) {
        if (string.IsNullOrWhiteSpace(outputPath) || outputPath == "-") {
            await standardOutput.WriteAsync(content.AsMemory(), cancellationToken).ConfigureAwait(false);
            if (!content.EndsWith("\n", StringComparison.Ordinal)) {
                await standardOutput.WriteLineAsync().ConfigureAwait(false);
            }
            return;
        }

        await WriteFileAsync(outputPath!, content, overwrite, cancellationToken).ConfigureAwait(false);
    }

    internal static async Task WriteSingleDocumentAsync(
        OfficeDocumentReadResult document,
        ReaderToolOutputFormat format,
        string? outputPath,
        TextWriter standardOutput,
        string? assetsPath,
        string? sourcePath,
        bool overwrite,
        CancellationToken cancellationToken) {
        if (!string.IsNullOrWhiteSpace(assetsPath)) {
            PrepareAssetsOutput(document, assetsPath!, overwrite, outputPath, sourcePath, cancellationToken);
        }

        await WriteSingleAsync(
            FormatDocument(document, format),
            outputPath,
            standardOutput,
            overwrite,
            cancellationToken).ConfigureAwait(false);

        if (!string.IsNullOrWhiteSpace(assetsPath)) {
            WriteAssets(document, assetsPath!, overwrite, cancellationToken, outputPath, sourcePath);
        }
    }

    internal static async Task WriteFolderAsync(
        string sourceRoot,
        string outputRoot,
        string? assetsRoot,
        IReadOnlyList<string> paths,
        IReadOnlyList<OfficeDocumentReadResult> documents,
        ReaderToolOutputFormat format,
        bool overwrite,
        CancellationToken cancellationToken) {
        if (File.Exists(outputRoot)) {
            throw new ReaderToolOutputException("Output path '" + outputRoot + "' is a file.");
        }

        try {
            Directory.CreateDirectory(outputRoot);
            if (!string.IsNullOrWhiteSpace(assetsRoot)) {
                Directory.CreateDirectory(assetsRoot!);
            }
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new ReaderToolOutputException("Could not create an output directory.", exception);
        }

        var primaryOutputPaths = new string[paths.Count];
        var assetDirectories = new string?[paths.Count];
        var outputPlan = new ReaderToolOutputPlan("Multiple outputs target conflicting file paths: ");
        for (int index = 0; index < paths.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            string relativePath = FolderRelativePath(sourceRoot, paths[index]);
            string outputPath = Path.Combine(outputRoot, OutputName(relativePath, format));
            ReaderToolPathSafety.EnsureOutsideInput(sourceRoot, outputPath);
            primaryOutputPaths[index] = outputPath;
            outputPlan.AddFile(outputPath);

            if (!string.IsNullOrWhiteSpace(assetsRoot) && documents[index].Assets.Count > 0) {
                string assetDirectory = Path.Combine(assetsRoot!, relativePath + ".assets");
                ReaderToolPathSafety.EnsureOutsideInput(sourceRoot, assetDirectory);
                assetDirectories[index] = assetDirectory;
                outputPlan.AddDirectory(assetDirectory);
                foreach (string assetPath in GetMaterializableAssetPaths(
                             documents[index],
                             assetDirectory,
                             cancellationToken)) {
                    outputPlan.AddFile(assetPath);
                }
            }
        }
        outputPlan.Validate(cancellationToken);

        for (int index = 0; index < paths.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            string outputPath = primaryOutputPaths[index];
            PreparePrimaryOutput(outputPath, overwrite);

            string? assetDirectory = assetDirectories[index];
            if (assetDirectory != null) {
                PrepareAssetsOutput(
                    documents[index],
                    assetDirectory,
                    overwrite,
                    outputPath,
                    paths[index],
                    cancellationToken);
            }
        }

        for (int index = 0; index < paths.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            string outputPath = primaryOutputPaths[index];

            await WriteFileAsync(
                    outputPath,
                    FormatDocument(documents[index], format),
                    overwrite,
                    cancellationToken)
                .ConfigureAwait(false);

            string? assetDirectory = assetDirectories[index];
            if (assetDirectory != null) {
                WriteAssets(
                    documents[index],
                    assetDirectory,
                    overwrite,
                    cancellationToken,
                    outputPath,
                    paths[index]);
            }
        }
    }

    internal static string FolderRelativePath(string sourceRoot, string sourcePath) {
        string relative = Path.GetRelativePath(sourceRoot, sourcePath);
        return relative == "." ? Path.GetFileName(Path.TrimEndingDirectorySeparator(sourcePath)) : relative;
    }

    internal static string OutputName(string relativePath, ReaderToolOutputFormat format) =>
        relativePath + (format == ReaderToolOutputFormat.Json ? ".reader.json" : ".md");

    internal static void PreparePrimaryOutput(string path, bool overwrite) {
        if (Directory.Exists(path)) {
            throw new ReaderToolOutputException(
                "Primary output path is a directory: " + Path.GetFullPath(path));
        }
        if (!overwrite && File.Exists(path)) {
            throw new ReaderToolOutputException(
                "Output already exists. Use --force to replace it: " + Path.GetFullPath(path));
        }
        ProbeWritableFilePath(path);
    }

    internal static void WriteAssets(
        OfficeDocumentReadResult document,
        string assetsPath,
        bool overwrite,
        CancellationToken cancellationToken,
        string? primaryOutputPath = null,
        string? sourcePath = null) {
        try {
            PrepareAssetsOutput(document, assetsPath, overwrite, primaryOutputPath, sourcePath, cancellationToken);

            IReadOnlyList<OfficeDocumentMaterializedAsset> materialized = document.WriteAssetsToDirectory(
                assetsPath,
                new OfficeDocumentAssetMaterializationOptions {
                    CreateDirectory = true,
                    FileConflict = overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
                    ValidatePayloadHash = true
                },
                cancellationToken);
            OfficeDocumentMaterializedAsset? unexpectedSkip = materialized.FirstOrDefault(result =>
                !result.Written &&
                result.Asset.PayloadBytes != null &&
                result.Asset.PayloadBytes.Length > 0 &&
                (string.IsNullOrWhiteSpace(result.Asset.PayloadHash) || result.Asset.PayloadHashMatches(out _)));
            if (unexpectedSkip != null) {
                throw new ReaderToolOutputException(
                    "Asset output could not be committed: " +
                    Path.GetFullPath(unexpectedSkip.Path ?? assetsPath));
            }
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new ReaderToolOutputException("Could not materialize document assets.", exception);
        }
    }

    internal static void PrepareAssetsOutput(
        OfficeDocumentReadResult document,
        string assetsPath,
        bool overwrite,
        string? primaryOutputPath = null,
        string? sourcePath = null,
        CancellationToken cancellationToken = default) {
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (File.Exists(assetsPath)) {
                throw new ReaderToolOutputException(
                    "Asset output path must be a directory: " + Path.GetFullPath(assetsPath));
            }
            if (!string.IsNullOrWhiteSpace(primaryOutputPath) &&
                primaryOutputPath != "-" &&
                IsSameOrChildPath(primaryOutputPath!, assetsPath)) {
                throw new ReaderToolOutputException(
                    "Asset directory cannot be the primary output path or one of its descendants.");
            }
            if (!string.IsNullOrWhiteSpace(sourcePath) &&
                IsSameOrChildPath(sourcePath!, assetsPath)) {
                throw new ReaderToolOutputException(
                    "Asset directory cannot be the input file path or one of its descendants.");
            }

            IReadOnlyList<string> outputPaths = GetMaterializableAssetPaths(document, assetsPath, cancellationToken);
            var outputPlan = new ReaderToolOutputPlan("Multiple assets target the same output file: ");
            foreach (string outputPath in outputPaths) outputPlan.AddFile(outputPath);
            outputPlan.Validate(cancellationToken);
            for (int index = 0; index < outputPaths.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                string outputPath = outputPaths[index];
                if (!string.IsNullOrWhiteSpace(primaryOutputPath) &&
                    primaryOutputPath != "-" &&
                    FilePathsConflict(primaryOutputPath!, outputPath)) {
                    throw new ReaderToolOutputException(
                        "Primary output and asset output paths conflict: " + Path.GetFullPath(outputPath));
                }
                if (!string.IsNullOrWhiteSpace(sourcePath) &&
                    FilePathsConflict(sourcePath!, outputPath)) {
                    throw new ReaderToolOutputException(
                        "Asset output conflicts with the input file: " + Path.GetFullPath(outputPath));
                }
                if (Directory.Exists(outputPath)) {
                    throw new ReaderToolOutputException(
                        "Asset output path is a directory: " + Path.GetFullPath(outputPath));
                }
                if (!overwrite && File.Exists(outputPath)) {
                    throw new ReaderToolOutputException(
                        "Asset output already exists. Use --force to replace it: " + Path.GetFullPath(outputPath));
                }
            }
            Directory.CreateDirectory(assetsPath);
            foreach (string outputPath in outputPaths) {
                cancellationToken.ThrowIfCancellationRequested();
                ProbeWritableFilePath(outputPath);
            }
        } catch (ReaderToolOutputException) {
            throw;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new ReaderToolOutputException("Could not prepare the asset output directory.", exception);
        }
    }

    private static IReadOnlyList<string> GetMaterializableAssetPaths(
        OfficeDocumentReadResult document,
        string assetsPath,
        CancellationToken cancellationToken) {
        var outputPaths = new List<string>();
        foreach (OfficeDocumentAsset asset in document.Assets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (asset.PayloadBytes == null || asset.PayloadBytes.Length == 0) {
                continue;
            }
            if (!string.IsNullOrWhiteSpace(asset.PayloadHash) && !asset.PayloadHashMatches(out _)) {
                continue;
            }

            string fileName = string.IsNullOrWhiteSpace(asset.FileName)
                ? OfficeDocumentAssetNaming.BuildFileName(asset.Id, asset.Extension)
                : Path.GetFileName(asset.FileName!);
            if (string.IsNullOrWhiteSpace(fileName)) {
                fileName = OfficeDocumentAssetNaming.BuildFileName(asset.Id, asset.Extension);
            }
            outputPaths.Add(Path.Combine(assetsPath, fileName));
        }
        return outputPaths;
    }

    private static bool FilePathsConflict(string firstPath, string secondPath) =>
        IsSameOrChildPath(firstPath, secondPath) || IsSameOrChildPath(secondPath, firstPath);

    private static void ProbeWritableFilePath(string path) {
        try {
            string fullPath = Path.GetFullPath(path);
            if (!File.Exists(fullPath) && !Directory.Exists(fullPath)) {
                var destination = new FileInfo(fullPath);
                if (destination.LinkTarget != null) {
                    throw new ReaderToolOutputException(
                        "Output path is a dangling symbolic link: " + fullPath);
                }
            }

            string? directory = Path.GetDirectoryName(fullPath);
            if (string.IsNullOrWhiteSpace(directory)) {
                throw new ReaderToolOutputException("Output path must include a directory: " + fullPath);
            }

            Directory.CreateDirectory(directory);
            string intendedName = Path.GetFileName(fullPath);
            ValidateDestinationFileName(intendedName, fullPath);
            string probePath = File.Exists(fullPath)
                ? Path.Combine(directory, ".officeimo-write-probe-" + Guid.NewGuid().ToString("N"))
                : fullPath;
            using (new FileStream(
                       probePath,
                       FileMode.CreateNew,
                       FileAccess.Write,
                       FileShare.Delete,
                       bufferSize: 1,
                       FileOptions.DeleteOnClose)) {
            }
        } catch (ReaderToolOutputException) {
            throw;
        } catch (Exception exception) when (
            exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
            throw new ReaderToolOutputException("Could not prepare output path '" + path + "'.", exception);
        }
    }

    private static void ValidateDestinationFileName(string fileName, string fullPath) {
        if (!OperatingSystem.IsWindows()) return;

        string windowsName = fileName.TrimEnd(' ', '.');
        string stem = windowsName.Split('.')[0];
        bool reserved =
            stem.Equals("CON", StringComparison.OrdinalIgnoreCase) ||
            stem.Equals("PRN", StringComparison.OrdinalIgnoreCase) ||
            stem.Equals("AUX", StringComparison.OrdinalIgnoreCase) ||
            stem.Equals("NUL", StringComparison.OrdinalIgnoreCase) ||
            (stem.Length == 4 &&
             (stem.StartsWith("COM", StringComparison.OrdinalIgnoreCase) ||
              stem.StartsWith("LPT", StringComparison.OrdinalIgnoreCase)) &&
             stem[3] is >= '1' and <= '9');
        if (windowsName.Length != fileName.Length || reserved) {
            throw new ReaderToolOutputException(
                "Output filename is not portable on Windows: " + fullPath);
        }
    }

    private static bool IsSameOrChildPath(string parentPath, string candidatePath) {
        string resolvedParent = OfficeImoToolPathSafety.ResolveExistingLinks(parentPath);
        string resolvedCandidate = OfficeImoToolPathSafety.ResolveExistingLinks(candidatePath);
        return OfficeImoToolPathSafety.IsSameOrChildPath(resolvedParent, resolvedCandidate);
    }

    internal static async Task WriteFileAsync(
        string path,
        string content,
        bool overwrite,
        CancellationToken cancellationToken,
        Func<CancellationToken, ValueTask>? beforePublication = null) {
        string? temporaryPath = null;
        try {
            string fullPath = Path.GetFullPath(path);
            cancellationToken.ThrowIfCancellationRequested();
            if (beforePublication != null) await beforePublication(cancellationToken).ConfigureAwait(false);
            string? directory = Path.GetDirectoryName(fullPath);
            if (!string.IsNullOrEmpty(directory)) {
                Directory.CreateDirectory(directory);
            }
            string outputDirectory = string.IsNullOrEmpty(directory) ? Directory.GetCurrentDirectory() : directory!;
            temporaryPath = Path.Combine(
                outputDirectory,
                "." + Path.GetFileName(fullPath) + "." + Guid.NewGuid().ToString("N") + ".tmp");
            await File.WriteAllTextAsync(temporaryPath, content, Utf8WithoutBom, cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            if (beforePublication != null) await beforePublication(cancellationToken).ConfigureAwait(false);
            File.Move(temporaryPath, fullPath, overwrite);
            temporaryPath = null;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new ReaderToolOutputException("Could not write output file '" + path + "'.", exception);
        } finally {
            if (temporaryPath != null) {
                try {
                    File.Delete(temporaryPath);
                } catch (IOException) {
                } catch (UnauthorizedAccessException) {
                }
            }
        }
    }
}

internal sealed class ReaderToolOutputException : Exception {
    internal ReaderToolOutputException(string message) : base(message) { }
    internal ReaderToolOutputException(string message, Exception innerException) : base(message, innerException) { }
}
