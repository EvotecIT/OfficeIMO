#pragma warning disable RS0026 // The required path or stream arguments keep the conversion overloads unambiguous.
using OfficeIMO.Internal;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO;

/// <summary>Converts local files and captured streams through the owning OfficeIMO adapters.</summary>
public static partial class OfficeConverter {
    private static readonly ConcurrentDictionary<string, IOfficeConversionRoute> Registrations = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Registers an opt-in implementation of an existing catalog route. Built-in routes cannot be replaced.</summary>
    public static void Register(IOfficeConversionRoute route) {
        ArgumentNullException.ThrowIfNull(route);
        if (!OfficeConversionCapabilityCatalog.All.Any(capability => string.Equals(capability.Id, route.Id, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("Choose a route from the canonical conversion capability catalog.", nameof(route));
        if (BuiltinRouteIds.Contains(route.Id) || !Registrations.TryAdd(route.Id, route))
            throw new ArgumentException("The conversion route already has an implementation.", nameof(route));
        Interlocked.Increment(ref _registrationVersion);
    }

    // Every conversion selects its route from this list, so it is built once per set of registrations.
    // A list built while a registration lands keeps the older version and is rebuilt on the next read.
    private static int _registrationVersion;
    private static ExecutableRouteList? _executableRoutes;

    private sealed class ExecutableRouteList {
        internal ExecutableRouteList(int version, IReadOnlyList<OfficeConversionCapability> routes) {
            Version = version;
            Routes = routes;
        }

        internal int Version { get; }
        internal IReadOnlyList<OfficeConversionCapability> Routes { get; }
    }

    /// <summary>Executable routes from the canonical capability catalog, including explicitly registered adapters.</summary>
    public static IReadOnlyList<OfficeConversionCapability> Routes {
        get {
            int version = Volatile.Read(ref _registrationVersion);
            ExecutableRouteList? cached = Volatile.Read(ref _executableRoutes);
            if (cached != null && cached.Version == version) return cached.Routes;
            var routes = Array.AsReadOnly(OfficeConversionCapabilityCatalog.All
                .Where(capability => BuiltinRouteIds.Contains(capability.Id) || Registrations.ContainsKey(capability.Id)).ToArray());
            Volatile.Write(ref _executableRoutes, new ExecutableRouteList(version, routes));
            return routes;
        }
    }

    internal static bool HasSourceExtension(OfficeConversionCapability route, string extension) {
        IReadOnlyList<string> extensions = route.SourceExtensions;
        for (int i = 0; i < extensions.Count; i++) {
            if (string.Equals(extensions[i], extension, StringComparison.OrdinalIgnoreCase)) return true;
        }

        return false;
    }

    /// <summary>Converts a file and atomically publishes its completed output.</summary>
    public static OfficeConversionReport Convert(string source, string destination, OfficeConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ConvertAsync(source, destination, options, cancellationToken).GetAwaiter().GetResult();

    /// <summary>Converts a file, verifies its captured source and atomically publishes completed output.</summary>
    public static Task<OfficeConversionReport> ConvertAsync(string source, string destination,
        OfficeConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        ConvertFileAsync(source, destination, options, null, cancellationToken);

    private static void SetTarget(OfficeConversionOptions settings, string outputPath) {
        settings.TargetName = Path.GetFileName(outputPath);
        settings.TargetPath = outputPath;
    }

    // The converter publishes the main output and its sidecars together, so its own conflict policy applies to both.
    internal static T WithTargetConflict<T>(T options, OfficeConversionOptions settings) where T : OfficeOutputOptions {
        options.FileConflict = settings.FileConflict;
        return options;
    }

    internal static async Task<OfficeConversionReport> ConvertFileAsync(string source, string destination,
        OfficeConversionOptions? options, OfficeConversionExecutionInput? sourceOverride, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(destination);
        using var assets = new OfficeConversionAssets(cancellationToken);
        var timer = Stopwatch.StartNew();
        OfficeConversionOptions settings = (options ?? new()).Snapshot();
        string inputPath = Path.GetFullPath(source), outputPath = Path.GetFullPath(destination);
        if (Directory.Exists(inputPath)) inputPath = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(inputPath);
        else if (sourceOverride == null && !File.Exists(inputPath)) throw new FileNotFoundException("The input file was not found: " + inputPath, inputPath);
        if (OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(inputPath, outputPath))
            throw new ArgumentException("The source and destination must be different files.", nameof(destination));
        settings.ResourceDirectory = Path.GetDirectoryName(inputPath);
        settings.ResourceSourcePath = inputPath;
        settings.SourceName = ConversionSourceName(inputPath, settings);
        SetTarget(settings, outputPath);
        if (sourceOverride == null && Directory.Exists(inputPath)) sourceOverride = CaptureDirectoryInput(inputPath, settings);
        if (sourceOverride?.SourcePublicationGuard is { } sourceGuard)
            settings.PublicationGuard = OfficePublicationGuards.Combine(settings.PublicationGuard, sourceGuard);
        using Stream input = sourceOverride == null
            ? OfficeConversionInputReader.OpenLocalRead(inputPath)
            : await sourceOverride.OpenRead(cancellationToken).ConfigureAwait(false);
        bool diskBacked = UsesDiskStaging(settings);
        using Stream captured = await CaptureAsync(input, settings.MaxInputBytes, diskBacked, cancellationToken).ConfigureAwait(false);
        byte[] sourceHash = captured is OfficeBoundedMemoryStream buffered
            ? OfficeRuntimeCompatibility.HashSha256(buffered.GetBuffer(), 0, checked((int)buffered.Length))
            : await ComputeSourceHashAsync(captured, settings.MaxInputBytes, cancellationToken).ConfigureAwait(false);
        captured.Position = 0;
        settings.PublicationGuard = OfficePublicationGuards.Combine(settings.PublicationGuard,
            new CapturedSourceGuard(inputPath, sourceHash, settings.MaxInputBytes, sourceOverride));
        if (sourceOverride?.ExpectedSha256 is { } expected && !string.Equals(expected, OfficeRuntimeCompatibility.ToHexString(sourceHash), StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The captured source changed before conversion.");
        using var output = CreateConversionOutput(settings, diskBacked);
        OfficeConversionReport report = await ConvertCapturedAsync(captured, output, settings, cancellationToken).ConfigureAwait(false);
        if (settings.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        cancellationToken.ThrowIfCancellationRequested();
        try {
            byte[] currentHash;
            if (sourceOverride == null) {
                using Stream reopened = OfficeConversionInputReader.OpenLocalRead(inputPath);
                currentHash = await ComputeSourceHashAsync(reopened, settings.MaxInputBytes, cancellationToken).ConfigureAwait(false);
            } else {
                using Stream reopened = await sourceOverride.OpenRead(cancellationToken).ConfigureAwait(false);
                currentHash = await ComputeSourceHashAsync(reopened, settings.MaxInputBytes, cancellationToken).ConfigureAwait(false);
            }
            if (!OfficeRuntimeCompatibility.FixedTimeEquals(sourceHash, currentHash))
                throw new IOException("The source changed during conversion; no output was published.");
            await CheckStagingAsync(settings.PublicationGuard, Path.GetDirectoryName(outputPath)!, cancellationToken).ConfigureAwait(false);
            await CheckAssetsAsync(assets, settings, output.Length, inputPath, outputPath, cancellationToken).ConfigureAwait(false);
            await assets.PublishAsync((asset, token) => PublishAssetAsync(asset, settings, token)).ConfigureAwait(false);
            outputPath = await PublishConvertedOutputAsync(output, outputPath, settings, cancellationToken).ConfigureAwait(false);
            assets.Accept();
        } catch (Exception error) when (error is not OperationCanceledException and not OutOfMemoryException and not StackOverflowException) {
            throw OfficeConversionFailures.Output(report, error);
        }
        return new OfficeConversionReport(inputPath, report.Target, outputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Converts captured input to a caller-owned stream. Streams remain open; loss rejection precedes destination writes.</summary>
    public static OfficeConversionReport Convert(Stream source, OfficeDocumentFormat sourceFormat, Stream destination,
        OfficeDocumentFormat target, OfficeConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        ConvertStreamAsync(source, sourceFormat, destination, target, options, null, cancellationToken, asynchronous: false).GetAwaiter().GetResult();

    /// <summary>Converts streams with bounded capture and output. A seekable source is read from its beginning and restored.</summary>
    public static async Task<OfficeConversionReport> ConvertAsync(Stream source, OfficeDocumentFormat sourceFormat,
        Stream destination, OfficeDocumentFormat target, OfficeConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        await ConvertStreamAsync(source, sourceFormat, destination, target, options, null, cancellationToken).ConfigureAwait(false);

    private static async Task<OfficeConversionReport> ConvertStreamAsync(Stream source, OfficeDocumentFormat sourceFormat,
        Stream destination, OfficeDocumentFormat target, OfficeConversionOptions? options, string? outputPath, CancellationToken cancellationToken, bool asynchronous = true) {
        ArgumentNullException.ThrowIfNull(source); ArgumentNullException.ThrowIfNull(destination);
        if (!source.CanRead || !destination.CanWrite) throw new ArgumentException("Readable input and writable output streams are required.");
        if (ReferenceEquals(source, destination)) throw new ArgumentException("Input and output streams must be different.");
        if (source is FileStream inputFile && destination is FileStream outputFile && IsSameFile(inputFile, outputFile))
            throw new ArgumentException("The source and destination must be different files.", nameof(destination));
        using var assets = new OfficeConversionAssets(cancellationToken);
        var timer = Stopwatch.StartNew();
        OfficeConversionOptions settings = (options ?? new()).Snapshot();
        SetStreamConversionSourceName(settings, sourceFormat);
        settings.TargetName ??= "output" + (target == OfficeDocumentFormat.Epub &&
            settings.EpubProfile == Epub.EpubReaderProfile.Kobo ? Epub.EpubSaveOptions.KoboExtension : DefaultExtension(target));
        if (FormatForExtension(Path.GetExtension(settings.SourceName)) != sourceFormat || FormatForExtension(Path.GetExtension(settings.TargetName)) != target)
            throw new ArgumentException("Stream filenames must agree with the supplied source and target formats.");
        bool diskBacked = UsesDiskStaging(settings);
        long? position = source.CanSeek ? source.Position : null;
        try {
            if (source.CanSeek) source.Position = 0;
            using Stream input = await CaptureAsync(source, settings.MaxInputBytes, diskBacked, cancellationToken, asynchronous).ConfigureAwait(false);
            using var output = CreateConversionOutput(settings, diskBacked);
            OfficeConversionReport report = await ConvertCapturedAsync(input, output, settings, cancellationToken).ConfigureAwait(false);
            if (settings.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            cancellationToken.ThrowIfCancellationRequested();
            await OfficeConversionFailures.RunAsync(report, async () => {
                await CheckAssetsAsync(assets, settings, output.Length, settings.ResourceSourcePath, outputPath, cancellationToken,
                    source as FileStream, destination as FileStream).ConfigureAwait(false);
                await assets.PublishAsync((asset, token) => PublishAssetAsync(asset, settings, token)).ConfigureAwait(false);
                output.Position = 0;
                if (asynchronous) await OfficeStreamWriter.WriteAllAsync(destination, output, cancellationToken).ConfigureAwait(false);
                else OfficeStreamWriter.WriteAll(destination, output, cancellationToken);
                assets.Accept();
            }).ConfigureAwait(false);
            return new OfficeConversionReport(report.Source, report.Target, itemsWritten: report.ItemsWritten, elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
        } finally { if (position.HasValue) source.Position = position.Value; }
    }

    /// <summary>Executes the conversion in private bounded storage and returns its findings without creating the destination.</summary>
    public static OfficeConversionReport Analyze(string source, string destination, OfficeConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        AnalyzeAsync(source, destination, options, cancellationToken).GetAwaiter().GetResult();

    /// <summary>Assesses the actual decoding and serialization path without publishing an artifact.</summary>
    public static async Task<OfficeConversionReport> AnalyzeAsync(string source, string destination, OfficeConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        OfficeConversionOptions settings = (options ?? new()).Snapshot();
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(destination);
        string inputPath = Path.GetFullPath(source);
        settings.SourceName = ConversionSourceName(inputPath, settings);
        SetTarget(settings, Path.GetFullPath(destination));
        settings.ResourceDirectory = Path.GetDirectoryName(inputPath);
        settings.ResourceSourcePath = inputPath;
        settings.LossPolicy = OfficeLossPolicy.Report;
        using var input = OfficeConversionInputReader.OpenLocalRead(inputPath);
        using var assets = new OfficeConversionAssets(cancellationToken);
        bool diskBacked = UsesDiskStaging(settings);
        using Stream captured = await CaptureAsync(input, settings.MaxInputBytes, diskBacked, cancellationToken).ConfigureAwait(false);
        using var output = CreateConversionOutput(settings, diskBacked);
        OfficeConversionReport report;
        if (IsNativePair(settings)) {
            ValidateEpubReaderOutput(settings);
            _ = SelectRoute(settings);
            if (settings.OutputProfile != OfficeConversionProfile.Faithful) throw new ArgumentException("Native Office conversion supports the Faithful output profile.");
            report = await ConvertNativeAsync(captured, output, settings, cancellationToken, analyzeOnly: true).ConfigureAwait(false);
        } else {
            report = await ConvertCapturedAsync(captured, output, settings, cancellationToken).ConfigureAwait(false);
        }
        return new OfficeConversionReport(inputPath, report.Target, itemsWritten: report.ItemsWritten,
            elapsed: report.Elapsed, diagnostics: report.Diagnostics);
    }

    private static async Task<byte[]> ComputeSourceHashAsync(Stream source, long limit, CancellationToken token) {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[81920];
        long total = 0;
        int read;
        while ((read = await source.ReadAsync(buffer, 0, buffer.Length, token).ConfigureAwait(false)) != 0) {
            total = checked(total + read);
            if (total > limit) throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxInputBytes", limit, message: "The verification source exceeds its input limit.");
            hash.AppendData(buffer, 0, read);
        }
        return hash.GetHashAndReset();
    }

    private static async Task<Stream> CaptureAsync(Stream source, long limit, bool diskBacked, CancellationToken token, bool asynchronous = true) {
        Stream captured = diskBacked ? new OfficeBoundedTemporaryStream(limit, isInput: true) : new InputBuffer(limit);
        try {
            if (asynchronous) {
                await source.CopyToAsync(captured, 81920, token).ConfigureAwait(false);
            } else {
                var buffer = new byte[81920];
                while (true) {
                    token.ThrowIfCancellationRequested();
                    int read = source.Read(buffer, 0, buffer.Length);
                    if (read == 0) break;
                    captured.Write(buffer, 0, read);
                }
            }
            captured.Position = 0;
            return captured;
        }
        catch { captured.Dispose(); throw; }
    }

    private sealed class InputBuffer(long maximumBytes) : OfficeBoundedMemoryStream(maximumBytes) {
        protected override Exception CreateLimitException(long limit) =>
            new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxInputBytes", limit, message: $"The input exceeds the configured input limit of {limit} bytes.");
    }

    // Native readers accept a concrete MemoryStream for asynchronous in-place loads. Lend the capture's
    // existing bytes, keeping the bounded writer and its ownership inside the converter.
    private static MemoryStream? BorrowCapturedPackage(Stream input, OfficeDocumentAccessMode accessMode) =>
        accessMode == OfficeDocumentAccessMode.ReadOnly && input is InputBuffer buffer && buffer.TryGetBuffer(out var bytes)
            ? new MemoryStream(bytes.Array!, bytes.Offset, bytes.Count, writable: false) : null;

    private static Task CheckStagingAsync(IOfficePublicationGuard? guard, string directory, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        return guard is IOfficeStagingGuard staging ? staging.EnsureStagingDirectoryAllowedAsync(directory, token) : Task.CompletedTask;
    }

    /// <summary>The document format a file extension names, such as <see cref="OfficeDocumentFormat.Word"/> for <c>.docx</c>.</summary>
    /// <param name="extension">An extension with or without the dot, or a file path.</param>
    /// <returns>The format, or <see cref="OfficeDocumentFormat.Unknown"/> when the extension names none.</returns>
    public static OfficeDocumentFormat GetFormat(string extension) {
        ArgumentException.ThrowIfNullOrWhiteSpace(extension);
        string value = Path.GetExtension(extension);
        if (string.IsNullOrEmpty(value)) value = extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;
        return FormatForExtension(value);
    }

    /// <summary>The extension a conversion writes for a target format, such as <c>.docx</c> for <see cref="OfficeDocumentFormat.Word"/>.</summary>
    /// <exception cref="NotSupportedException">The format has no single output extension.</exception>
    public static string GetExtension(OfficeDocumentFormat format) => DefaultExtension(format);

    internal static string DefaultExtension(OfficeDocumentFormat format) => format switch {
        OfficeDocumentFormat.Word => ".docx", OfficeDocumentFormat.Excel => ".xlsx", OfficeDocumentFormat.PowerPoint => ".pptx",
        OfficeDocumentFormat.Pdf => ".pdf", OfficeDocumentFormat.Markdown => ".md", OfficeDocumentFormat.Html => ".html",
        OfficeDocumentFormat.Rtf => ".rtf", OfficeDocumentFormat.Xps => ".xps", OfficeDocumentFormat.Publisher => ".pub",
        OfficeDocumentFormat.Text => ".txt", OfficeDocumentFormat.Email => ".eml", OfficeDocumentFormat.Epub => ".epub",
        OfficeDocumentFormat.Csv => ".csv", OfficeDocumentFormat.Json => ".json", OfficeDocumentFormat.Xml => ".xml", OfficeDocumentFormat.Toml => ".toml",
        OfficeDocumentFormat.AsciiDoc => ".adoc", OfficeDocumentFormat.Latex => ".tex", OfficeDocumentFormat.OneNote => ".one",
        OfficeDocumentFormat.Visio => ".vsdx", OfficeDocumentFormat.Notebook => ".ipynb",
        _ => throw new NotSupportedException("The format requires an explicit physical filename and registered route.")
    };

    internal static OfficeDocumentFormat FormatForExtension(string? extension) => extension?.ToLowerInvariant() switch {
        ".doc" or ".docx" or ".dot" or ".dotx" or ".docm" or ".dotm" => OfficeDocumentFormat.Word,
        ".xls" or ".xla" or ".xlm" or ".xlw" or ".xlsx" or ".xlsb" or ".xlsm" or ".xlt" or ".xltx" or ".xltm" or ".xlam" => OfficeDocumentFormat.Excel,
        ".ppt" or ".ppa" or ".ppam" or ".pptx" or ".pot" or ".potx" or ".pps" or ".ppsx" or ".pptm" or ".potm" or ".ppsm" => OfficeDocumentFormat.PowerPoint,
        ".pdf" => OfficeDocumentFormat.Pdf, ".md" or ".markdown" => OfficeDocumentFormat.Markdown,
        ".html" or ".htm" => OfficeDocumentFormat.Html, ".txt" => OfficeDocumentFormat.Text,
        ".eml" or ".msg" or ".oft" or ".tnef" or ".dat" => OfficeDocumentFormat.Email,
        ".rtf" => OfficeDocumentFormat.Rtf, ".xps" or ".oxps" => OfficeDocumentFormat.Xps,
        ".pub" => OfficeDocumentFormat.Publisher, ".odg" or ".fodg" or ".odt" or ".ods" or ".odp" or ".fodt" or ".fods" or ".fodp" => OfficeDocumentFormat.OpenDocument,
        ".pages" or ".numbers" or ".key" => OfficeDocumentFormat.IWork,
        ".csv" or ".tsv" => OfficeDocumentFormat.Csv, ".json" or ".jsonc" or ".json5" or ".jsonl" or ".ndjson" => OfficeDocumentFormat.Json, ".xml" => OfficeDocumentFormat.Xml,
        ".yaml" or ".yml" => OfficeDocumentFormat.Yaml, ".toml" => OfficeDocumentFormat.Toml,
        ".epub" => OfficeDocumentFormat.Epub, ".vsdx" or ".vdx" or ".vtx" => OfficeDocumentFormat.Visio,
        ".adoc" or ".asciidoc" => OfficeDocumentFormat.AsciiDoc, ".tex" or ".latex" => OfficeDocumentFormat.Latex,
        ".one" or ".onepkg" or ".onetoc2" => OfficeDocumentFormat.OneNote,
        ".ipynb" or ".qmd" or ".rmd" or ".deepnote" or ".zpln" => OfficeDocumentFormat.Notebook,
        _ => OfficeDocumentFormat.Unknown
    };
}
