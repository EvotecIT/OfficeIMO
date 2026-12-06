using System.Security.Cryptography;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.Reader.FormatInternals;
using OfficeIMO.Reader.Internal.IO;

namespace OfficeIMO.Reader.PowerPoint;

internal static class PowerPointReaderAdapter {
    internal const long DefaultModernMaxInputBytes = 512L * 1024L * 1024L;

    internal static ReaderPowerPointOptions Clone(ReaderPowerPointOptions? source) => new ReaderPowerPointOptions {
        IncludeNotes = source?.IncludeNotes ?? true,
        IncludeTables = source?.IncludeTables ?? true,
        IncludeHiddenShapes = source?.IncludeHiddenShapes ?? true,
        IncludeHiddenSlides = source?.IncludeHiddenSlides ?? true
    };

    internal static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions readerOptions, ReaderPowerPointOptions options, CancellationToken cancellationToken) {
        bool isOpenXml = PowerPointFormatCatalog.TryGetByExtension(path, out var format) && format!.Generation == OfficeFormatGeneration.Modern;
        bool streamText = PowerPointStreamingTextReader.Applies(readerOptions) && !IsLegacySourceName(path);
        if (isOpenXml || streamText) {
            using FileStream? file = OfficeStableFileRead.TryOpen(path);
            if (file != null) return ReadDocument(file, path, readerOptions, options, cancellationToken);
            if (streamText) return ReadSharedSnapshot(path, readerOptions, options, cancellationToken);
        }
        return ReadModel(path, readerOptions, options, cancellationToken);
    }

    // The presentation model loads the Open XML SDK. The methods that use it stay apart from the ones above, so a
    // streamed read finishes without the JIT loading the SDK for their locals.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static OfficeDocumentReadResult ReadSharedSnapshot(string path, ReaderOptions readerOptions, ReaderPowerPointOptions options,
        CancellationToken cancellationToken) {
        using var shared = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        PowerPointLoadOptions loadOptions = CreateLoadOptions(readerOptions, path);
        long? inputLimit = OpenXmlReaderAdmission.Load(readerOptions, () =>
            PowerPointDocumentInput.ResolveSeekableInputLimit(shared, loadOptions, cancellationToken, path));
        using Stream snapshot = ReaderInputLimits.EnsureSeekableReadStream(shared,
            inputLimit, cancellationToken, out _);
        return ReadDocument(snapshot, path, readerOptions, options, cancellationToken);
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static OfficeDocumentReadResult ReadModel(string path, ReaderOptions readerOptions, ReaderPowerPointOptions options,
        CancellationToken cancellationToken) {
        using PowerPointDocument presentation = Load(path, readerOptions, cancellationToken);
        return Project(presentation, path, readerOptions, options, cancellationToken);
    }

    internal static OfficeDocumentReadResult ReadDocument(Stream stream, string? sourceName, ReaderOptions readerOptions, ReaderPowerPointOptions options, CancellationToken cancellationToken) {
        string name = string.IsNullOrWhiteSpace(sourceName) ? "presentation.pptx" : sourceName!;
        if (PowerPointStreamingTextReader.Applies(readerOptions) && !IsLegacySourceName(sourceName)
            && PowerPointStreamingTextReader.TryRead(stream, name, readerOptions, options, cancellationToken) is { } streamed) return streamed;
        return ReadModel(stream, sourceName, name, readerOptions, options, cancellationToken);
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static OfficeDocumentReadResult ReadModel(Stream stream, string? sourceName, string name, ReaderOptions readerOptions,
        ReaderPowerPointOptions options, CancellationToken cancellationToken) {
        using PowerPointDocument presentation = Load(stream, sourceName, readerOptions, cancellationToken);
        return Project(presentation, name, readerOptions, options, cancellationToken);
    }

    internal static bool ProbeEncryptedOpenXml(Stream stream, string? sourceName, ReaderOptions options, CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(options.OpenPassword) || !stream.CanSeek) return false;
        long position = stream.Position;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            using PowerPointDocument presentation = Load(stream, sourceName, options, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return string.Equals(presentation.PresentationPartRef.Name, "/ppt/presentation.xml",
                StringComparison.OrdinalIgnoreCase);
        } catch (OperationCanceledException) {
            throw;
        } catch (ReaderResourceLimitException) {
            throw;
        } catch (OfficePackageSecurityException) {
            throw;
        } catch {
            return false;
        } finally {
            stream.Position = position;
        }
    }

    internal static string? ClassifyReadError(Exception exception) =>
        OpenXmlReaderAdmission.ClassifyMalformedPackage(exception);

    internal static PowerPointDocument Load(string path, ReaderOptions options, CancellationToken cancellationToken) {
        var loadOptions = CreateLoadOptions(options, path);
        loadOptions.Password = null;
        try {
            return OpenXmlReaderAdmission.Load(options, () => PowerPointDocument.Load(path, loadOptions, cancellationToken));
        } catch (Exception error) when (OpenXmlReaderAdmission.CanRetryEncrypted(error, options)) {
            loadOptions.Password = options.OpenPassword;
            return OpenXmlReaderAdmission.Load(options, () => PowerPointDocument.Load(path, loadOptions, cancellationToken));
        }
    }

    internal static PowerPointDocument Load(Stream stream, string? sourceName, ReaderOptions options, CancellationToken cancellationToken) {
        if (stream.CanSeek) stream.Position = 0;
        var loadOptions = CreateLoadOptions(options, sourceName);
        loadOptions.Password = null;
        try {
            return OpenXmlReaderAdmission.Load(options, () => PowerPointDocument.Load(stream, loadOptions, cancellationToken));
        } catch (Exception error) when (stream.CanSeek && OpenXmlReaderAdmission.CanRetryEncrypted(error, options)) {
            stream.Position = 0;
            loadOptions.Password = options.OpenPassword;
            return OpenXmlReaderAdmission.Load(options, () => PowerPointDocument.Load(stream, loadOptions, cancellationToken));
        }
    }

    internal static PowerPointLoadOptions CreateLoadOptions(ReaderOptions options, string? sourceName) {
        long defaultMaxInputBytes = IsLegacySourceName(sourceName)
            ? LegacyPptImportOptions.DefaultMaxInputBytes
            : DefaultModernMaxInputBytes;
        long maxInputBytes = options.MaxInputBytes ?? defaultMaxInputBytes;
        long legacyMaxInputBytes = options.MaxInputBytes ?? LegacyPptImportOptions.DefaultMaxInputBytes;
        return new PowerPointLoadOptions {
            AccessMode = DocumentAccessMode.ReadOnly,
            AllowLegacyProjection = options.Projection == ReaderProjection.Full,
            CaptureSourcePackageSecurity = options.Inspection?.IncludePackageContent == true,
            OpenSettings = options.OpenXmlMaxCharactersInPart.HasValue
                ? new OfficeOpenXmlLoadSettings { MaxCharactersInPart = options.OpenXmlMaxCharactersInPart.Value }
                : null,
            PackageSecurity = OpenXmlReaderAdmission.Policy(options, maxInputBytes, requirePolicy: true),
            MaxInputBytes = maxInputBytes,
            MaxLegacyInputBytes = legacyMaxInputBytes > int.MaxValue ? int.MaxValue : checked((int)legacyMaxInputBytes),
            Password = options.OpenPassword,
            ReportUnsupportedContent = true
        };
    }

    private static bool IsLegacySourceName(string? sourceName) {
        string extension = Path.GetExtension(sourceName ?? string.Empty);
        return PowerPointFormatCatalog.All.Any(format =>
            format.Generation == OfficeFormatGeneration.Legacy &&
            string.Equals(format.Extension, extension, StringComparison.OrdinalIgnoreCase));
    }

internal static OfficeDocumentReadResult Project(PowerPointDocument presentation, string sourceName, ReaderOptions readerOptions, ReaderPowerPointOptions options, CancellationToken cancellationToken) {
        IReadOnlyList<string>? legacyWarnings = BuildLegacyWarnings(presentation);
        IReadOnlyList<OfficeDocumentAsset> assets = readerOptions.Projection == ReaderProjection.TextAndMetadata ? Array.Empty<OfficeDocumentAsset>() : PowerPointReaderImageAssets.Collect(
            presentation, sourceName, readerOptions, options, cancellationToken);
        var chunks = presentation.ExtractMarkdownChunks(
                new PowerPointExtractionExtensions.PowerPointExtractOptions {
                    IncludeNotes = options.IncludeNotes,
                    IncludeTables = options.IncludeTables,
                    IncludeHiddenShapes = options.IncludeHiddenShapes,
                    IncludeHiddenSlides = options.IncludeHiddenSlides,
                    IncludeMarkdown = readerOptions.Projection == ReaderProjection.Full
                },
                new PowerPointExtractChunkingOptions { MaxChars = readerOptions.MaxChars },
                sourceName,
                cancellationToken)
            .Select((chunk, index) => ToReaderChunk(chunk, index, sourceName, index == 0 ? legacyWarnings : null))
            .ToArray();

        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.PowerPoint,
            source: null,
            capabilities: new[] { OfficeDocumentReaderBuilderPowerPointExtensions.HandlerId },
            assets: assets);
        result = PowerPointRichMapping.Apply(presentation, readerOptions, options, result, cancellationToken);
        return PowerPointInspectionProjection.Apply(presentation, readerOptions, result, cancellationToken);
    }

    internal static ReaderChunk ToReaderChunk(PowerPointExtractChunk chunk, int index, string sourceName,
        IReadOnlyList<string>? additionalWarnings) => new ReaderChunk {
        Id = chunk.Id,
        Kind = ReaderInputKind.PowerPoint,
        Location = new ReaderLocation {
            Path = sourceName,
            Slide = chunk.Location.Slide,
            BlockIndex = index,
            SourceBlockIndex = chunk.Location.BlockIndex,
            SourceBlockKind = "slide"
        },
        Text = chunk.Text,
        Markdown = chunk.Markdown,
        Warnings = Combine(chunk.Warnings, additionalWarnings)
    };

    private static IReadOnlyList<string>? Combine(IReadOnlyList<string>? first, IReadOnlyList<string>? second) {
        if (first == null || first.Count == 0) return second;
        if (second == null || second.Count == 0) return first;
        return first.Concat(second).ToArray();
    }

    private static IReadOnlyList<string>? BuildLegacyWarnings(PowerPointDocument presentation) {
        if (presentation.SourceFormat is not PowerPointFileFormat.Ppt and not PowerPointFileFormat.Pot and not PowerPointFileFormat.Pps) return null;
        string[] warnings = presentation.LegacyPptImportDiagnostics
            .Select(static diagnostic => "Legacy PPT import diagnostic: " + diagnostic)
            .Take(16)
            .ToArray();
        return warnings.Length == 0 ? null : warnings;
    }
}
