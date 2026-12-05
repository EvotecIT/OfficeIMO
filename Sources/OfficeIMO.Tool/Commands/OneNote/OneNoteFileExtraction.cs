using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.OneNote;

namespace OfficeIMO.Tool.Commands.OneNote;

/// <summary>Loads a OneNote section, notebook or package and writes its embedded files; shared by the CLI and the MCP tool.</summary>
internal static class OneNoteFileExtraction {
    internal const string Schema = "officeimo.onenote.extract-files.v1";

    internal static readonly string[] InputFormats = ["one", "onetoc2", "onepkg"];

    internal static bool IsSupported(string path) {
        string extension = Path.GetExtension(path).TrimStart('.');
        return InputFormats.Contains(extension, StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>Parses kind names: <c>attachments</c>, <c>images</c>, <c>media</c> or <c>all</c>.</summary>
    internal static OneNoteFileExtractionOptions CreateOptions(IEnumerable<string>? include, long? maxFileBytes) {
        var options = new OneNoteFileExtractionOptions();
        string[] kinds = include?.Select(static value => value.Trim()).Where(static value => value.Length > 0).ToArray() ?? [];
        if (kinds.Length > 0) {
            options.IncludeAttachments = false;
            foreach (string kind in kinds) {
                switch (kind.ToLowerInvariant()) {
                    case "attachments":
                        options.IncludeAttachments = true;
                        break;
                    case "images":
                        options.IncludeImages = true;
                        break;
                    case "media":
                        options.IncludeMedia = true;
                        break;
                    case "all":
                        options.IncludeAttachments = options.IncludeImages = options.IncludeMedia = true;
                        break;
                    default:
                        throw new ArgumentException("Unknown file kind '" + kind + "'; use attachments, images, media or all.");
                }
            }
        }
        if (maxFileBytes is long limit) {
            if (limit < 1) throw new ArgumentException("The maximum file size must be greater than zero.");
            options.MaxFileBytes = limit;
        }
        return options;
    }

    /// <summary>Reads <paramref name="input"/> and writes the selected payloads to <paramref name="outputDirectory"/>.</summary>
    /// <param name="input">The section, notebook or package.</param>
    /// <param name="outputDirectory">The folder that receives the files.</param>
    /// <param name="options">Which payloads to write.</param>
    /// <param name="attachmentPathFilter">
    /// Approves each attachment file read from a onefiles folder before it is opened; refused files are reported as skipped.
    /// </param>
    /// <param name="cancellationToken">Stops the extraction.</param>
    /// <exception cref="OneNoteExtractionOutputException">The output folder could not be created or written.</exception>
    internal static OneNoteFileExtractionResultDto Extract(string input, string outputDirectory, OneNoteFileExtractionOptions options,
        Func<string, bool>? attachmentPathFilter, CancellationToken cancellationToken) {
        if (File.Exists(outputDirectory)) {
            throw new OneNoteExtractionOutputException("The output must be a folder, not an existing file: " + outputDirectory);
        }
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<OneNoteExtractedFile> files;
        bool complete = true;
        string extension = Path.GetExtension(input);
        // Attachments up to the extraction limit must load; attachment files are read on demand, so no total cap applies.
        var loadOptions = new OneNoteLoadOptions {
            ExternalFilePathFilter = attachmentPathFilter,
            MaxAssetBytes = Math.Max(OneNoteLoadOptions.DefaultMaxAssetBytes, options.MaxFileBytes),
            MaxTotalAssetBytes = long.MaxValue
        };
        if (extension.Equals(".one", StringComparison.OrdinalIgnoreCase)) {
            using OneNoteSection section = OneNoteSection.Load(input, loadOptions);
            cancellationToken.ThrowIfCancellationRequested();
            files = Write(outputDirectory, () => OneNoteFileExtractor.Extract(section, outputDirectory, options, cancellationToken));
        } else {
            OneNoteNotebook notebook = extension.Equals(".onepkg", StringComparison.OrdinalIgnoreCase)
                ? OneNotePackageReader.Read(input, new OneNoteNotebookReaderOptions { OneNoteOptions = loadOptions })
                : OneNoteNotebookReader.Read(input, new OneNoteNotebookReaderOptions { OneNoteOptions = loadOptions });
            complete = notebook.IsContentComplete;
            cancellationToken.ThrowIfCancellationRequested();
            files = Write(outputDirectory, () => OneNoteFileExtractor.Extract(notebook, outputDirectory, options, cancellationToken));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return CreateResult(input, Path.GetFullPath(outputDirectory), complete, files);
    }

    private static IReadOnlyList<OneNoteExtractedFile> Write(string outputDirectory, Func<IReadOnlyList<OneNoteExtractedFile>> extract) {
        try {
            // The folder exists afterwards even when nothing is written.
            Directory.CreateDirectory(outputDirectory);
            return extract();
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new OneNoteExtractionOutputException("The extracted files could not be written: " + exception.Message, exception);
        }
    }

    private static OneNoteFileExtractionResultDto CreateResult(string input, string output, bool complete, IReadOnlyList<OneNoteExtractedFile> files) {
        OneNoteExtractedFileDto[] items = files.Select(file => new OneNoteExtractedFileDto(
            file.Kind, file.FileName, file.SourcePath, file.MediaType, file.Length, file.Sha256, file.OutputName,
            file.OutputName == null ? null : Path.Combine(output, file.OutputName), file.SectionPath, file.PageTitle, file.SkipReason)).ToArray();
        OneNoteExtractedFileDto[] written = items.Where(static item => item.OutputName != null).ToArray();
        OneNoteExtractedFileDto[] unique = written.GroupBy(static item => item.OutputName, StringComparer.Ordinal)
            .Select(static group => group.First()).ToArray();
        return new OneNoteFileExtractionResultDto(Schema, input, output, complete,
            new OneNoteFileExtractionTotalsDto(items.Length, written.Length, items.Length - written.Length, unique.Length,
                unique.Sum(static item => item.Length ?? 0)),
            items);
    }

    internal static string Serialize(OneNoteFileExtractionResultDto result) =>
        JsonSerializer.Serialize(result, OneNoteFileExtractionJsonContext.Default.OneNoteFileExtractionResultDto);
}

/// <summary>Raised when the output folder cannot be used or written.</summary>
internal sealed class OneNoteExtractionOutputException : IOException {
    internal OneNoteExtractionOutputException(string message) : base(message) { }
    internal OneNoteExtractionOutputException(string message, Exception innerException) : base(message, innerException) { }
}

/// <summary>Files found in a OneNote section, notebook or package and where they were written.</summary>
/// <param name="Schema">Versioned schema identifier.</param>
/// <param name="Source">The section, notebook or package that was read.</param>
/// <param name="Output">The folder the files were written to.</param>
/// <param name="ContentComplete">False when a notebook section could not be read, so files on its pages are missing.</param>
/// <param name="Totals">Counts across all files.</param>
/// <param name="Files">One entry per file found, in page order; identical payloads share one output name.</param>
internal sealed record OneNoteFileExtractionResultDto(string Schema, string Source, string Output, bool ContentComplete,
    OneNoteFileExtractionTotalsDto Totals, IReadOnlyList<OneNoteExtractedFileDto> Files);

/// <summary>Counts for a OneNote file extraction.</summary>
/// <param name="Found">Files found on the pages.</param>
/// <param name="Extracted">Files with an output name, including repeated payloads.</param>
/// <param name="Skipped">Files that were not written; each has a skip reason.</param>
/// <param name="UniqueFiles">Distinct output files.</param>
/// <param name="UniqueBytes">Total size of the distinct output files.</param>
internal sealed record OneNoteFileExtractionTotalsDto(int Found, int Extracted, int Skipped, int UniqueFiles, long UniqueBytes);

/// <summary>One file found in a OneNote page.</summary>
/// <param name="Kind"><c>attachment</c>, <c>image</c> or <c>media</c>.</param>
/// <param name="FileName">File name recorded in the section, when known.</param>
/// <param name="SourcePath">Path of the original file when it was inserted, when recorded.</param>
/// <param name="MediaType">Media type, when known.</param>
/// <param name="Length">Payload length in bytes, when it could be read.</param>
/// <param name="Sha256">Lowercase hexadecimal SHA-256 of the payload.</param>
/// <param name="OutputName">Written file name, <c>&lt;sha256&gt;&lt;extension&gt;</c>, relative to the output folder.</param>
/// <param name="OutputPath">Full path of the written file.</param>
/// <param name="SectionPath">Section-group and section path.</param>
/// <param name="PageTitle">Title of the page holding the file.</param>
/// <param name="SkipReason">Why the file was not written.</param>
internal sealed record OneNoteExtractedFileDto(string Kind, string? FileName, string? SourcePath, string? MediaType, long? Length,
    string? Sha256, string? OutputName, string? OutputPath, string SectionPath, string PageTitle, string? SkipReason);

[JsonSourceGenerationOptions(WriteIndented = true, PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull, GenerationMode = JsonSourceGenerationMode.Metadata)]
[JsonSerializable(typeof(OneNoteFileExtractionResultDto))]
internal sealed partial class OneNoteFileExtractionJsonContext : JsonSerializerContext;
