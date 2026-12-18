using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Selects which payloads <see cref="OneNoteFileExtractor"/> writes.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteFileExtractionOptions {
    /// <summary>Default largest payload written: 512 MiB.</summary>
    public const long DefaultMaxFileBytes = 512L * 1024L * 1024L;

    /// <summary>Writes attached files (<see cref="OneNoteEmbeddedFile"/>). Default: true.</summary>
    public bool IncludeAttachments { get; set; } = true;

    /// <summary>Writes pictures and printouts (<see cref="OneNoteImage"/>). Default: false.</summary>
    public bool IncludeImages { get; set; }

    /// <summary>Writes audio and video recordings (<see cref="OneNoteMedia"/>). Default: false.</summary>
    public bool IncludeMedia { get; set; }

    /// <summary>Largest payload written; larger payloads are reported as skipped.</summary>
    public long MaxFileBytes { get; set; } = DefaultMaxFileBytes;
}

/// <summary>One payload found by <see cref="OneNoteFileExtractor"/>.</summary>
public sealed class OneNoteExtractedFile {
    internal OneNoteExtractedFile() { }

    /// <summary><c>attachment</c>, <c>image</c> or <c>media</c>.</summary>
    public string Kind { get; internal set; } = string.Empty;

    /// <summary>File name recorded by OneNote, when known.</summary>
    public string? FileName { get; internal set; }

    /// <summary>Path of the original file when it was inserted, when OneNote recorded it.</summary>
    public string? SourcePath { get; internal set; }

    /// <summary>Media type when known.</summary>
    public string? MediaType { get; internal set; }

    /// <summary>Payload length in bytes, when the payload could be read.</summary>
    public long? Length { get; internal set; }

    /// <summary>Lowercase hexadecimal SHA-256 of the payload, when it could be read.</summary>
    public string? Sha256 { get; internal set; }

    /// <summary>Written file name (<c>&lt;sha256&gt;&lt;extension&gt;</c>) relative to the output folder, or null when not written.</summary>
    public string? OutputName { get; internal set; }

    /// <summary>Section-group and section display path.</summary>
    public string SectionPath { get; internal set; } = string.Empty;

    /// <summary>Title of the page holding the payload.</summary>
    public string PageTitle { get; internal set; } = string.Empty;

    /// <summary>Why the payload was not written, or null when it was.</summary>
    public string? SkipReason { get; internal set; }

    /// <summary>The model element the payload belongs to.</summary>
    public OneNoteBinaryElement Element { get; internal set; } = null!;
}

/// <summary>
/// Writes attachments and other payloads from sections and notebooks to a folder, naming each file by its SHA-256
/// so identical payloads are stored once, and reports what it found.
/// </summary>
public static class OneNoteFileExtractor {
    /// <summary>Writes the selected payloads of a section's current pages to <paramref name="folder"/>.</summary>
    /// <exception cref="OperationCanceledException"><paramref name="cancellationToken"/> was cancelled; files already written are kept.</exception>
    public static IReadOnlyList<OneNoteExtractedFile> Extract(OneNoteSection section, string folder, OneNoteFileExtractionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(section);
        return Extract(OneNotePageTraversal.Flatten(section), folder, options, cancellationToken);
    }

    /// <summary>Writes the selected payloads of a notebook's current pages to <paramref name="folder"/>.</summary>
    /// <exception cref="OperationCanceledException"><paramref name="cancellationToken"/> was cancelled; files already written are kept.</exception>
    public static IReadOnlyList<OneNoteExtractedFile> Extract(OneNoteNotebook notebook, string folder, OneNoteFileExtractionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        return Extract(OneNotePageTraversal.Flatten(notebook), folder, options, cancellationToken);
    }

    /// <summary>
    /// Creates an asset resolver for <c>OneNoteMarkdownExportOptions.AssetUriResolver</c> that writes each payload to
    /// <paramref name="folder"/> as <c>&lt;sha256&gt;&lt;extension&gt;</c> and returns <paramref name="uriPrefix"/> plus that name.
    /// Elements without a payload, such as ink, are left to the converter.
    /// </summary>
    public static Func<OneNoteBinaryElement, string?> CreateAssetResolver(string folder, string? uriPrefix = null, long maxFileBytes = OneNoteFileExtractionOptions.DefaultMaxFileBytes) {
        ArgumentNullException.ThrowIfNull(folder);
        string fullFolder = Path.GetFullPath(folder);
        return element => {
            if (element.Bytes == null) return null;
            string? name = TryWrite(element, fullFolder, maxFileBytes, out _, out _, out _);
            return name == null ? null : (uriPrefix ?? string.Empty) + Uri.EscapeDataString(name);
        };
    }

    private static IReadOnlyList<OneNoteExtractedFile> Extract(IReadOnlyList<OneNotePageReference> pages, string folder, OneNoteFileExtractionOptions? options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(folder);
        OneNoteFileExtractionOptions effective = options ?? new OneNoteFileExtractionOptions();
        if (effective.MaxFileBytes < 1) throw new ArgumentOutOfRangeException(nameof(options), "MaxFileBytes must be greater than zero.");
        string fullFolder = Path.GetFullPath(folder);
        var results = new List<OneNoteExtractedFile>();
        foreach (OneNotePageReference reference in pages) {
            foreach (OneNoteElement element in OneNoteElementTraversal.Enumerate(reference.Page)) {
                string? kind = element switch {
                    OneNoteEmbeddedFile when effective.IncludeAttachments => "attachment",
                    OneNoteImage when effective.IncludeImages => "image",
                    OneNoteMedia when effective.IncludeMedia => "media",
                    _ => null
                };
                if (kind == null) continue;
                cancellationToken.ThrowIfCancellationRequested();
                var binary = (OneNoteBinaryElement)element;
                var result = new OneNoteExtractedFile {
                    Kind = kind,
                    FileName = binary.FileName,
                    SourcePath = binary switch {
                        OneNoteEmbeddedFile file => file.SourcePath,
                        OneNoteImage image => image.SourcePath,
                        OneNoteMedia media => media.SourcePath,
                        _ => null
                    },
                    MediaType = binary.MediaType,
                    SectionPath = reference.SectionPath,
                    PageTitle = reference.Page.Title,
                    Element = binary
                };
                if (binary.Bytes == null) {
                    result.SkipReason = "The payload is not stored in the section, or its onefiles file is missing, unreadable or refused; the section diagnostics say which.";
                } else {
                    result.OutputName = TryWrite(binary, fullFolder, effective.MaxFileBytes, out long? length, out string? hash, out string? reason);
                    result.Length = length;
                    result.Sha256 = hash;
                    result.SkipReason = reason;
                }
                results.Add(result);
            }
        }
        return results.AsReadOnly();
    }

    private static string? TryWrite(OneNoteBinaryElement element, string folder, long maxBytes, out long? length, out string? hash, out string? skipReason) {
        length = element.Bytes!.Length;
        hash = null;
        skipReason = null;
        if (length.HasValue && length.Value > maxBytes) {
            skipReason = "The payload exceeds MaxFileBytes.";
            return null;
        }
        byte[] bytes;
        try {
            bytes = element.Bytes.ToBytes(maxBytes);
        } catch (Exception exception) when (exception is IOException || exception is InvalidDataException || exception is UnauthorizedAccessException) {
            skipReason = "The payload could not be read: " + exception.Message;
            return null;
        }
        length = bytes.LongLength;
        using (SHA256 sha = SHA256.Create()) hash = ToHex(sha.ComputeHash(bytes));
        string name = hash + Extension(element);
        string path = Path.Combine(folder, name);
        if (!File.Exists(path)) {
            Directory.CreateDirectory(folder);
            OfficeFileCommit.WriteAtomically(path, stream => stream.Write(bytes, 0, bytes.Length));
        }
        return name;
    }

    private static string Extension(OneNoteBinaryElement element) {
        string? fromName = string.IsNullOrWhiteSpace(element.FileName) ? null : Path.GetExtension(element.FileName);
        string? candidate = !string.IsNullOrEmpty(fromName) ? fromName : element.PayloadFileExtension;
        if (string.IsNullOrEmpty(candidate)) return string.Empty;
        if (candidate![0] != '.') candidate = "." + candidate;
        // Keep only a short, plain extension so a recorded name cannot add path segments.
        return candidate.Length <= 16 && candidate.Skip(1).All(character => char.IsLetterOrDigit(character) && character < 128)
            ? candidate.ToLowerInvariant()
            : string.Empty;
    }

    private static string ToHex(byte[] bytes) {
        var builder = new System.Text.StringBuilder(bytes.Length * 2);
        foreach (byte value in bytes) builder.Append(value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture));
        return builder.ToString();
    }
}
