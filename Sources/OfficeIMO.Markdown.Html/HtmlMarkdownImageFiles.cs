using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown.Html;

/// <summary>
/// The image files one conversion wrote into <see cref="HtmlMarkdownExportOptions.ImageDirectory"/>. Each has a name that was free,
/// so a conversion that fails can remove them again.
/// </summary>
internal sealed class HtmlMarkdownImageFiles {
    private readonly List<string> _paths = new();
    private long _bytes;

    internal void Add(string path, long bytes) {
        _paths.Add(path);
        _bytes += bytes;
    }

    /// <summary>Throws when the Markdown and the images together exceed the output limit.</summary>
    internal void CheckTotal(OfficeOutputOptions options, long markdownBytes) =>
        OfficeBoundedDocumentSave.EnsureWithinLimit(markdownBytes + _bytes, options);

    internal void Discard() {
        foreach (string path in _paths) {
            // The failure that led here is the one to report.
            try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        _paths.Clear();
        _bytes = 0;
    }
}
