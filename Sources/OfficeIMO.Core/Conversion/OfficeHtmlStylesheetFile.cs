using OfficeIMO.Core.Internal;

namespace OfficeIMO;

/// <summary>The stylesheet file a path save writes beside the HTML file.</summary>
internal sealed class OfficeHtmlStylesheetFile {
    private OfficeHtmlStylesheetFile(string path) {
        Path = path;
        Href = Uri.EscapeDataString(System.IO.Path.GetFileName(path));
    }

    /// <summary>Full path of the stylesheet.</summary>
    internal string Path { get; }

    /// <summary>Address the HTML file links.</summary>
    internal string Href { get; }

    /// <summary>CSS the conversion produced, or null when it wrote no default styles.</summary>
    internal string? Content { get; set; }

    /// <summary>
    /// Prepares <paramref name="output"/> for its destination. A path save gets the stylesheet file it has to write; text and
    /// stream output reject <see cref="OfficeHtmlStyleDelivery.ExternalFile"/>, because there is no folder to write it to.
    /// </summary>
    internal static void Bind(OfficeHtmlDocumentOptions output, string? htmlPath, OfficeFileConflictPolicy conflict) {
        if (output.DefaultStyles != OfficeHtmlStyleDelivery.ExternalFile) return;
        if (htmlPath == null) {
            if (output.StylesheetFile != null) return;
            throw new ArgumentException("A stylesheet file can only be written beside an HTML file saved to a path. Use Inline, None or Link for text and streams.",
                nameof(OfficeHtmlDocumentOptions.DefaultStyles));
        }
        var file = new OfficeHtmlStylesheetFile(System.IO.Path.ChangeExtension(System.IO.Path.GetFullPath(htmlPath), ".css"));
        OfficeFileCommit.ForSave(conflict, nameof(OfficeOutputOptions.FileConflict), file.Path);
        output.StylesheetFile = file;
    }

    /// <summary>Writes the stylesheet of a completed path save, when the conversion produced one.</summary>
    internal static void Write(OfficeHtmlDocumentOptions output, OfficeOutputOptions options, CancellationToken cancellationToken) {
        if (output.StylesheetFile is not { Content: { } content } file) return;
        OfficeOutputBytes.ToPath(file.Path, OfficeConversionOutput.Text(content), options, cancellationToken);
    }

    /// <inheritdoc cref="Write"/>
    internal static Task WriteAsync(OfficeHtmlDocumentOptions output, OfficeOutputOptions options, CancellationToken cancellationToken) =>
        output.StylesheetFile is { Content: { } content } file
            ? OfficeOutputBytes.ToPathAsync(file.Path, OfficeConversionOutput.Text(content), options, cancellationToken)
            : Task.CompletedTask;
}
