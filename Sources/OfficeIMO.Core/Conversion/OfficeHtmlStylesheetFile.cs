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

    /// <summary>Encoded size of the stylesheet the conversion produced, or 0 when there is none to write.</summary>
    internal static long ByteCount(OfficeHtmlDocumentOptions output) =>
        output.StylesheetFile?.Content is { } content ? OfficeConversionOutput.Text(content).LongLength : 0;

    /// <summary>
    /// Writes the stylesheet of a path save, when the conversion produced one. Call it before writing the HTML file: both files
    /// together have to fit the output limit and a protected HTML file refuses the save, so a refused save writes neither.
    /// <paramref name="companions"/> brings the old stylesheet back when the HTML file isn't written.
    /// </summary>
    internal static void Write(OfficeCompanionFiles companions, OfficeHtmlDocumentOptions output, string htmlPath, byte[] html, OfficeOutputOptions options,
        CancellationToken cancellationToken) {
        if (Prepare(output, htmlPath, html, options) is not { } stylesheet) return;
        string path = output.StylesheetFile!.Path;
        companions.Write(path, () => OfficeOutputBytes.ToPath(path, stylesheet, options, cancellationToken));
    }

    /// <inheritdoc cref="Write"/>
    internal static Task WriteAsync(OfficeCompanionFiles companions, OfficeHtmlDocumentOptions output, string htmlPath, byte[] html, OfficeOutputOptions options,
        CancellationToken cancellationToken) =>
        Prepare(output, htmlPath, html, options) is { } stylesheet
            ? companions.WriteAsync(output.StylesheetFile!.Path,
                () => OfficeOutputBytes.ToPathAsync(output.StylesheetFile!.Path, stylesheet, options, cancellationToken))
            : Task.CompletedTask;

    /// <summary>
    /// Hands the stylesheet of HTML written to a stream for a known destination to the current conversion sidecars, so it is
    /// published together with the HTML file that links it.
    /// </summary>
    internal static void Stage(OfficeHtmlDocumentOptions output) {
        if (output.StylesheetFile?.Content is not { } content) return;
        byte[] stylesheet = OfficeConversionOutput.Text(content);
        OfficeConversionAssets.WriteFile(output.StylesheetFile.Path, stream => stream.Write(stylesheet, 0, stylesheet.Length));
    }

    private static byte[]? Prepare(OfficeHtmlDocumentOptions output, string htmlPath, byte[] html, OfficeOutputOptions options) {
        if (output.StylesheetFile?.Content is not { } content) return null;
        byte[] stylesheet = OfficeConversionOutput.Text(content);
        OfficeBoundedDocumentSave.EnsureWithinLimit(html.LongLength + stylesheet.LongLength, options);
        OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict), htmlPath);
        return stylesheet;
    }
}
