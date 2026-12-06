namespace OfficeIMO.Jupyter.Import;

public static partial class JupyterImporter {
    /// <summary>Recognizes notebook-specific source extensions without opening the file.</summary>
    /// <remarks>Use an explicit profile for ambiguous names such as .dib, .md, .json, and script files.
    /// Open native .ipynb through <see cref="JupyterDocument"/>.</remarks>
    public static bool TryGetFormatFromPath(string path, out JupyterImportFormat format) {
        ArgumentNullException.ThrowIfNull(path);
        JupyterImportFormat? match = path.EndsWith(".nb.html", StringComparison.OrdinalIgnoreCase)
            ? JupyterImportFormat.RNotebookHtml
            : Path.GetExtension(path).ToLowerInvariant() switch {
                ".qmd" => JupyterImportFormat.Quarto,
                ".rmd" => JupyterImportFormat.RMarkdown,
                ".deepnote" => JupyterImportFormat.Deepnote,
                ".zpln" => JupyterImportFormat.Zeppelin,
                _ => null
            };
        format = match.GetValueOrDefault();
        return match.HasValue;
    }
}
