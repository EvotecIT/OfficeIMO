namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>
    /// Creates a document associated with <paramref name="filePath"/> and composes its content with the scoped DSL.
    /// </summary>
    /// <param name="filePath">Destination associated with the document, written on <see cref="Save(WordSaveOptions?, CancellationToken)"/>.</param>
    /// <param name="compose">Builds the content through the document's scope: sections, headers, paragraphs, tables and lists.</param>
    /// <param name="options">Creation and persistence options.</param>
    /// <returns>The composed document. Saving it stays a separate call, as with every other way of building a document.</returns>
    /// <example>
    /// <code>
    /// using WordDocument document = WordDocument.Create("Status.docx", d => d
    ///     .Header(h => h.Paragraph("Weekly status"))
    ///     .Heading("Northwind migration")
    ///     .Paragraph(p => p.Text("Overall status: ").Text("On track", t => t.Bold())));
    /// document.Save();
    /// </code>
    /// </example>
#pragma warning disable RS0026 // Same optional options parameter as the other Create overloads; compose is required, so no call is ambiguous.
    public static WordDocument Create(string filePath, Action<WordDocumentScope> compose, WordCreateOptions? options = null) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(compose);
        WordDocument document = Create(filePath, options);
        try {
            compose(new WordDocumentScope(document));
        } catch {
            // The caller never receives the document, so release it here without writing the partial content.
            document.DiscardWithoutSaving();
            throw;
        }
        return document;
    }
}
