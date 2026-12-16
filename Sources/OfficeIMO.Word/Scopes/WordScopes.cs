using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Word;

// Hand-written keywords next to the ones generated from [FluentScope]. They cover the shortcuts the generated scopes
// can't derive from a single model member: a header or footer reached through PageSetup, a paragraph composed only by its
// callback, and the table builder.

public sealed partial class WordDocumentScope {
    /// <summary>Configures the default header of the first section, creating it when missing.</summary>
    /// <param name="configure">Composes the header.</param>
    /// <returns>The same scope.</returns>
    public WordDocumentScope Header(Action<WordHeaderScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordHeaderScope(Model.PageSetup.Header));
        return this;
    }

    /// <summary>Configures the default footer of the first section, creating it when missing.</summary>
    /// <param name="configure">Composes the footer.</param>
    /// <returns>The same scope.</returns>
    public WordDocumentScope Footer(Action<WordFooterScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordFooterScope(Model.PageSetup.Footer));
        return this;
    }

    /// <summary>Adds a paragraph at the end of the document and composes it.</summary>
    /// <param name="configure">Adds text runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public WordDocumentScope Paragraph(Action<WordParagraphScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordParagraphScope(Model.AddParagraph()));
        return this;
    }

    /// <summary>Adds a table composed row by row at the end of the document.</summary>
    /// <param name="compose">Sets the columns, header and rows.</param>
    /// <returns>The same scope.</returns>
    internal WordDocumentScope Table(Action<WordTableBuilder> compose) {
        WordTableBuilder.Compose(compose, (rows, columns, style) => Model.AddTable(rows, columns, style));
        return this;
    }

    /// <summary>
    /// Adds a table from runtime objects by projecting their public properties or dictionary keys into columns.
    /// </summary>
    /// <param name="items">Objects to insert into the table. Column names come from the first item.</param>
    /// <param name="options">Column selection, ordering, header, formatting, alignment, name and caption options.</param>
    /// <param name="configure">Edits the created table.</param>
    /// <returns>The same scope.</returns>
    [RequiresUnreferencedCode("Uses reflection over arbitrary object graphs. For AOT-safe usage, use AddTable<T> with declared rows or pre-flatten items.")]
    internal WordDocumentScope Table(IEnumerable<object?> items, OfficeTableOptions? options = null, Action<WordTableScope>? configure = null) {
        WordTable table = Model.AddTable(items, options);
        configure?.Invoke(new WordTableScope(table));
        return this;
    }
}

public sealed partial class WordSectionScope {
    /// <summary>Configures the section's default header, creating it when missing.</summary>
    /// <param name="configure">Composes the header.</param>
    /// <returns>The same scope.</returns>
    public WordSectionScope Header(Action<WordHeaderScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordHeaderScope(Model.PageSetup.Header));
        return this;
    }

    /// <summary>Configures the section's default footer, creating it when missing.</summary>
    /// <param name="configure">Composes the footer.</param>
    /// <returns>The same scope.</returns>
    public WordSectionScope Footer(Action<WordFooterScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordFooterScope(Model.PageSetup.Footer));
        return this;
    }

    /// <summary>Adds a paragraph at the end of the section and composes it.</summary>
    /// <param name="configure">Adds text runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public WordSectionScope Paragraph(Action<WordParagraphScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordParagraphScope(Model.AddParagraph()));
        return this;
    }

    /// <summary>Adds a table composed row by row at the end of the section.</summary>
    /// <param name="compose">Sets the columns, header and rows.</param>
    /// <returns>The same scope.</returns>
    internal WordSectionScope Table(Action<WordTableBuilder> compose) {
        WordTableBuilder.Compose(compose, (rows, columns, style) => Model.AddTable(rows, columns, style));
        return this;
    }
}

public sealed partial class WordHeaderScope {
    /// <summary>Adds a paragraph to the header and composes it.</summary>
    /// <param name="configure">Adds text runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public WordHeaderScope Paragraph(Action<WordParagraphScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordParagraphScope(Model.AddParagraph()));
        return this;
    }

    /// <summary>Adds a table composed row by row to the header.</summary>
    /// <param name="compose">Sets the columns, header row and rows.</param>
    /// <returns>The same scope.</returns>
    internal WordHeaderScope Table(Action<WordTableBuilder> compose) {
        WordTableBuilder.Compose(compose, (rows, columns, style) => Model.AddTable(rows, columns, style));
        return this;
    }
}

public sealed partial class WordFooterScope {
    /// <summary>Adds a paragraph to the footer and composes it.</summary>
    /// <param name="configure">Adds text runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public WordFooterScope Paragraph(Action<WordParagraphScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordParagraphScope(Model.AddParagraph()));
        return this;
    }

    /// <summary>Adds a table composed row by row to the footer.</summary>
    /// <param name="compose">Sets the columns, header row and rows.</param>
    /// <returns>The same scope.</returns>
    internal WordFooterScope Table(Action<WordTableBuilder> compose) {
        WordTableBuilder.Compose(compose, (rows, columns, style) => Model.AddTable(rows, columns, style));
        return this;
    }
}

public sealed partial class WordTableCellScope {
    /// <summary>Adds a paragraph to the cell and composes it.</summary>
    /// <param name="configure">Adds text runs and formats the paragraph.</param>
    /// <returns>The same scope.</returns>
    public WordTableCellScope Paragraph(Action<WordParagraphScope> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(new WordParagraphScope(Model.AddParagraph()));
        return this;
    }

    /// <summary>Adds a nested table composed row by row to the cell.</summary>
    /// <param name="compose">Sets the columns, header and rows.</param>
    /// <returns>The same scope.</returns>
    internal WordTableCellScope Table(Action<WordTableBuilder> compose) {
        WordTableBuilder.Compose(compose, (rows, columns, style) => Model.AddTable(rows, columns, style));
        return this;
    }
}
