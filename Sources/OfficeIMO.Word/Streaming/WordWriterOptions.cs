using System.IO.Compression;

namespace OfficeIMO.Word;

/// <summary>Controls resource limits and publication for a forward-only DOCX writer.</summary>
public sealed class WordWriterOptions {
    /// <summary>Gets or sets the ZIP compression level. The default favors throughput.</summary>
    public CompressionLevel CompressionLevel { get; set; } = CompressionLevel.Fastest;

    /// <summary>Gets or sets whether to reject an existing destination file.</summary>
    public bool NoClobber { get; set; }

    /// <summary>Gets or sets the maximum combined number of declarations, images and running stories.</summary>
    /// <remarks>Paragraphs, runs, table rows and uses of the same image do not consume this budget.</remarks>
    public int MaximumResources { get; set; } = 4096;
}

/// <summary>Identifies the style and numbering of a single streamed paragraph.</summary>
public sealed class WordWriterParagraphOptions {
    /// <summary>Gets or sets a declared paragraph style identifier.</summary>
    public string? StyleId { get; set; }

    /// <summary>Gets or sets the identifier returned by <see cref="WordDocumentWriter.DefineList"/>.</summary>
    public int? ListId { get; set; }
}

/// <summary>Formats a streamed text run or the run defaults of a declared style.</summary>
public sealed class WordWriterRunOptions {
    /// <summary>Gets or sets a declared character style identifier.</summary>
    public string? StyleId { get; set; }

    /// <summary>Gets or sets explicit bold formatting.</summary>
    public bool? Bold { get; set; }

    /// <summary>Gets or sets explicit italic formatting.</summary>
    public bool? Italic { get; set; }

    /// <summary>Gets or sets explicit single underline formatting.</summary>
    public bool? Underline { get; set; }

    /// <summary>Gets or sets the font family for Latin text.</summary>
    public string? FontFamily { get; set; }

    /// <summary>Gets or sets the font size, rounded to the nearest half point.</summary>
    public OfficeLength? FontSize { get; set; }

    /// <summary>Gets or sets the text color.</summary>
    public OfficeColor? Color { get; set; }
}

/// <summary>Supplies text and optional formatting for one streamed run.</summary>
public sealed class WordWriterRun {
    /// <summary>Creates a run.</summary>
    public WordWriterRun(string text, WordWriterRunOptions? options = null) {
        Text = text ?? throw new ArgumentNullException(nameof(text));
        Options = options;
    }

    /// <summary>Gets the run text.</summary>
    public string Text { get; }

    /// <summary>Gets the run formatting.</summary>
    public WordWriterRunOptions? Options { get; }
}

/// <summary>Specifies page size, margins and default running text for a streamed section.</summary>
public sealed class WordWriterSectionOptions {
    /// <summary>Gets or sets the break type used by the section.</summary>
    public WordSectionBreakType BreakType { get; set; }

    /// <summary>Gets or sets the page orientation.</summary>
    public OfficePageOrientation Orientation { get; set; }

    /// <summary>Gets or sets the portrait width before applying orientation. Defaults to US Letter.</summary>
    public OfficeLength PageWidth { get; set; } = OfficeLength.Inches(8.5);

    /// <summary>Gets or sets the portrait height before applying orientation. Defaults to US Letter.</summary>
    public OfficeLength PageHeight { get; set; } = OfficeLength.Inches(11);

    /// <summary>Gets or sets the margin on all four sides.</summary>
    public OfficeLength Margin { get; set; } = OfficeLength.Inches(1);

    /// <summary>Gets or sets the default header text. A null value inherits the prior section header.</summary>
    public string? Header { get; set; }

    /// <summary>Gets or sets the default footer text. A null value inherits the prior section footer.</summary>
    public string? Footer { get; set; }
}
