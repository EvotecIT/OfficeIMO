namespace OfficeIMO.Reader.All;

/// <summary>
/// Optional format-specific settings used by <see cref="OfficeDocumentReaderBuilderAllExtensions.AddAllOfficeIMOHandlers"/>.
/// </summary>
/// <remarks>
/// Each adapter captures a defensive copy during registration. Changing this object after the preset is applied
/// does not change a built reader.
/// </remarks>
public sealed class ReaderAllOptions {
    /// <summary>Native Access inventory and selected table extraction options.</summary>
    public Access.ReaderAccessOptions? Access { get; set; }

    /// <summary>Compiled help archive reading and HTML topic projection options.</summary>
    public Chm.ReaderChmOptions? Chm { get; set; }
    /// <summary>Gets or sets managed DjVu text and page-image options.</summary>
    public DjVu.ReaderDjVuOptions? DjVu { get; set; }
    /// <summary>Gets or sets native XPS/OpenXPS adapter options.</summary>
    public Xps.ReaderXpsOptions? Xps { get; set; }
    /// <summary>Gets or sets whether the preset registers safe legacy-word handlers. Default: true.</summary>
    public bool IncludeLegacyWord { get; set; } = true;

    /// <summary>Gets or sets whether the preset registers safe legacy-spreadsheet handlers. Default: true.</summary>
    public bool IncludeLegacySpreadsheet { get; set; } = true;

    /// <summary>Set to false to register a custom Project handler instead of the preset.</summary>
    public bool IncludeProject { get; set; } = true;

    /// <summary>Gets or sets AsciiDoc adapter options.</summary>
    public AsciiDoc.ReaderAsciiDocOptions? AsciiDoc { get; set; }

    /// <summary>Gets or sets CSV and TSV adapter options.</summary>
    public Csv.ReaderCsvOptions? Csv { get; set; }

    /// <summary>Gets or sets DBF/xBase adapter options. Memo sidecar reads are disabled by default.</summary>
    public Dbf.ReaderDbfOptions? Dbf { get; set; }

    /// <summary>Gets or sets DocBook adapter options.</summary>
    public DocBook.ReaderDocBookOptions? DocBook { get; set; }

    /// <summary>Gets or sets EPUB adapter options.</summary>
    public OfficeIMO.Epub.EpubLoadOptions? Epub { get; set; }

    /// <summary>Gets or sets direct email, store, and Offline Address Book adapter options.</summary>
    public Email.ReaderEmailHandlersOptions? Email { get; set; }

    /// <summary>Gets or sets Excel adapter options.</summary>
    public Excel.ReaderExcelOptions? Excel { get; set; }

    /// <summary>Gets or sets safe legacy-spreadsheet import options.</summary>
    public OfficeIMO.Excel.Legacy.LegacySpreadsheetImportOptions? LegacySpreadsheet { get; set; }

    /// <summary>Gets or sets HTML adapter options.</summary>
    public Html.ReaderHtmlOptions? Html { get; set; }

    /// <summary>Gets or sets Pages, Numbers, and Keynote adapter options.</summary>
    public IWork.ReaderIWorkOptions? IWork { get; set; }

    /// <summary>Gets or sets standalone image adapter options.</summary>
    public Image.ReaderImageOptions? Image { get; set; }

    /// <summary>Gets or sets JSON adapter options.</summary>
    public Json.ReaderJsonOptions? Json { get; set; }

    /// <summary>Gets or sets LaTeX adapter options.</summary>
    public Latex.ReaderLatexOptions? Latex { get; set; }

    /// <summary>Gets or sets Markdown adapter options.</summary>
    public Markdown.ReaderMarkdownOptions? Markdown { get; set; }

    /// <summary>Gets or sets Jupyter Notebook adapter options.</summary>
    public Jupyter.ReaderJupyterOptions? Jupyter { get; set; }

    /// <summary>
    /// Gets or sets offline OneNote adapter options. When omitted, the all-formats preset does not follow sibling
    /// files referenced by a <c>.onetoc2</c> path. Supply explicit options to opt into that compatibility behavior.
    /// </summary>
    public OneNote.ReaderOneNoteOptions? OneNote { get; set; }

    /// <summary>Gets or sets OPML adapter options.</summary>
    public Opml.ReaderOpmlOptions? Opml { get; set; }

    /// <summary>Gets or sets OpenDocument adapter options.</summary>
    public OpenDocument.ReaderOpenDocumentOptions? OpenDocument { get; set; }

    /// <summary>Gets or sets PDF adapter options.</summary>
    public Pdf.ReaderPdfOptions? Pdf { get; set; }

    /// <summary>Gets or sets PowerPoint adapter options.</summary>
    public PowerPoint.ReaderPowerPointOptions? PowerPoint { get; set; }

    /// <summary>Gets or sets native Publisher adapter options.</summary>
    public Publisher.ReaderPublisherOptions? Publisher { get; set; }

    /// <summary>Gets or sets RTF adapter options.</summary>
    public Rtf.ReaderRtfOptions? Rtf { get; set; }

    /// <summary>Gets or sets SRT and WebVTT adapter options.</summary>
    public Subtitles.ReaderSubtitleOptions? Subtitles { get; set; }

    /// <summary>Gets or sets TOML adapter options.</summary>
    public Toml.TomlReadOptions? Toml { get; set; }

    /// <summary>Gets or sets Visio adapter options.</summary>
    public Visio.ReaderVisioOptions? Visio { get; set; }

    /// <summary>Gets or sets Word adapter options.</summary>
    public Word.ReaderWordOptions? Word { get; set; }

    /// <summary>Gets or sets safe legacy-word import options.</summary>
    public OfficeIMO.Word.Legacy.LegacyWordImportOptions? LegacyWord { get; set; }

    /// <summary>Gets or sets XML adapter options.</summary>
    public Xml.XmlReadOptions? Xml { get; set; }

    /// <summary>Gets or sets YAML adapter options.</summary>
    public Yaml.YamlReadOptions? Yaml { get; set; }

    /// <summary>Gets or sets which archive members are read: counts, sizes, depth, compression ratio and order.</summary>
    public OfficeIMO.Archives.ArchiveTraversalOptions? ArchiveTraversal { get; set; }

    /// <summary>Gets or sets archive input settings (password, input size, inventory count, shared budget), nested archives and Windows Installer packages.</summary>
    public Archives.ReaderArchiveOptions? Archives { get; set; }
}
