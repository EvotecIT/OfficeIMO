namespace OfficeIMO;

/// <summary>
/// The values of <see cref="OfficeLimitExceededException.Owner"/>, <see cref="OfficePasswordException.Owner"/> and
/// <see cref="OfficeInvalidFileException.Owner"/> that most callers filter by. A component that is not listed here uses its own name.
/// </summary>
public static class OfficeLimitOwners {
    /// <summary>Access database reading.</summary>
    public const string Access = "access";
    /// <summary>Archive reading, extraction and repair.</summary>
    public const string Archives = "archives";
    /// <summary>CHM help file reading.</summary>
    public const string Chm = "chm";
    /// <summary>Comic book archive reading.</summary>
    public const string Comic = "comic";
    /// <summary>Content safety inspection of any format.</summary>
    public const string ContentSafety = "content-safety";
    /// <summary>CSS math expressions.</summary>
    public const string CssMath = "css-math";
    /// <summary>CSS selector parsing and matching.</summary>
    public const string CssSelector = "css-selector";
    /// <summary>Style sheet parsing.</summary>
    public const string CssSyntax = "css-syntax";
    /// <summary>CSS tokenization.</summary>
    public const string CssTokens = "css-tokens";
    /// <summary>DjVu reading and conversion.</summary>
    public const string DjVu = "djvu";
    /// <summary>DocBook documents.</summary>
    public const string DocBook = "docbook";
    /// <summary>Reading and writing email messages.</summary>
    public const string Email = "email";
    /// <summary>Reading and writing mail stores such as PST, OST and OLM.</summary>
    public const string EmailStore = "email-store";
    /// <summary>EPUB reading.</summary>
    public const string Epub = "epub";
    /// <summary>Excel workbook reading, and the memory and temporary files a save may use.</summary>
    public const string Excel = "excel";
    /// <summary>FictionBook reading.</summary>
    public const string Fb2 = "fb2";
    /// <summary>HTML documents, styles and layout.</summary>
    public const string Html = "html";
    /// <summary>The HTML parser.</summary>
    public const string HtmlParser = "html-parser";
    /// <summary>Archives of rendered HTML output.</summary>
    public const string HtmlRenderArchive = "html-render-archive";
    /// <summary>HTML and RTF conversion.</summary>
    public const string HtmlRtf = "html-rtf";
    /// <summary>HTML and Word conversion.</summary>
    public const string HtmlWord = "html-word";
    /// <summary>Export of one image.</summary>
    public const string ImageExport = "image-export";
    /// <summary>Export of a batch of images.</summary>
    public const string ImageExportBatch = "image-export-batch";
    /// <summary>Pages, Numbers and Keynote reading.</summary>
    public const string IWork = "iwork";
    /// <summary>Jupyter notebooks and the notebook formats imported into them.</summary>
    public const string Jupyter = "jupyter";
    /// <summary>MHTML web archives.</summary>
    public const string Mhtml = "mhtml";
    /// <summary>Mobipocket and Kindle book reading.</summary>
    public const string Mobi = "mobi";
    /// <summary>Office packages read by shared code that does not know the format.</summary>
    public const string Office = "office";
    /// <summary>Reading offline address books.</summary>
    public const string OfflineAddressBook = "offline-address-book";
    /// <summary>OneNote reading.</summary>
    public const string OneNote = "onenote";
    /// <summary>OpenDocument reading.</summary>
    public const string OpenDocument = "opendocument";
    /// <summary>OPML outlines.</summary>
    public const string Opml = "opml";
    /// <summary>The shared output limit, <see cref="OfficeOutputOptions.MaxOutputBytes"/>, of a save or conversion. The limit is also reported under this
    /// name when a writer or workflow sets it through its own option, such as MaximumOutputBytes.</summary>
    public const string Output = "output";
    /// <summary>Parquet tables.</summary>
    public const string Parquet = "parquet";
    /// <summary>PDF reading.</summary>
    public const string Pdf = "pdf";
    /// <summary>PowerPoint presentation reading.</summary>
    public const string PowerPoint = "powerpoint";
    /// <summary>Microsoft Project reading.</summary>
    public const string Project = "project";
    /// <summary>Publisher reading.</summary>
    public const string Publisher = "publisher";
    /// <summary>Limits set on <c>OfficeDocumentReader</c> itself.</summary>
    public const string Reader = "reader";
    /// <summary>A format engine refused the input before <c>OfficeDocumentReader</c> read it.</summary>
    public const string ReaderAdmission = "reader-admission";
    /// <summary>RTF reading.</summary>
    public const string RtfRead = "rtf-read";
    /// <summary>RTF writing.</summary>
    public const string RtfWrite = "rtf-write";
    /// <summary>Clean-up of scanned images.</summary>
    public const string ScanProcessing = "scan-processing";
    /// <summary>Text integrity inspection.</summary>
    public const string TextIntegrity = "text-integrity";
    /// <summary>TOML reading.</summary>
    public const string Toml = "toml";
    /// <summary>Visio reading.</summary>
    public const string Visio = "visio";
    /// <summary>Word document reading.</summary>
    public const string Word = "word";
    /// <summary>XPS reading.</summary>
    public const string Xps = "xps";
    /// <summary>YAML reading.</summary>
    public const string Yaml = "yaml";
}
