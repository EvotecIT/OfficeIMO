namespace OfficeIMO;

/// <summary>
/// The values of <see cref="OfficeLimitExceededException.Owner"/> and <see cref="OfficePasswordException.Owner"/> that most callers filter by. A component that is not listed
/// here uses its own name.
/// </summary>
public static class OfficeLimitOwners {
    /// <summary>Archive reading, extraction and repair.</summary>
    public const string Archives = "archives";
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
    /// <summary>Reading and writing email messages.</summary>
    public const string Email = "email";
    /// <summary>Reading and writing mail stores such as PST, OST and OLM.</summary>
    public const string EmailStore = "email-store";
    /// <summary>Excel workbook reading, and the memory and temporary files a save may use.</summary>
    public const string Excel = "excel";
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
    /// <summary>Encrypted Office packages read without naming the format.</summary>
    internal const string Office = "office";
    /// <summary>Reading offline address books.</summary>
    public const string OfflineAddressBook = "offline-address-book";
    /// <summary>OpenDocument reading.</summary>
    public const string OpenDocument = "opendocument";
    /// <summary>The shared output limit, <see cref="OfficeOutputOptions.MaxOutputBytes"/>, of a save or conversion. The limit is also reported under this
    /// name when a writer or workflow sets it through its own option, such as MaximumOutputBytes.</summary>
    public const string Output = "output";
    /// <summary>PDF reading.</summary>
    public const string Pdf = "pdf";
    /// <summary>PowerPoint presentation reading.</summary>
    public const string PowerPoint = "powerpoint";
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
    /// <summary>Word document reading.</summary>
    public const string Word = "word";
    /// <summary>YAML reading.</summary>
    public const string Yaml = "yaml";
}
