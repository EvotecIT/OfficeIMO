namespace OfficeIMO.Reader.OpenDocument;

/// <summary>Controls format-specific OpenDocument text, spreadsheet, and presentation projection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderOpenDocumentOptions {
    /// <summary>Optional ODS sheet name. Null selects every sheet.</summary>
    public string? SheetName { get; set; }

    /// <summary>Optional ODS A1 range. Null uses each selected sheet's used range.</summary>
    public string? A1Range { get; set; }

    /// <summary>Treats the first selected ODS row as column names.</summary>
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>Includes ODP speaker notes.</summary>
    public bool IncludeSpeakerNotes { get; set; } = true;

    /// <summary>Maximum Draw pages accepted before reading any page text, including blank pages. Defaults to no additional limit.</summary>
    public int MaxDrawingPages { get; set; } = int.MaxValue;

    /// <summary>Maximum decoded XML characters accepted by the OpenDocument parser. Default: 256 Mi, or 10,000,000 with
    /// <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    public long? MaxXmlCharacters {
        get => _maxXmlCharacters;
        set { _maxXmlCharacters = value; HasExplicitXmlLimit = true; }
    }

    private long? _maxXmlCharacters = ReaderOptions.DefaultOpenXmlMaxCharactersInPart;
    internal bool HasExplicitXmlLimit { get; private set; }

    /// <summary>Maximum text characters extracted across the document before building joined text or Markdown. Repeated cells consume this budget for each logical occurrence.</summary>
    public long MaxExtractedCharacters { get; set; } = 16_000_000L;

    /// <summary>Maximum embedded image placements retained in a rich result. Default: 512.</summary>
    public int MaxImageAssets { get; set; } = 512;
    /// <summary>Maximum bytes copied from one embedded image. Default: 32 MiB.</summary>
    public long MaxImageBytes { get; set; } = 32L * 1024 * 1024;
    /// <summary>Maximum unique image payload bytes retained. Repeated placements share their payload. Default: 128 MiB.</summary>
    public long MaxTotalImageBytes { get; set; } = 128L * 1024 * 1024;
    /// <summary>Maximum hyperlinks retained by native rich projection. Default: 4,096.</summary>
    public int MaxLinks { get; set; } = 4096;
    /// <summary>Maximum combined hyperlink target and display characters. Default: one million.</summary>
    public long MaxLinkCharacters { get; set; } = 1_000_000;
    /// <summary>Maximum native rich text blocks retained, including master and note stories. Default: 65,536.</summary>
    public int MaxRichBlocks { get; set; } = 65_536;

    internal ReaderOpenDocumentOptions Clone() => new ReaderOpenDocumentOptions {
        SheetName = SheetName,
        A1Range = A1Range,
        HasHeaderRow = HasHeaderRow,
        IncludeSpeakerNotes = IncludeSpeakerNotes,
        MaxDrawingPages = MaxDrawingPages,
        MaxImageAssets = MaxImageAssets,
        MaxImageBytes = MaxImageBytes,
        MaxTotalImageBytes = MaxTotalImageBytes,
        MaxLinks = MaxLinks,
        MaxLinkCharacters = MaxLinkCharacters,
        MaxRichBlocks = MaxRichBlocks,
        _maxXmlCharacters = _maxXmlCharacters,
        HasExplicitXmlLimit = HasExplicitXmlLimit,
        MaxExtractedCharacters = MaxExtractedCharacters
    };
}
