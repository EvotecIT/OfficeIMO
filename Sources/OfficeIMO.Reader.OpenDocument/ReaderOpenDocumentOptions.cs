using OfficeIMO.OpenDocument;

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
    /// <remarks>Unless it is set, the limit is 16,000,000 characters plus the size of the document's XML, so only repeated text can reach it.</remarks>
    public long MaxExtractedCharacters { get => _maxExtractedCharacters ?? SafeExtractedCharacters + _xmlBytes; set => _maxExtractedCharacters = value; }

    /// <summary>Maximum embedded image placements retained in a rich result. Default: 100,000, or 512 with <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    public int MaxImageAssets { get => _maxImageAssets ?? 100_000; set => _maxImageAssets = value; }
    /// <summary>Maximum bytes copied from one embedded image. Default: no limit beyond the size of the package, or 32 MiB with
    /// <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    public long MaxImageBytes { get => _maxImageBytes ?? long.MaxValue; set => _maxImageBytes = value; }
    /// <summary>Maximum unique image payload bytes retained. Repeated placements share their payload. Default: no limit beyond the
    /// size of the package, or 128 MiB with <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    public long MaxTotalImageBytes { get => _maxTotalImageBytes ?? long.MaxValue; set => _maxTotalImageBytes = value; }
    /// <summary>Maximum hyperlinks retained by native rich projection. Default: 1,000,000, or 4,096 with
    /// <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    public int MaxLinks { get => _maxLinks ?? 1_000_000; set => _maxLinks = value; }
    /// <summary>Maximum combined hyperlink target and display characters.</summary>
    /// <remarks>Unless it is set, the limit is 1,000,000 characters plus twice the size of the document's XML, or 1,000,000 with
    /// <see cref="ReaderOptions.CreateSafeIngestion"/>.</remarks>
    public long MaxLinkCharacters { get => _maxLinkCharacters ?? 1_000_000 + 2 * _xmlBytes; set => _maxLinkCharacters = value; }
    /// <summary>Maximum native rich text blocks retained, including master and note stories. Default: 2,000,000, or 65,536 with
    /// <see cref="ReaderOptions.CreateSafeIngestion"/>.</summary>
    public int MaxRichBlocks { get => _maxRichBlocks ?? 2_000_000; set => _maxRichBlocks = value; }

    private const long SafeExtractedCharacters = 16_000_000L;
    private long? _maxExtractedCharacters;
    private int? _maxImageAssets;
    private long? _maxImageBytes;
    private long? _maxTotalImageBytes;
    private int? _maxLinks;
    private long? _maxLinkCharacters;
    private int? _maxRichBlocks;
    private long _xmlBytes;

    /// <summary>A copy whose unset limits fit one document, or stay tight for safe ingestion.</summary>
    internal ReaderOpenDocumentOptions For(OdfDocument document, bool strict) {
        ReaderOpenDocumentOptions result = Clone();
        if (strict) {
            result._maxImageAssets ??= 512;
            result._maxImageBytes ??= 32L * 1024 * 1024;
            result._maxTotalImageBytes ??= 128L * 1024 * 1024;
            result._maxLinks ??= 4096;
            result._maxRichBlocks ??= 65_536;
            result.SheetColumns = 256;
        } else {
            IReadOnlyList<string> entries = document.PackageEntries;
            result._xmlBytes = new[] { "content.xml", "styles.xml" }.Where(entries.Contains).Sum(document.GetPackageEntryLength);
        }
        return result;
    }

    /// <summary>Sheet cells kept from one document. A small file can repeat one filled row a million times, so the grid is cut beyond them.</summary>
    internal int SheetCells => (int)Math.Min(int.MaxValue, 4_000_000 + _xmlBytes / 16);

    /// <summary>Columns kept from one sheet; Calc and Excel have no more.</summary>
    internal int SheetColumns { get; private set; } = 16_384;

    internal ReaderOpenDocumentOptions Clone() => new ReaderOpenDocumentOptions {
        SheetName = SheetName,
        A1Range = A1Range,
        HasHeaderRow = HasHeaderRow,
        IncludeSpeakerNotes = IncludeSpeakerNotes,
        MaxDrawingPages = MaxDrawingPages,
        _maxImageAssets = _maxImageAssets,
        _maxImageBytes = _maxImageBytes,
        _maxTotalImageBytes = _maxTotalImageBytes,
        _maxLinks = _maxLinks,
        _maxLinkCharacters = _maxLinkCharacters,
        _maxRichBlocks = _maxRichBlocks,
        _xmlBytes = _xmlBytes,
        SheetColumns = SheetColumns,
        _maxXmlCharacters = _maxXmlCharacters,
        HasExplicitXmlLimit = HasExplicitXmlLimit,
        _maxExtractedCharacters = _maxExtractedCharacters
    };
}
