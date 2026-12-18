namespace OfficeIMO.Word.Legacy;

/// <summary>A recovered paragraph or table in source order.</summary>
internal abstract class WordProcessorBlockContent {
    internal WordProcessorBlockContent() { }

    internal static WordProcessorBlockContent From(LegacyWordBlock block) => block switch {
        LegacyWordParagraph paragraph => new WordProcessorParagraphContent(paragraph),
        LegacyWordTable table => new WordProcessorTableContent(table),
        _ => throw new InvalidOperationException("Unknown legacy Word block.")
    };
}

/// <summary>Describes a recovered table. Formatting outside the qualified profile is reported as loss.</summary>
internal sealed class WordProcessorTableContent : WordProcessorBlockContent {
    internal WordProcessorTableContent(LegacyWordTable source) {
        ColumnWidths = source.ColumnWidthsPoints.ConvertAll(static width => global::OfficeIMO.OfficeLength.Points(width)).AsReadOnly();
        Rows = source.Rows.ConvertAll(row => new WordProcessorTableRowContent(row)).AsReadOnly();
    }
    /// <summary>Gets explicitly recovered column widths.</summary>
    public IReadOnlyList<global::OfficeIMO.OfficeLength> ColumnWidths { get; }
    /// <summary>Gets rows in source order.</summary>
    public IReadOnlyList<WordProcessorTableRowContent> Rows { get; }
}

/// <summary>Describes a recovered table row.</summary>
internal sealed class WordProcessorTableRowContent {
    internal WordProcessorTableRowContent(LegacyWordTableRow source) {
        IsHeader = source.IsHeader;
        Cells = source.Cells.ConvertAll(cell => new WordProcessorTableCellContent(cell)).AsReadOnly();
    }
    /// <summary>Gets whether the source marks this row as a repeated header.</summary>
    public bool IsHeader { get; }
    /// <summary>Gets cells in source order.</summary>
    public IReadOnlyList<WordProcessorTableCellContent> Cells { get; }
}

/// <summary>Describes a recovered table cell and its formatted paragraphs.</summary>
internal sealed class WordProcessorTableCellContent {
    internal WordProcessorTableCellContent(LegacyWordTableCell source) {
        ColumnSpan = source.ColumnSpan;
        Paragraphs = source.Paragraphs.ConvertAll(paragraph => new WordProcessorParagraphContent(paragraph)).AsReadOnly();
    }
    /// <summary>Gets the number of source grid columns occupied by this cell.</summary>
    public int ColumnSpan { get; }
    /// <summary>Gets recovered paragraphs.</summary>
    public IReadOnlyList<WordProcessorParagraphContent> Paragraphs { get; }
}

/// <summary>Identifies pages to which a recovered header or footer applies.</summary>
internal enum WordProcessorHeaderFooterOccurrence {
    /// <summary>All pages.</summary>
    All,
    /// <summary>Odd pages.</summary>
    Odd,
    /// <summary>Even pages.</summary>
    Even
}

/// <summary>Describes a recovered running header or footer.</summary>
internal sealed class WordProcessorHeaderFooterContent {
    internal WordProcessorHeaderFooterContent(LegacyWordHeaderFooter source) {
        IsFooter = source.IsFooter;
        Occurrence = source.Occurrence;
        Paragraphs = source.Paragraphs.ConvertAll(paragraph => new WordProcessorParagraphContent(paragraph)).AsReadOnly();
    }
    /// <summary>Gets whether this is a footer rather than a header.</summary>
    public bool IsFooter { get; }
    /// <summary>Gets applicable pages.</summary>
    public WordProcessorHeaderFooterOccurrence Occurrence { get; }
    /// <summary>Gets recovered formatted paragraphs.</summary>
    public IReadOnlyList<WordProcessorParagraphContent> Paragraphs { get; }
}

/// <summary>A source-ordered section with recovered page geometry and running stories.</summary>
internal sealed class WordProcessorSectionContent {
    internal WordProcessorSectionContent(LegacyWordSection source,
        Dictionary<LegacyWordHeaderFooter, WordProcessorHeaderFooterContent> sharedStories) {
        Blocks = Array.AsReadOnly(source.Blocks.Select(WordProcessorBlockContent.From).ToArray());
        HeadersAndFooters = source.HeadersAndFooters.ConvertAll(story => {
            if (!sharedStories.TryGetValue(story, out WordProcessorHeaderFooterContent? content)) {
                content = new WordProcessorHeaderFooterContent(story);
                sharedStories.Add(story, content);
            }
            return content;
        }).AsReadOnly();
        PageWidth = source.WidthPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.WidthPoints.Value) : null;
        PageHeight = source.HeightPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.HeightPoints.Value) : null;
        MarginLeft = source.LeftPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.LeftPoints.Value) : null;
        MarginRight = source.RightPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.RightPoints.Value) : null;
        MarginTop = source.TopPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.TopPoints.Value) : null;
        MarginBottom = source.BottomPoints.HasValue ? global::OfficeIMO.OfficeLength.Points(source.BottomPoints.Value) : null;
        StartsNewPage = source.StartsNewPage;
    }
    /// <summary>Gets paragraphs and tables in source order.</summary>
    public IReadOnlyList<WordProcessorBlockContent> Blocks { get; }
    /// <summary>Gets the running stories effective in this section.</summary>
    public IReadOnlyList<WordProcessorHeaderFooterContent> HeadersAndFooters { get; }
    /// <summary>Gets an explicitly recovered page width.</summary>
    public global::OfficeIMO.OfficeLength? PageWidth { get; }
    /// <summary>Gets an explicitly recovered page height.</summary>
    public global::OfficeIMO.OfficeLength? PageHeight { get; }
    /// <summary>Gets an explicitly recovered left margin.</summary>
    public global::OfficeIMO.OfficeLength? MarginLeft { get; }
    /// <summary>Gets an explicitly recovered right margin.</summary>
    public global::OfficeIMO.OfficeLength? MarginRight { get; }
    /// <summary>Gets an explicitly recovered top margin.</summary>
    public global::OfficeIMO.OfficeLength? MarginTop { get; }
    /// <summary>Gets an explicitly recovered bottom margin.</summary>
    public global::OfficeIMO.OfficeLength? MarginBottom { get; }
    /// <summary>Gets whether the section begins on a new page.</summary>
    public bool StartsNewPage { get; }
}
