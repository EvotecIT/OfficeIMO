namespace OfficeIMO.Rtf;

/// <summary>
/// Semantic RTF section containing ordered document blocks and section-level page layout.
/// </summary>
public sealed partial class RtfSection {
    private List<IRtfBlock> _blocks = new List<IRtfBlock>();
    private List<RtfSectionColumn> _columns = new List<RtfSectionColumn>();
    private RtfDocument? _document;

    internal RtfSection(RtfDocument? document = null) {
        _document = document;
    }

    /// <summary>Ordered blocks contained by the section.</summary>
    public IReadOnlyList<IRtfBlock> Blocks => _blocks.AsReadOnly();

    /// <summary>Section page size, margins, and orientation.</summary>
    public RtfPageSetup PageSetup { get; private set; } = new RtfPageSetup();

    /// <summary>Section-level footnote and endnote numbering settings.</summary>
    public RtfNoteSettings NoteSettings { get; private set; } = new RtfNoteSettings();

    /// <summary>Section break behavior.</summary>
    public RtfSectionBreakKind BreakKind { get; set; } = RtfSectionBreakKind.NextPage;

    /// <summary>Number of text columns in the section.</summary>
    public int? ColumnCount { get; set; }

    /// <summary>Space between section columns.</summary>
    public OfficeLength? ColumnSpace { get; set; }

    /// <summary>Whether a vertical separator line is shown between columns.</summary>
    public bool ColumnSeparator { get; set; }

    /// <summary>Unequal section column definitions in section order.</summary>
    public IReadOnlyList<RtfSectionColumn> Columns => _columns.AsReadOnly();

    /// <summary>Section line-numbering settings.</summary>
    public RtfLineNumbering LineNumbering { get; private set; } = new RtfLineNumbering();

    /// <summary>Vertical text alignment for pages in the section.</summary>
    public OfficeSectionVerticalAlignment? VerticalAlignment { get; set; }

    /// <summary>Section text direction represented by <c>\ltrsect</c> or <c>\rtlsect</c>.</summary>
    public RtfTextDirection? Direction { get; set; }

    /// <summary>Sets vertical text alignment for pages in the section.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfSection SetVerticalAlignment(OfficeSectionVerticalAlignment? alignment) {
        VerticalAlignment = alignment;
        return this;
    }

    /// <summary>Sets the section text direction.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfSection SetDirection(RtfTextDirection? direction) {
        Direction = direction;
        return this;
    }

    /// <summary>Adds an unequal section column definition.</summary>
    public RtfSectionColumn AddColumn(OfficeLength? width = null, OfficeLength? spaceAfter = null) {
        var column = new RtfSectionColumn(width, spaceAfter);
        _columns.Add(column);
        return column;
    }

    /// <summary>Clears unequal section column definitions.</summary>
    public RtfSection ClearColumns() {
        _columns.Clear();
        return this;
    }

    /// <summary>Adds a paragraph to the section.</summary>
    public RtfParagraph AddParagraph(string? text = null) {
        var paragraph = new RtfParagraph();
        if (!string.IsNullOrEmpty(text)) {
            paragraph.AddText(text!);
        }

        _blocks.Add(paragraph);
        _document?.RegisterSectionBlock(this, paragraph);
        return paragraph;
    }

    /// <summary>Adds a table block to the section.</summary>
    public RtfTable AddTable(int rows, int columns) {
        if (rows < 0) throw new ArgumentOutOfRangeException(nameof(rows), "Row count cannot be negative.");
        if (columns <= 0) throw new ArgumentOutOfRangeException(nameof(columns), "Column count must be greater than zero.");

        var table = new RtfTable();
        const int defaultColumnWidthTwips = 2400;
        for (int rowIndex = 0; rowIndex < rows; rowIndex++) {
            RtfTableRow row = table.AddRow();
            for (int columnIndex = 0; columnIndex < columns; columnIndex++) {
                row.AddCell(RtfNativeUnits.FromTwips((columnIndex + 1) * defaultColumnWidthTwips));
            }
        }

        _blocks.Add(table);
        _document?.RegisterSectionBlock(this, table);
        return table;
    }

    /// <summary>Adds a picture from an image file; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="path">The image file.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
#pragma warning disable RS0026 // Each overload takes a different image source, so calls stay unambiguous.
    public RtfImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) =>
        AddImage(RtfImage.ReadAll(path), width, height, options);

    /// <summary>Adds a picture read from a stream; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="stream">The image stream, read from its current position. It stays open.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    public RtfImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) =>
        AddImage(RtfImage.ReadAll(stream), width, height, options);

    /// <summary>Adds a picture from encoded image bytes; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="bytes">The encoded image.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    public RtfImage AddImage(byte[] bytes, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) {
#pragma warning restore RS0026
        var image = RtfImage.Create(bytes, width, height, options);
        _blocks.Add(image);
        _document?.RegisterSectionBlock(this, image);
        return image;
    }

    internal bool HasAnyLayoutValue =>
        PageSetup.HasAnyValue ||
        NoteSettings.HasAnyValue ||
        BreakKind != RtfSectionBreakKind.NextPage ||
        ColumnCount.HasValue ||
        ColumnSpaceTwips.HasValue ||
        ColumnSeparator ||
        _columns.Any(column => column.HasAnyValue) ||
        VerticalAlignment.HasValue ||
        Direction.HasValue ||
        LineNumbering.HasAnyValue;

    internal void AddParsedBlock(IRtfBlock block) {
        _blocks.Add(block ?? throw new ArgumentNullException(nameof(block)));
    }

    internal void ResetLayout() {
        PageSetup.Clear();
        NoteSettings.Clear();
        BreakKind = RtfSectionBreakKind.NextPage;
        ColumnCount = null;
        ColumnSpaceTwips = null;
        ColumnSeparator = false;
        _columns.Clear();
        VerticalAlignment = null;
        Direction = null;
        LineNumbering.Clear();
    }

    internal RtfSectionColumn EnsureColumn(int oneBasedIndex) {
        if (oneBasedIndex <= 0) {
            oneBasedIndex = _columns.Count + 1;
        }

        while (_columns.Count < oneBasedIndex) {
            _columns.Add(new RtfSectionColumn());
        }

        return _columns[oneBasedIndex - 1];
    }
}
