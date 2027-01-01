using OfficeIMO.OpenXml.Internal;


namespace OfficeIMO.Word {
    /// <summary>Detached structural and metadata snapshot of a Word document.</summary>
    public sealed class WordDocumentInfo {
        internal WordDocumentInfo() { }

        private readonly List<WordSectionInfo> _sections = new List<WordSectionInfo>();

        /// <summary>Gets the file path currently associated with the document, when one exists.</summary>
        public string? FilePath { get; internal set; }
        /// <summary>Gets the document title from core properties.</summary>
        public string? Title { get; internal set; }
        /// <summary>Gets the document author from core properties.</summary>
        public string? Author { get; internal set; }
        /// <summary>Gets the document subject from core properties.</summary>
        public string? Subject { get; internal set; }
        /// <summary>Gets document keywords from core properties.</summary>
        public string? Keywords { get; internal set; }
        /// <summary>Gets the detached native statistics captured during inspection, including recorded counts where present.</summary>
        public WordDocumentStatisticsInfo Statistics { get; internal set; } = null!;
        /// <summary>Gets sections in document order.</summary>
        public IReadOnlyList<WordSectionInfo> Sections => _sections;

        internal void AddSection(WordSectionInfo section) {
            ArgumentNullException.ThrowIfNull(section);
            _sections.Add(section);
        }
    }

    /// <summary>Page setup, headers, footers, and body elements for one Word section.</summary>
    public sealed class WordSectionInfo {
        internal WordSectionInfo() { }

        private readonly List<WordBlockInfo> _elements = new List<WordBlockInfo>();

        /// <summary>Gets the zero-based section index.</summary>
        public int Index { get; internal set; }
        /// <summary>Gets the resolved section-break type, including Word's default when no type was authored.</summary>
        public string? SectionBreakType { get; internal set; }
        /// <summary>Gets page orientation.</summary>
        public string? Orientation { get; internal set; }
        /// <summary>Gets page width.</summary>
        public OfficeLength? PageWidth { get; internal set; }
        /// <summary>Gets page height.</summary>
        public OfficeLength? PageHeight { get; internal set; }
        /// <summary>Gets the top page margin.</summary>
        public OfficeLength? MarginTop { get; internal set; }
        /// <summary>Gets the bottom page margin.</summary>
        public OfficeLength? MarginBottom { get; internal set; }
        /// <summary>Gets the left page margin.</summary>
        public OfficeLength? MarginLeft { get; internal set; }
        /// <summary>Gets the right page margin.</summary>
        public OfficeLength? MarginRight { get; internal set; }
        /// <summary>Gets the header distance from the page edge.</summary>
        public OfficeLength? HeaderMargin { get; internal set; }
        /// <summary>Gets the footer distance from the page edge.</summary>
        public OfficeLength? FooterMargin { get; internal set; }
        /// <summary>Gets the section column count.</summary>
        public int? ColumnCount { get; internal set; }
        /// <summary>Gets spacing between columns.</summary>
        public OfficeLength? ColumnSpacing { get; internal set; }
        /// <summary>Gets whether a rule separates section columns.</summary>
        public bool HasColumnSeparator { get; internal set; }
        /// <summary>Gets the explicit starting page number.</summary>
        public int? PageNumberStart { get; internal set; }
        /// <summary>Gets the number of header parts referenced by the section.</summary>
        public int HeaderCount { get; internal set; }
        /// <summary>Gets the number of footer parts referenced by the section.</summary>
        public int FooterCount { get; internal set; }
        /// <summary>Gets whether the first page uses distinct headers and footers.</summary>
        public bool DifferentFirstPage { get; internal set; }
        /// <summary>Gets whether the section uses an explicit or inherited even-page header or footer while the document-wide odd/even setting is enabled.</summary>
        public bool DifferentOddAndEvenPages { get; internal set; }
        /// <summary>Whether the document-wide odd/even header setting is enabled, even when this section has no even-page part.</summary>
        public bool DocumentOddEvenSettingEnabled { get; internal set; }
        /// <summary>Whether this section explicitly references a default header.</summary>
        public bool HasExplicitDefaultHeader { get; internal set; }
        /// <summary>Whether this section explicitly references a default footer.</summary>
        public bool HasExplicitDefaultFooter { get; internal set; }
        /// <summary>Whether this section explicitly references a first-page header.</summary>
        public bool HasExplicitFirstHeader { get; internal set; }
        /// <summary>Whether this section explicitly references a first-page footer.</summary>
        public bool HasExplicitFirstFooter { get; internal set; }
        /// <summary>Whether this section explicitly references an even-page header.</summary>
        public bool HasExplicitEvenHeader { get; internal set; }
        /// <summary>Whether this section explicitly references an even-page footer.</summary>
        public bool HasExplicitEvenFooter { get; internal set; }
        /// <summary>Gets the default header snapshot.</summary>
        public WordHeaderFooterInfo? DefaultHeader { get; internal set; }
        /// <summary>Gets the default footer snapshot.</summary>
        public WordHeaderFooterInfo? DefaultFooter { get; internal set; }
        /// <summary>Gets the first-page header snapshot.</summary>
        public WordHeaderFooterInfo? FirstHeader { get; internal set; }
        /// <summary>Gets the first-page footer snapshot.</summary>
        public WordHeaderFooterInfo? FirstFooter { get; internal set; }
        /// <summary>Gets the even-page header snapshot.</summary>
        public WordHeaderFooterInfo? EvenHeader { get; internal set; }
        /// <summary>Gets the even-page footer snapshot.</summary>
        public WordHeaderFooterInfo? EvenFooter { get; internal set; }
        /// <summary>Gets body paragraphs and tables in document order.</summary>
        public IReadOnlyList<WordBlockInfo> Elements => _elements;

        internal void ReserveElements(int count) => _elements.Capacity = Math.Max(_elements.Count, count);

        internal void AddElement(WordBlockInfo element) {
            ArgumentNullException.ThrowIfNull(element);
            _elements.Add(element);
        }
    }

    /// <summary>Base snapshot for an ordered Word body element.</summary>
    public abstract class WordBlockInfo {
        /// <summary>Initializes a block with its stable kind name.</summary>
        protected WordBlockInfo(string kind) {
            Kind = kind ?? throw new ArgumentNullException(nameof(kind));
        }

        /// <summary>Gets the stable block kind, such as <c>paragraph</c> or <c>table</c>.</summary>
        public string Kind { get; }
        /// <summary>Gets the zero-based order within the containing story.</summary>
        public int Order { get; internal set; }
    }

    /// <summary>A file of another format that Word shows in place (<c>w:altChunk</c>). Only the Reader's inspection lists it.</summary>
    internal sealed class WordEmbeddedDocumentInfo : WordBlockInfo {
        private readonly Func<WordEmbeddedDocument> _open;

        internal WordEmbeddedDocumentInfo(Func<WordEmbeddedDocument> open) : base("embedded-document") => _open = open;

        /// <summary>Resolves the part that holds the file. Fails when the part is missing.</summary>
        internal WordEmbeddedDocument Open() => _open();

        /// <summary>The text a reader found in the file.</summary>
        internal string Text { get; set; } = string.Empty;
    }

    /// <summary>Text, formatting, list, border, bookmark, and pagination state for one paragraph.</summary>
    public sealed class WordParagraphInfo : WordBlockInfo {
        /// <summary>The markup of the paragraph, for a converter.</summary>
        internal OfficeXmlNode Source { get; set; }
        /// <summary>The numbering level of a list item, for a converter.</summary>
        internal WordDocumentTraversal.ListInfo? NumberingLevel { get; set; }
        internal int? AuthoredHeadingLevel { get; set; }
        /// <summary>The charts and diagrams of the paragraph, for the Reader.</summary>
        internal IReadOnlyList<WordGraphicText> Graphics { get; set; } = Array.Empty<WordGraphicText>();
        // Most paragraphs are not list items, and text reads take no formatting, so each group is created when first set.
        private List<WordRunInfo>? _runs;
        private List<WordInlineFieldInfo>? _fields;
        private List<WordTabStopInfo>? _tabStops;
        private ListDetails? _list;
        private FormattingDetails? _format;

        private ListDetails List => _list ??= new ListDetails();
        private FormattingDetails Format => _format ??= new FormattingDetails();

        internal WordParagraphInfo() : base("paragraph") {
        }

        /// <summary>Gets text extracted from the paragraph's runs, including text hidden by run formatting.</summary>
        public string Text { get; internal set; } = string.Empty;
        /// <summary>Gets the applied paragraph style identifier.</summary>
        public string? StyleId { get; internal set; }
        /// <summary>Gets the OfficeIMO built-in paragraph-style classification, or the document style name for a custom classification when available; otherwise <c>Custom</c>.</summary>
        public string? StyleName { get; internal set; }
        /// <summary>Gets whether the paragraph participates in numbering.</summary>
        public bool IsListItem { get; internal set; }
        /// <summary>Gets whether list numbering is ordered, or <see langword="null"/> when not resolved.</summary>
        public bool? IsOrderedList {
            get => _list?.IsOrderedList;
            internal set => List.IsOrderedList = value;
        }
        /// <summary>Gets the zero-based list nesting level.</summary>
        public int? ListLevel {
            get => _list?.ListLevel;
            internal set => List.ListLevel = value;
        }
        /// <summary>Gets the resolved portable marker text, without its following tab or space, for a body or header/footer list item. An invisible marker is empty; an unresolved or non-list paragraph returns <see langword="null"/>.</summary>
        public string? ListMarker {
            get => _list?.ListMarker;
            internal set => List.ListMarker = value;
        }
        internal WordNumberFormat? CounterFormat {
            get => _list?.CounterFormat;
            set => List.CounterFormat = value;
        }
        internal string? CounterPattern {
            get => _list?.CounterPattern;
            set => List.CounterPattern = value;
        }
        internal WordListLevelSuffix? CounterSeparator {
            get => _list?.CounterSeparator;
            set => List.CounterSeparator = value;
        }
        /// <summary>Gets the resolved ordered-list counter at this nesting level, accounting for continuation and explicit restarts, or <see langword="null"/> for unordered or unresolved paragraphs.</summary>
        public int? ListIndex {
            get => _list?.ListIndex;
            internal set => List.ListIndex = value;
        }
        /// <summary>Gets the OfficeIMO list-style classification.</summary>
        public string? ListStyleName {
            get => _list?.ListStyleName;
            internal set => List.ListStyleName = value;
        }
        /// <summary>Gets the paragraph alignment authored directly on the paragraph, without resolving inherited styles.</summary>
        public OfficeAlignment? Alignment {
            get => _format?.Alignment;
            internal set => Format.Alignment = value;
        }
        /// <summary>Gets the Word-specific justification variant, such as kashida elongation, authored with the alignment.</summary>
        public WordJustificationVariant? JustificationVariant {
            get => _format?.JustificationVariant;
            internal set => Format.JustificationVariant = value;
        }
        /// <summary>Gets leading indentation.</summary>
        public OfficeLength? IndentStart {
            get => _format?.IndentStart;
            internal set => Format.IndentStart = value;
        }
        /// <summary>Gets trailing indentation.</summary>
        public OfficeLength? IndentEnd {
            get => _format?.IndentEnd;
            internal set => Format.IndentEnd = value;
        }
        /// <summary>Gets first-line indentation.</summary>
        public OfficeLength? FirstLineIndent {
            get => _format?.FirstLineIndent;
            internal set => Format.FirstLineIndent = value;
        }
        /// <summary>Gets hanging indentation of lines after the first.</summary>
        public OfficeLength? HangingIndent {
            get => _format?.HangingIndent;
            internal set => Format.HangingIndent = value;
        }
        /// <summary>Gets spacing above the paragraph.</summary>
        public OfficeLength? SpaceAbove {
            get => _format?.SpaceAbove;
            internal set => Format.SpaceAbove = value;
        }
        /// <summary>Gets spacing below the paragraph.</summary>
        public OfficeLength? SpaceBelow {
            get => _format?.SpaceBelow;
            internal set => Format.SpaceBelow = value;
        }
        /// <summary>Gets the raw Word line-spacing value.</summary>
        internal int? LineSpacingValue {
            get => _format?.LineSpacingValue;
            set => Format.LineSpacingValue = value;
        }
        /// <summary>Gets the authored line-spacing rule.</summary>
        internal string? LineSpacingRule {
            get => _format?.LineSpacingRule;
            set => Format.LineSpacingRule = value;
        }
        /// <summary>Gets directly authored spacing in line multiples or physical height.</summary>
        public OfficeLineSpacing? LineSpacing {
            get => _format?.LineSpacing;
            internal set => Format.LineSpacing = value;
        }
        /// <summary>Gets the authored paragraph-shading fill color; automatic fills read as <see langword="null"/>.</summary>
        public OfficeColor? ParagraphFillColor {
            get => _format?.ParagraphFillColor;
            internal set => Format.ParagraphFillColor = value;
        }
        /// <summary>Paragraph shading pattern, when explicitly authored.</summary>
        public WordShadingPattern? ShadingPattern {
            get => _format?.ShadingPattern;
            internal set => Format.ShadingPattern = value;
        }
        /// <summary>Gets the left paragraph border.</summary>
        public WordParagraphBorderInfo? LeftBorder {
            get => _format?.LeftBorder;
            internal set => Format.LeftBorder = value;
        }
        /// <summary>Gets the right paragraph border.</summary>
        public WordParagraphBorderInfo? RightBorder {
            get => _format?.RightBorder;
            internal set => Format.RightBorder = value;
        }
        /// <summary>Gets the top paragraph border.</summary>
        public WordParagraphBorderInfo? TopBorder {
            get => _format?.TopBorder;
            internal set => Format.TopBorder = value;
        }
        /// <summary>Gets the bottom paragraph border.</summary>
        public WordParagraphBorderInfo? BottomBorder {
            get => _format?.BottomBorder;
            internal set => Format.BottomBorder = value;
        }
        /// <summary>Gets directly authored right-to-left layout without resolving paragraph styles.</summary>
        public bool IsRightToLeft {
            get => _format?.IsRightToLeft ?? false;
            internal set => Format.IsRightToLeft = value;
        }
        /// <summary>Gets directly authored keep-with-next formatting without resolving paragraph styles.</summary>
        public bool KeepWithNext {
            get => _format?.KeepWithNext ?? false;
            internal set => Format.KeepWithNext = value;
        }
        /// <summary>Gets directly authored keep-lines-together formatting without resolving paragraph styles.</summary>
        public bool KeepLinesTogether {
            get => _format?.KeepLinesTogether ?? false;
            internal set => Format.KeepLinesTogether = value;
        }
        /// <summary>Gets directly authored widow and orphan control without resolving paragraph styles.</summary>
        public bool AvoidWidowAndOrphan {
            get => _format?.AvoidWidowAndOrphan ?? false;
            internal set => Format.AvoidWidowAndOrphan = value;
        }
        /// <summary>Gets directly authored page-break-before formatting without resolving paragraph styles.</summary>
        public bool PageBreakBefore {
            get => _format?.PageBreakBefore ?? false;
            internal set => Format.PageBreakBefore = value;
        }
        /// <summary>Gets the first bookmark name associated with the paragraph.</summary>
        public string? BookmarkName { get; internal set; }
        /// <summary>Gets the first bookmark identifier associated with the paragraph.</summary>
        public int? BookmarkId { get; internal set; }
        /// <summary>Gets text runs in source order.</summary>
        public IReadOnlyList<WordRunInfo> Runs => _runs ?? (IReadOnlyList<WordRunInfo>)Array.Empty<WordRunInfo>();
        /// <summary>Simple fields and their positions among the paragraph's ordinary runs.</summary>
        public IReadOnlyList<WordInlineFieldInfo> InlineFields => _fields ?? (IReadOnlyList<WordInlineFieldInfo>)Array.Empty<WordInlineFieldInfo>();
        /// <summary>
        /// The paragraph's runs with the result of each simple field in its place. <see cref="Runs"/> alone leaves field
        /// results out, so a consumer that has no field of its own to write reads these.
        /// </summary>
        internal IEnumerable<WordRunInfo> RunsWithFieldResults => _fields == null ? Runs : ReadRunsWithFieldResults(_fields);

        private IEnumerable<WordRunInfo> ReadRunsWithFieldResults(List<WordInlineFieldInfo> fields) {
            int field = 0;
            for (int index = 0; index <= Runs.Count; index++) {
                for (; field < fields.Count && fields[field].RunIndex == index; field++) {
                    foreach (WordRunInfo run in fields[field].ResultRuns) yield return run;
                }
                if (index < Runs.Count) yield return Runs[index];
            }
        }

        /// <summary>Gets explicit paragraph tab stops.</summary>
        public IReadOnlyList<WordTabStopInfo> TabStops => _tabStops ?? (IReadOnlyList<WordTabStopInfo>)Array.Empty<WordTabStopInfo>();

        internal void AddRun(WordRunInfo run) {
            ArgumentNullException.ThrowIfNull(run);
            (_runs ??= new List<WordRunInfo>()).Add(run);
        }

        internal void AddInlineField(WordInlineFieldInfo field) {
            ArgumentNullException.ThrowIfNull(field);
            (_fields ??= new List<WordInlineFieldInfo>()).Add(field);
        }

        internal void AddTabStop(WordTabStopInfo tabStop) {
            ArgumentNullException.ThrowIfNull(tabStop);
            (_tabStops ??= new List<WordTabStopInfo>()).Add(tabStop);
        }

        private sealed class ListDetails {
            internal bool? IsOrderedList;
            internal int? ListLevel;
            internal string? ListMarker;
            internal WordNumberFormat? CounterFormat;
            internal string? CounterPattern;
            internal WordListLevelSuffix? CounterSeparator;
            internal int? ListIndex;
            internal string? ListStyleName;
        }

        private sealed class FormattingDetails {
            internal OfficeAlignment? Alignment;
            internal WordJustificationVariant? JustificationVariant;
            internal OfficeLength? IndentStart;
            internal OfficeLength? IndentEnd;
            internal OfficeLength? FirstLineIndent;
            internal OfficeLength? HangingIndent;
            internal OfficeLength? SpaceAbove;
            internal OfficeLength? SpaceBelow;
            internal int? LineSpacingValue;
            internal string? LineSpacingRule;
            internal OfficeLineSpacing? LineSpacing;
            internal OfficeColor? ParagraphFillColor;
            internal WordShadingPattern? ShadingPattern;
            internal WordParagraphBorderInfo? LeftBorder;
            internal WordParagraphBorderInfo? RightBorder;
            internal WordParagraphBorderInfo? TopBorder;
            internal WordParagraphBorderInfo? BottomBorder;
            internal bool IsRightToLeft;
            internal bool KeepWithNext;
            internal bool KeepLinesTogether;
            internal bool AvoidWidowAndOrphan;
            internal bool PageBreakBefore;
        }
    }

    /// <summary>A simple Word field in a paragraph's inline order.</summary>
    public sealed class WordInlineFieldInfo {
        internal WordInlineFieldInfo() { }

        /// <summary>The displayed result as runs; empty for a field inside another field's instruction.</summary>
        internal IReadOnlyList<WordRunInfo> ResultRuns { get; set; } = Array.Empty<WordRunInfo>();

        /// <summary>Number of ordinary runs before this field.</summary>
        public int RunIndex { get; internal set; }
        /// <summary>Raw field instruction.</summary>
        public string Instruction { get; internal set; } = string.Empty;
        /// <summary>Cached displayed result.</summary>
        public string ResultText { get; internal set; } = string.Empty;
        /// <summary>Whether the field is locked.</summary>
        public bool IsLocked { get; internal set; }
        /// <summary>Whether the cached value is marked for refresh.</summary>
        public bool IsDirty { get; internal set; }
        /// <summary>Whether the result contains content beyond plain text runs.</summary>
        public bool HasUnsupportedResultContent { get; internal set; }
        /// <summary>Whether the result is text alone, formatted or not.</summary>
        internal bool HasOnlyTextResult { get; set; }
        /// <summary>Whether the cached result has direct run formatting that may be lost when flattened.</summary>
        public bool HasFormattedResult { get; internal set; }
        /// <summary>Whether the field is nested in markup that cannot be represented as a native ODT field.</summary>
        public bool HasUnsupportedContainer { get; internal set; }
        /// <summary>External hyperlink containing this field, when present.</summary>
        public string? HyperlinkUri { get; internal set; }
        /// <summary>Bookmark target of the hyperlink containing this field, when present.</summary>
        public string? HyperlinkAnchor { get; internal set; }
        /// <summary>Whether the field belongs to a complex field instruction rather than its displayed result.</summary>
        public bool IsHiddenInstructionContent { get; internal set; }
    }

    /// <summary>Extracted text, character formatting, links, notes, and images for one Word run.</summary>
    public sealed class WordRunInfo {
        /// <summary>The run itself, for a converter.</summary>
        internal WordParagraph? Source { get; set; }
        internal WordRunInfo() { }

        internal IReadOnlyDictionary<int, WordBreakType>? NonTextBreaks { get; set; }
        /// <summary>How many equations the text stands for; 0 for an ordinary run.</summary>
        internal int EquationCount { get; set; }
        internal IReadOnlyList<WordPositionedImageSnapshot> PositionedImages { get; set; } = Array.Empty<WordPositionedImageSnapshot>();
        /// <summary>Gets text extracted from the run, including text hidden by run formatting.</summary>
        public string Text { get; internal set; } = string.Empty;
        /// <summary>Gets whether bold formatting is authored directly on the run.</summary>
        public bool Bold { get; internal set; }
        /// <summary>Gets whether italic formatting is authored directly on the run.</summary>
        public bool Italic { get; internal set; }
        /// <summary>Gets whether underline formatting is authored directly on the run.</summary>
        public bool Underline { get; internal set; }
        /// <summary>Gets the authored underline style.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle { get; internal set; }
        /// <summary>Gets whether single or double strikethrough is authored directly on the run.</summary>
        public bool Strikethrough => StrikethroughStyle != OfficeTextDecorationStyle.None;
        /// <summary>Gets the strike-through pattern authored directly on the run.</summary>
        public OfficeTextDecorationStyle StrikethroughStyle { get; internal set; }
        /// <summary>Gets the directly authored run font size with Word's native half-point precision.</summary>
        public OfficeLength? FontSize { get; internal set; }
        /// <summary>Gets the font family authored directly on the run, without resolving inherited styles.</summary>
        public string? FontFamily { get; internal set; }
        /// <summary>Gets the text color authored directly on the run; automatic color reads as <see langword="null"/>.</summary>
        public OfficeColor? Color { get; internal set; }
        internal OfficeColor? ResolvedColor { get; set; }
        /// <summary>Gets the named Word highlight color.</summary>
        public WordHighlightColor? Highlight { get; internal set; }
        /// <summary>Gets the background (run-shading fill) color authored directly on the run.</summary>
        public OfficeColor? BackgroundColor { get; internal set; }
        /// <summary>Run shading pattern, when explicitly authored.</summary>
        public WordShadingPattern? RunShadingPattern { get; internal set; }
        /// <summary>Gets the authored baseline position, such as superscript or subscript.</summary>
        public OfficeTextBaseline? Baseline { get; internal set; }
        /// <summary>Gets the effective capitalization, such as all caps or small caps.</summary>
        public OfficeCapitalization Capitalization { get; internal set; }
        /// <summary>Gets whether the run belongs to a hyperlink.</summary>
        public bool IsHyperlink { get; internal set; }
        /// <summary>Gets the external hyperlink URI.</summary>
        public string? HyperlinkUri { get; internal set; }
        /// <summary>Gets the internal bookmark target.</summary>
        public string? HyperlinkAnchor { get; internal set; }
        /// <summary>Gets the referenced footnote content.</summary>
        public WordFootnoteInfo? Footnote { get; internal set; }
        /// <summary>Gets the referenced endnote content.</summary>
        public WordEndnoteInfo? Endnote { get; internal set; }
        /// <summary>Gets the first inline or positioned image encountered in the run.</summary>
        public WordInlineImageInfo? InlineImage { get; internal set; }
    }

    internal sealed class WordPositionedImageSnapshot {
        internal WordPositionedImageSnapshot(int offset, WordInlineImageInfo image) {
            Offset = offset;
            Image = image;
        }
        internal int Offset { get; }
        internal WordInlineImageInfo Image { get; }
    }

    /// <summary>Paragraph content for one referenced Word footnote.</summary>
    public sealed class WordFootnoteInfo {
        internal WordFootnoteInfo() { }

        private readonly List<WordParagraphInfo> _paragraphs = new List<WordParagraphInfo>();

        /// <summary>Gets the footnote identifier from the reference element.</summary>
        public long? ReferenceId { get; internal set; }
        /// <summary>Gets footnote paragraphs in source order.</summary>
        public IReadOnlyList<WordParagraphInfo> Paragraphs => _paragraphs;

        internal void AddParagraph(WordParagraphInfo paragraph) {
            ArgumentNullException.ThrowIfNull(paragraph);
            _paragraphs.Add(paragraph);
        }
    }

    /// <summary>Paragraph content for one referenced Word endnote.</summary>
    public sealed class WordEndnoteInfo {
        internal WordEndnoteInfo() { }

        private readonly List<WordParagraphInfo> _paragraphs = new List<WordParagraphInfo>();

        /// <summary>Gets the endnote identifier from the reference element.</summary>
        public long? ReferenceId { get; internal set; }
        /// <summary>Gets endnote paragraphs in source order.</summary>
        public IReadOnlyList<WordParagraphInfo> Paragraphs => _paragraphs;

        internal void AddParagraph(WordParagraphInfo paragraph) {
            ArgumentNullException.ThrowIfNull(paragraph);
            _paragraphs.Add(paragraph);
        }
    }

    /// <summary>Embedded image content, dimensions, accessibility text, and layout.</summary>
    public sealed class WordInlineImageInfo {
        internal WordInlineImageInfo() { }

        /// <summary>Gets available image-origin text, such as a caller-supplied path or file name, a linked URI, or no value for package-loaded images.</summary>
        public string? FilePath { get; internal set; }
        /// <summary>Gets the image file name.</summary>
        public string? FileName { get; internal set; }
        /// <summary>Gets the image MIME type inferred from the available file name or path extension, or <see langword="null"/> when it cannot be inferred.</summary>
        public string? ContentType { get; internal set; }
        /// <summary>Gets embedded image bytes, or null for external images and snapshots that explicitly omit image payloads.</summary>
        public byte[]? Bytes { get; internal set; }
        /// <summary>Gets image alternative text.</summary>
        public string? AltText { get; internal set; }
        /// <summary>Gets the image's accessible title.</summary>
        public string? AltTextTitle { get; internal set; }
        /// <summary>Gets the rendered image width.</summary>
        public OfficeLength? Width { get; internal set; }
        /// <summary>Gets the rendered image height.</summary>
        public OfficeLength? Height { get; internal set; }
        /// <summary>Gets whether the image is inline with text instead of anchored.</summary>
        public bool IsInline { get; internal set; }
        /// <summary>Gets the text-wrapping mode for an anchored image.</summary>
        public string? WrapText { get; internal set; }

        internal WordImage? Source { get; set; }
    }

    /// <summary>Ordered paragraphs and tables from one header or footer part.</summary>
    public sealed class WordHeaderFooterInfo {
        internal WordHeaderFooterInfo() { }

        private readonly List<WordBlockInfo> _elements = new List<WordBlockInfo>();

        /// <summary>Gets whether the story is a header or footer.</summary>
        public string Kind { get; internal set; } = string.Empty;
        /// <summary>Gets the default, first-page, or even-page variant.</summary>
        public string Variant { get; internal set; } = string.Empty;
        /// <summary>Gets the number of tables in the story.</summary>
        public int TableCount { get; internal set; }
        /// <summary>Gets paragraphs and tables in source order.</summary>
        public IReadOnlyList<WordBlockInfo> Elements => _elements;
        /// <summary>Gets paragraph snapshots in source order.</summary>
        public IReadOnlyList<WordParagraphInfo> Paragraphs => _elements.OfType<WordParagraphInfo>().ToList();
        /// <summary>Gets table snapshots in source order.</summary>
        public IReadOnlyList<WordTableInfo> Tables => _elements.OfType<WordTableInfo>().ToList();

        internal void AddElement(WordBlockInfo element) {
            ArgumentNullException.ThrowIfNull(element);
            _elements.Add(element);
        }
    }

    /// <summary>Structure, accessibility metadata, merges, and widths for one Word table.</summary>
    public sealed class WordTableInfo : WordBlockInfo {
        /// <summary>The table itself, for a converter.</summary>
        internal WordTable? Source { get; set; }
        private readonly List<WordTableRowInfo> _rows = new List<WordTableRowInfo>();
        private readonly List<OfficeLength> _columnWidths = new List<OfficeLength>();

        internal WordTableInfo() : base("table") {
        }

        /// <summary>Gets the row count.</summary>
        public int RowCount { get; internal set; }
        /// <summary>Gets the maximum number of physical cell elements in any row; inspect each cell's span for logical layout.</summary>
        public int ColumnCount { get; internal set; }
        internal long LogicalColumnCount { get; set; }

        /// <summary>
        /// The columns the cells take up when each one is placed at its <see cref="WordTableCellInfo.LogicalColumnIndex"/>.
        /// A row with a merged cell has fewer cells than columns, so the cell count of a row does not say where a cell goes.
        /// </summary>
        internal int GridColumnCount {
            get {
                long count = Math.Max(1, _rows.SelectMany(row => row.Cells)
                    .Select(cell => cell.LogicalColumnIndex + Math.Max(1, cell.ColumnSpan)).DefaultIfEmpty(1).Max());
                if (count > MaximumGridColumns)
                    throw new InvalidDataException("A Word table spans " + count + " columns; the export supports up to " + MaximumGridColumns + ".");
                return (int)count;
            }
        }

        // Word stops at 63 columns; anything near this limit is a damaged or hostile file.
        private const int MaximumGridColumns = 4096;
        internal bool HasGridSpans { get; set; }
        /// <summary>Gets the OfficeIMO built-in table-style classification; snapshot creation requires an authored table style identifier to be recognized by the built-in mapping.</summary>
        public string? StyleName { get; internal set; }
        /// <summary>Gets the table title used by assistive technology.</summary>
        public string? Title { get; internal set; }
        /// <summary>Gets the table description used by assistive technology.</summary>
        public string? Description { get; internal set; }
        /// <summary>Gets whether a header row is configured to repeat on subsequent pages.</summary>
        public bool RepeatHeaderRow { get; internal set; }
        /// <summary>Gets whether at least one cell uses explicit horizontal-merge markup; grid-span-only cells do not set this value.</summary>
        public bool HasHorizontalMerges { get; internal set; }
        /// <summary>Gets whether at least one cell spans multiple rows.</summary>
        public bool HasVerticalMerges { get; internal set; }
        /// <summary>Gets rows in source order.</summary>
        public IReadOnlyList<WordTableRowInfo> Rows => _rows;
        /// <summary>Gets authored grid-column widths.</summary>
        public IReadOnlyList<OfficeLength> ColumnWidths => _columnWidths;

        internal void AddRow(WordTableRowInfo row) {
            ArgumentNullException.ThrowIfNull(row);
            _rows.Add(row);
        }

        internal void AddColumnWidth(OfficeLength width) {
            _columnWidths.Add(width);
        }
    }

    /// <summary>Physical cell elements from one table row, in source order.</summary>
    public sealed class WordTableRowInfo {
        internal WordTableRowInfo() { }

        private readonly List<WordTableCellInfo> _cells = new List<WordTableCellInfo>();

        /// <summary>Gets the zero-based row index.</summary>
        public int RowIndex { get; internal set; }
        /// <summary>Gets physical cell elements in source order.</summary>
        public IReadOnlyList<WordTableCellInfo> Cells => _cells;

        internal void AddCell(WordTableCellInfo cell) {
            ArgumentNullException.ThrowIfNull(cell);
            _cells.Add(cell);
        }
    }

    /// <summary>Logical span, borders, shading, and paragraph content for one table cell.</summary>
    public sealed class WordTableCellInfo {
        /// <summary>The cell itself, for a converter.</summary>
        internal WordTableCell? Source { get; set; }
        internal WordTableCellInfo() { }

        private readonly List<WordParagraphInfo> _paragraphs = new List<WordParagraphInfo>();
        private List<WordBlockInfo>? _orderedContent;

        /// <summary>Gets the zero-based physical cell index within the row.</summary>
        public int ColumnIndex { get; internal set; }
        internal long LogicalColumnIndex { get; set; }
        /// <summary>Gets the number of logical columns occupied by the cell.</summary>
        public int ColumnSpan { get; internal set; } = 1;
        /// <summary>Gets the number of logical rows occupied by the cell.</summary>
        public int RowSpan { get; internal set; } = 1;
        /// <summary>Gets the authored cell-shading fill color; automatic fills read as <see langword="null"/>.</summary>
        public OfficeColor? FillColor { get; internal set; }
        /// <summary>Gets the left cell border.</summary>
        public WordTableCellBorderInfo? LeftBorder { get; internal set; }
        /// <summary>Gets the right cell border.</summary>
        public WordTableCellBorderInfo? RightBorder { get; internal set; }
        /// <summary>Gets the top cell border.</summary>
        public WordTableCellBorderInfo? TopBorder { get; internal set; }
        /// <summary>Gets the bottom cell border.</summary>
        public WordTableCellBorderInfo? BottomBorder { get; internal set; }
        /// <summary>Gets whether the cell participates in explicit horizontal-merge markup; a grid-span-only cell does not set this value.</summary>
        public bool HasHorizontalMerge { get; internal set; }
        /// <summary>Gets whether the cell participates in a vertical merge.</summary>
        public bool HasVerticalMerge { get; internal set; }
        /// <summary>Gets cell paragraphs in source order.</summary>
        public IReadOnlyList<WordParagraphInfo> Paragraphs => _paragraphs;
        internal bool HasNestedTables => _orderedContent != null;
        internal IEnumerable<WordBlockInfo> Content => _orderedContent is { } content ? content : _paragraphs;

        internal void AddParagraph(WordParagraphInfo paragraph) {
            ArgumentNullException.ThrowIfNull(paragraph);
            _paragraphs.Add(paragraph);
            _orderedContent?.Add(paragraph);
        }

        internal void AddNestedTable(WordTableInfo table) {
            _orderedContent ??= new List<WordBlockInfo>(_paragraphs);
            _orderedContent.Add(table);
        }
    }

    /// <summary>Style, color, and width of one table-cell border.</summary>
    public sealed class WordTableCellBorderInfo {
        internal WordTableCellBorderInfo() { }

        /// <summary>Gets the authored Word border style.</summary>
        public WordBorderStyle? Style { get; internal set; }
        /// <summary>Gets the authored border color; automatic color reads as <see langword="null"/>.</summary>
        public OfficeColor? Color { get; internal set; }
        /// <summary>Gets the physical border width.</summary>
        public OfficeLength? Size { get; internal set; }
    }

    /// <summary>Style, color, width, and spacing of one paragraph border.</summary>
    public sealed class WordParagraphBorderInfo {
        internal WordParagraphBorderInfo() { }

        /// <summary>Gets the authored Word border style.</summary>
        public WordBorderStyle? Style { get; internal set; }
        /// <summary>Gets the authored border color; automatic color reads as <see langword="null"/>.</summary>
        public OfficeColor? Color { get; internal set; }
        /// <summary>Gets the physical border width.</summary>
        public OfficeLength? Size { get; internal set; }
        /// <summary>Gets spacing between the border and paragraph.</summary>
        public OfficeLength? Space { get; internal set; }
    }

    /// <summary>Alignment, leader, and position of an explicit paragraph tab stop.</summary>
    public sealed class WordTabStopInfo {
        internal WordTabStopInfo() { }

        /// <summary>Gets tab-stop alignment.</summary>
        public WordTabAlignment Alignment { get; internal set; }
        /// <summary>Gets the leader character style.</summary>
        public WordTabLeader Leader { get; internal set; }
        /// <summary>Gets tab position from the leading margin.</summary>
        public OfficeLength Position { get; internal set; }
    }
}
