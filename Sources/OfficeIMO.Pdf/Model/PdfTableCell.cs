namespace OfficeIMO.Pdf;

/// <summary>
/// Represents a table cell with optional Word-like column and row spanning.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class PdfTableCell {
    /// <summary>Creates a table cell with text content, optional column/row spans, optional link metadata, images, and form fields.</summary>
    public PdfTableCell(string? text, int columnSpan = 1, string? linkUri = null, string? linkContents = null, int rowSpan = 1, System.Collections.Generic.IEnumerable<PdfTableCellCheckBox>? checkBoxes = null, System.Collections.Generic.IEnumerable<PdfTableCellFormField>? formFields = null, System.Collections.Generic.IEnumerable<PdfTableCellImage>? images = null, string? linkDestinationName = null, string? namedDestinationName = null) {
        Validate(columnSpan, rowSpan, linkUri, linkDestinationName, linkContents, namedDestinationName);
        Text = text ?? string.Empty;
        Runs = new SingleRunList(PdfTextRun.Create(Text));
        ColumnSpan = columnSpan;
        RowSpan = rowSpan;
        _rare = RareMembers.Create(linkUri, linkDestinationName, namedDestinationName, ResolveLinkContents(linkContents, linkUri, linkDestinationName),
            SnapshotCheckBoxes(checkBoxes, nameof(checkBoxes)), SnapshotFormFields(formFields, nameof(formFields)), SnapshotImages(images, nameof(images)),
            Empty<PdfTableCellParagraph>.List, Array.Empty<IPdfBlock>(), viewport: null);
    }

    internal PdfTableCell(System.Collections.Generic.IEnumerable<PdfTextRun> runs, System.Collections.Generic.IEnumerable<PdfTableCellParagraph>? paragraphs, int columnSpan = 1, string? linkUri = null, string? linkContents = null, int rowSpan = 1, System.Collections.Generic.IEnumerable<PdfTableCellCheckBox>? checkBoxes = null, System.Collections.Generic.IEnumerable<PdfTableCellFormField>? formFields = null, System.Collections.Generic.IEnumerable<PdfTableCellImage>? images = null, string? linkDestinationName = null, string? namedDestinationName = null, bool noWrap = false, PdfTableCellViewport? viewport = null, int textRotation = 0, bool shrinkTextToFit = false, System.Collections.Generic.IEnumerable<IPdfBlock>? blocks = null) {
        Guard.NotNull(runs, nameof(runs));
        Validate(columnSpan, rowSpan, linkUri, linkDestinationName, linkContents, namedDestinationName);
        Runs = SnapshotRuns(runs);
        Text = Runs.Count == 1 ? Runs[0].Text : string.Concat(Runs.Select(run => run.Text));
        ColumnSpan = columnSpan;
        RowSpan = rowSpan;
        _rare = RareMembers.Create(linkUri, linkDestinationName, namedDestinationName, ResolveLinkContents(linkContents, linkUri, linkDestinationName),
            SnapshotCheckBoxes(checkBoxes, nameof(checkBoxes)), SnapshotFormFields(formFields, nameof(formFields)), SnapshotImages(images, nameof(images)),
            SnapshotParagraphs(paragraphs, nameof(paragraphs)), SnapshotBlocks(blocks), viewport);
        if (textRotation != 0 && textRotation != 90 && textRotation != -90)
            throw new ArgumentOutOfRangeException(nameof(textRotation), "Cell text orientation must be horizontal or a quarter turn.");
        _quarterTurns = (sbyte)(textRotation / 90);
        if (viewport != null && (FormFields.Count > 0 || CheckBoxes.Count > 0))
            throw new System.ArgumentException("A table cell viewport does not support interactive form fields; place them separately.", nameof(viewport));
        NoWrap = noWrap;
        ShrinkTextToFit = shrinkTextToFit;
    }

    /// <summary>Cell text content.</summary>
    public string Text { get; }

    /// <summary>Rich text runs for the cell. Plain text cells expose a single unstyled run.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs { get; }

    /// <summary>Number of logical columns covered by this cell.</summary>
    public int ColumnSpan { get; }

    /// <summary>Number of logical rows covered by this cell.</summary>
    public int RowSpan { get; }

    /// <summary>Optional absolute URI or catalog-base-relative URI linked from this cell.</summary>
    public string? LinkUri => _rare?.LinkUri;

    /// <summary>Optional PDF named destination linked from this cell.</summary>
    public string? LinkDestinationName => _rare?.LinkDestinationName;

    /// <summary>Optional PDF named destination defined at this cell.</summary>
    public string? NamedDestinationName => _rare?.NamedDestinationName;

    /// <summary>Optional PDF annotation contents metadata for the cell link.</summary>
    public string? LinkContents => _rare?.LinkContents;

    /// <summary>Simple AcroForm check boxes rendered inside this cell.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfTableCellCheckBox> CheckBoxes => _rare?.CheckBoxes ?? Empty<PdfTableCellCheckBox>.List;

    /// <summary>Simple AcroForm text and choice fields rendered inside this cell.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfTableCellFormField> FormFields => _rare?.FormFields ?? Empty<PdfTableCellFormField>.List;

    /// <summary>Images rendered inside this cell.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfTableCellImage> Images => _rare?.Images ?? Empty<PdfTableCellImage>.List;

    /// <summary>Optional full-cell geometry used to position cell content within a clipped fragment.</summary>
    public PdfTableCellViewport? Viewport => _rare?.Viewport;

    /// <summary>Whether source text lines reduce their font size to fit this cell's width, independently of neighboring cells.</summary>
    public bool ShrinkTextToFit { get; }

    internal System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> Paragraphs => _rare?.Paragraphs ?? Empty<PdfTableCellParagraph>.List;

    internal bool NoWrap { get; }
    internal bool SuppressEmptyLine { get; init; }
    /// <summary>Whether the cell only stands for grid columns its source row leaves out, so it asks for no width or height.</summary>
    internal bool IsGridFiller { get; init; }

    /// <summary>Quarter-turn orientation in PDF coordinates; retained separately from physical cell borders and padding.</summary>
    internal int TextRotation => _quarterTurns * 90;
    private readonly sbyte _quarterTurns;

    /// <summary>Source-resolved flow height of an oriented cell's paragraph mark, independent of turned visible glyph sizes.</summary>
    internal double? OrientedRowTextHeight {
        get => _rare?.OrientedRowTextHeight;
        init {
            if (value.HasValue && (value.Value < 0D || double.IsNaN(value.Value) || double.IsInfinity(value.Value)))
                throw new ArgumentOutOfRangeException(nameof(value), "Oriented row text height must be non-negative and finite.");
            if (_rare != null || value.HasValue) _rare = (_rare ?? RareMembers.Default).WithOrientedRowTextHeight(value);
        }
    }

    /// <summary>Creates a single-column text cell.</summary>
    public static PdfTableCell TextCell(string? text, string? linkUri = null, string? linkContents = null, string? linkDestinationName = null, string? namedDestinationName = null) => new PdfTableCell(text, linkUri: linkUri, linkContents: linkContents, linkDestinationName: linkDestinationName, namedDestinationName: namedDestinationName);

    /// <summary>Creates a rich text cell with optional spans, links, check boxes, form fields and images.</summary>
    public static PdfTableCell RichTextCell(IEnumerable<PdfTextRun> runs, string? linkUri = null,
        string? linkContents = null, string? linkDestinationName = null, string? namedDestinationName = null,
        int columnSpan = 1, int rowSpan = 1, IEnumerable<PdfTableCellCheckBox>? checkBoxes = null,
        IEnumerable<PdfTableCellFormField>? formFields = null, IEnumerable<PdfTableCellImage>? images = null) =>
        new PdfTableCell(runs, null, columnSpan, linkUri, linkContents, rowSpan, checkBoxes, formFields, images, linkDestinationName, namedDestinationName);

    /// <summary>Creates a cell spanning multiple logical columns.</summary>
    public static PdfTableCell Span(string? text, int columnSpan, string? linkUri = null, string? linkContents = null, string? linkDestinationName = null) => new PdfTableCell(text, columnSpan, linkUri, linkContents, linkDestinationName: linkDestinationName);

    /// <summary>Creates a merged cell spanning logical columns and rows.</summary>
    public static PdfTableCell Merge(string? text, int columnSpan = 1, int rowSpan = 1, string? linkUri = null, string? linkContents = null, string? linkDestinationName = null) => new PdfTableCell(text, columnSpan, linkUri, linkContents, rowSpan, linkDestinationName: linkDestinationName);

    /// <summary>Creates a table cell with plain text and simple AcroForm check boxes.</summary>
    public static PdfTableCell WithCheckBoxes(string? text, System.Collections.Generic.IEnumerable<PdfTableCellCheckBox> checkBoxes, int columnSpan = 1, string? linkUri = null, string? linkContents = null, int rowSpan = 1, string? linkDestinationName = null) => new PdfTableCell(text, columnSpan, linkUri, linkContents, rowSpan, checkBoxes, linkDestinationName: linkDestinationName);

    /// <summary>Creates a table cell with plain text and simple AcroForm text or choice fields.</summary>
    public static PdfTableCell WithFormFields(string? text, System.Collections.Generic.IEnumerable<PdfTableCellFormField> formFields, int columnSpan = 1, string? linkUri = null, string? linkContents = null, int rowSpan = 1, System.Collections.Generic.IEnumerable<PdfTableCellCheckBox>? checkBoxes = null, string? linkDestinationName = null) => new PdfTableCell(text, columnSpan, linkUri, linkContents, rowSpan, checkBoxes, formFields, linkDestinationName: linkDestinationName);

    /// <summary>Creates a table cell with plain text and images.</summary>
    public static PdfTableCell WithImages(string? text, System.Collections.Generic.IEnumerable<PdfTableCellImage> images, int columnSpan = 1, string? linkUri = null, string? linkContents = null, int rowSpan = 1, System.Collections.Generic.IEnumerable<PdfTableCellCheckBox>? checkBoxes = null, System.Collections.Generic.IEnumerable<PdfTableCellFormField>? formFields = null, string? linkDestinationName = null) => new PdfTableCell(text, columnSpan, linkUri, linkContents, rowSpan, checkBoxes, formFields, images, linkDestinationName);

    /// <summary>Returns a copy of this cell with a PDF named destination defined at the cell.</summary>
    public PdfTableCell WithNamedDestination(string? namedDestinationName) => new PdfTableCell(Runs, Paragraphs, ColumnSpan, LinkUri, LinkContents, RowSpan, CheckBoxes, FormFields, Images, LinkDestinationName, namedDestinationName, NoWrap, Viewport, TextRotation, ShrinkTextToFit, Blocks) { OrientedRowTextHeight = OrientedRowTextHeight, SuppressEmptyLine = SuppressEmptyLine, IsGridFiller = IsGridFiller };

    /// <summary>
    /// Returns a copy that keeps each cell paragraph on one visual line. When the containing
    /// table enables text shrinking, the renderer reduces the font before clipping.
    /// </summary>
    public PdfTableCell WithNoWrap(bool noWrap = true) => new PdfTableCell(Runs, Paragraphs, ColumnSpan, LinkUri, LinkContents, RowSpan, CheckBoxes, FormFields, Images, LinkDestinationName, NamedDestinationName, noWrap, Viewport, TextRotation, ShrinkTextToFit, Blocks) { OrientedRowTextHeight = OrientedRowTextHeight, SuppressEmptyLine = SuppressEmptyLine, IsGridFiller = IsGridFiller };

    /// <summary>
    /// Returns a copy that fits source text lines to this cell's width without shrinking its neighbors.
    /// The table's <see cref="PdfTableStyle.MinimumShrinkFontSize"/> limits the reduction.
    /// </summary>
    public PdfTableCell WithShrinkTextToFit(bool shrinkTextToFit = true) => new PdfTableCell(Runs, Paragraphs, ColumnSpan, LinkUri, LinkContents, RowSpan, CheckBoxes, FormFields, Images, LinkDestinationName, NamedDestinationName, NoWrap, Viewport, TextRotation, shrinkTextToFit, Blocks) { OrientedRowTextHeight = OrientedRowTextHeight, SuppressEmptyLine = SuppressEmptyLine, IsGridFiller = IsGridFiller };

    /// <summary>Returns a copy that renders the given portion of the full cell, including images. Cells containing check boxes or form fields cannot use a viewport.</summary>
    public PdfTableCell WithViewport(PdfTableCellViewport? viewport) => new PdfTableCell(Runs, Paragraphs, ColumnSpan, LinkUri, LinkContents, RowSpan, CheckBoxes, FormFields, Images, LinkDestinationName, NamedDestinationName, NoWrap, viewport, TextRotation, ShrinkTextToFit, Blocks) { OrientedRowTextHeight = OrientedRowTextHeight, SuppressEmptyLine = SuppressEmptyLine, IsGridFiller = IsGridFiller };

    /// <summary>Copies the cell with every text run passed through <paramref name="replace"/>, keeping run formatting.</summary>
    internal PdfTableCell WithReplacedText(System.Func<string, string> replace) =>
        new PdfTableCell(Runs.Select(run => run.WithText(replace(run.Text))),
            Paragraphs.Select(paragraph => paragraph.WithRuns(paragraph.Runs.Select(run => run.WithText(replace(run.Text))))),
            ColumnSpan, LinkUri, LinkContents, RowSpan, CheckBoxes, FormFields, Images, LinkDestinationName, NamedDestinationName,
            NoWrap, Viewport, TextRotation, ShrinkTextToFit, Blocks) { OrientedRowTextHeight = OrientedRowTextHeight, SuppressEmptyLine = SuppressEmptyLine, IsGridFiller = IsGridFiller };

    /// <summary>The cell with the text that is left for another page or column. Its destination stays with the earlier part.</summary>
    internal PdfTableCell WithRemainingText(System.Collections.Generic.IEnumerable<PdfTextRun> runs, System.Collections.Generic.IEnumerable<PdfTableCellParagraph>? paragraphs) =>
        new PdfTableCell(runs, paragraphs, ColumnSpan, LinkUri, LinkContents, RowSpan, linkDestinationName: LinkDestinationName, noWrap: NoWrap, shrinkTextToFit: ShrinkTextToFit) { IsGridFiller = IsGridFiller };

    internal PdfTableCell Clone() => new PdfTableCell(Runs, Paragraphs, ColumnSpan, LinkUri, LinkContents, RowSpan, CheckBoxes, FormFields, Images, LinkDestinationName, NamedDestinationName, NoWrap, Viewport, TextRotation, ShrinkTextToFit, Blocks) { OrientedRowTextHeight = OrientedRowTextHeight, SuppressEmptyLine = SuppressEmptyLine, IsGridFiller = IsGridFiller };

    private static void Validate(int columnSpan, int rowSpan, string? linkUri, string? linkDestinationName, string? linkContents, string? namedDestinationName) {
        if (columnSpan < 1) {
            throw new System.ArgumentOutOfRangeException(nameof(columnSpan), "Table cell column span must be at least 1.");
        }

        if (rowSpan < 1) {
            throw new System.ArgumentOutOfRangeException(nameof(rowSpan), "Table cell row span must be at least 1.");
        }

        Guard.OptionalUriAction(linkUri, nameof(linkUri));

        if (linkUri != null && linkDestinationName != null) {
            throw new System.ArgumentException("A table cell link can target either a URI or a bookmark, not both.", nameof(linkDestinationName));
        }

        if (linkDestinationName != null) {
            Guard.NotNullOrWhiteSpace(linkDestinationName, nameof(linkDestinationName));
        }

        if (namedDestinationName != null) {
            Guard.NotNullOrWhiteSpace(namedDestinationName, nameof(namedDestinationName));
        }

        if (linkContents != null && !HasLinkTarget(linkUri, linkDestinationName)) {
            throw new System.ArgumentException("Link annotation contents require a link target.", nameof(linkContents));
        }

        if (linkContents != null) {
            Guard.NotNullOrWhiteSpace(linkContents, nameof(linkContents));
        }
    }

    // Most cells hold only text, so they share one empty list of each kind.
    private static class Empty<T> {
        internal static readonly System.Collections.ObjectModel.ReadOnlyCollection<T> List = System.Array.AsReadOnly(System.Array.Empty<T>());
    }

    private string? ResolveLinkContents(string? linkContents, string? linkUri, string? linkDestinationName) =>
        linkContents ?? (HasLinkTarget(linkUri, linkDestinationName) && !string.IsNullOrWhiteSpace(Text) ? Text : null);

    private static bool HasLinkTarget(string? linkUri, string? linkDestinationName) => linkUri != null || linkDestinationName != null;

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfTableCellCheckBox> SnapshotCheckBoxes(System.Collections.Generic.IEnumerable<PdfTableCellCheckBox>? checkBoxes, string paramName) {
        if (checkBoxes == null || ReferenceEquals(checkBoxes, Empty<PdfTableCellCheckBox>.List)) {
            return Empty<PdfTableCellCheckBox>.List;
        }

        var snapshot = new System.Collections.Generic.List<PdfTableCellCheckBox>();
        foreach (PdfTableCellCheckBox checkBox in checkBoxes) {
            if (checkBox == null) {
                throw new System.ArgumentException("Table cell check boxes cannot contain null entries.", paramName);
            }

            snapshot.Add(checkBox.Clone());
        }

        return snapshot.AsReadOnly();
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfTableCellFormField> SnapshotFormFields(System.Collections.Generic.IEnumerable<PdfTableCellFormField>? formFields, string paramName) {
        if (formFields == null || ReferenceEquals(formFields, Empty<PdfTableCellFormField>.List)) {
            return Empty<PdfTableCellFormField>.List;
        }

        var snapshot = new System.Collections.Generic.List<PdfTableCellFormField>();
        foreach (PdfTableCellFormField formField in formFields) {
            if (formField == null) {
                throw new System.ArgumentException("Table cell form fields cannot contain null entries.", paramName);
            }

            snapshot.Add(formField.Clone());
        }

        return snapshot.AsReadOnly();
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfTableCellImage> SnapshotImages(System.Collections.Generic.IEnumerable<PdfTableCellImage>? images, string paramName) {
        if (images == null || ReferenceEquals(images, Empty<PdfTableCellImage>.List)) {
            return Empty<PdfTableCellImage>.List;
        }

        var snapshot = new System.Collections.Generic.List<PdfTableCellImage>();
        foreach (PdfTableCellImage image in images) {
            if (image == null) {
                throw new System.ArgumentException("Table cell images cannot contain null entries.", paramName);
            }

            snapshot.Add(image.Clone());
        }

        return snapshot.AsReadOnly();
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfTableCellParagraph> SnapshotParagraphs(System.Collections.Generic.IEnumerable<PdfTableCellParagraph>? paragraphs, string paramName) {
        if (paragraphs == null || ReferenceEquals(paragraphs, Empty<PdfTableCellParagraph>.List)) {
            return Empty<PdfTableCellParagraph>.List;
        }

        var snapshot = new System.Collections.Generic.List<PdfTableCellParagraph>();
        foreach (PdfTableCellParagraph paragraph in paragraphs) {
            if (paragraph == null) {
                throw new System.ArgumentException("Table cell paragraphs cannot contain null entries.", paramName);
            }

            snapshot.Add(paragraph.Clone());
        }

        return snapshot.AsReadOnly();
    }
}

/// <summary>A border of a cell paragraph: its distance from the text, then its strokes and the gaps between them, from the top down or from left to right.</summary>
internal sealed record PdfTableCellParagraphRule(double Space, IReadOnlyList<double> Strokes, OfficeColor Color) {
    internal double Height => Space + Strokes.Sum();
}

/// <summary>The shading and borders of a cell paragraph. The paragraph's spacing holds the height of its top and bottom borders.</summary>
internal sealed record PdfTableCellParagraphFrame {
    internal OfficeColor? Background { get; init; }

    internal PdfTableCellParagraphRule? Top { get; init; }

    internal PdfTableCellParagraphRule? Bottom { get; init; }

    internal PdfTableCellParagraphRule? Left { get; init; }

    internal PdfTableCellParagraphRule? Right { get; init; }

    /// <summary>The shading and side borders also cover the paragraph's space above, up to the paragraph before it.</summary>
    internal bool JoinsPrevious { get; init; }

    /// <summary>The shading and side borders also cover the paragraph's space below, down to the paragraph after it.</summary>
    internal bool JoinsNext { get; init; }

    /// <summary>The cell stands for a text frame: its last paragraph reaches down to the bottom of the cell, and the shading isn't cut at the sides.</summary>
    internal bool IsTextFrame { get; init; }

    /// <summary>How far the frame starts before the lines painted with it, because of a hanging line painted in an earlier frame.</summary>
    internal double Hanging { get; init; }

    /// <summary>How far the frame reaches past each side of the text, before the space of a side border.</summary>
    internal double SideOutset { get; init; }

    internal double TopHeight => Top?.Height ?? 0D;

    internal double BottomHeight => Bottom?.Height ?? 0D;
}

internal sealed class PdfTableCellParagraph {
    public PdfTableCellParagraph(System.Collections.Generic.IEnumerable<PdfTextRun> runs, global::OfficeIMO.OfficeLength spacingAfter = default, OfficeAlignment? alignment = null, global::OfficeIMO.OfficeLength spacingBefore = default, global::OfficeIMO.OfficeLength leftIndent = default, global::OfficeIMO.OfficeLength rightIndent = default, global::OfficeIMO.OfficeLength firstLineIndent = default, double? lineHeight = null, global::OfficeIMO.OfficeLength? defaultTabStopWidth = null, System.Collections.Generic.IEnumerable<PdfTabStop>? tabStops = null, global::OfficeIMO.OfficeLength? fontSize = null, PdfLineSpacing? lineSpacing = null, bool? widowControl = null, bool keepTogether = false, bool keepWithNext = false, PdfJustificationMode justificationMode = PdfJustificationMode.Words, bool justifyExplicitLineBreaks = false, bool justifyLastLine = false, bool useWordJustificationSpacing = false, bool fitText = false) {
        Guard.NotNull(runs, nameof(runs));
        if (spacingBefore.ToPoints() < 0 || double.IsNaN(spacingBefore.ToPoints()) || double.IsInfinity(spacingBefore.ToPoints())) {
            throw new System.ArgumentOutOfRangeException(nameof(spacingBefore), "Table cell paragraph spacing must be a non-negative finite value.");
        }

        if (spacingAfter.ToPoints() < 0 || double.IsNaN(spacingAfter.ToPoints()) || double.IsInfinity(spacingAfter.ToPoints())) {
            throw new System.ArgumentOutOfRangeException(nameof(spacingAfter), "Table cell paragraph spacing must be a non-negative finite value.");
        }

        if (double.IsNaN(leftIndent.ToPoints()) || double.IsInfinity(leftIndent.ToPoints())) {
            throw new System.ArgumentOutOfRangeException(nameof(leftIndent), "Table cell paragraph left indent must be a finite value.");
        }

        if (double.IsNaN(rightIndent.ToPoints()) || double.IsInfinity(rightIndent.ToPoints())) {
            throw new System.ArgumentOutOfRangeException(nameof(rightIndent), "Table cell paragraph right indent must be a finite value.");
        }

        if (double.IsNaN(firstLineIndent.ToPoints()) || double.IsInfinity(firstLineIndent.ToPoints())) {
            throw new System.ArgumentOutOfRangeException(nameof(firstLineIndent), "Table cell paragraph first line indent must be a finite value.");
        }

        if (lineHeight.HasValue && (lineHeight.Value <= 0 || double.IsNaN(lineHeight.Value) || double.IsInfinity(lineHeight.Value))) {
            throw new System.ArgumentOutOfRangeException(nameof(lineHeight), "Table cell paragraph line height must be a positive finite value.");
        }

        if (defaultTabStopWidth.HasValue && (defaultTabStopWidth.Value.ToPoints() <= 0 || double.IsNaN(defaultTabStopWidth.Value.ToPoints()) || double.IsInfinity(defaultTabStopWidth.Value.ToPoints()))) {
            throw new System.ArgumentOutOfRangeException(nameof(defaultTabStopWidth), "Table cell paragraph default tab stop width must be a positive finite value.");
        }

        if (fontSize.HasValue && (fontSize.Value.ToPoints() <= 0D || double.IsNaN(fontSize.Value.ToPoints()) || double.IsInfinity(fontSize.Value.ToPoints())))
            throw new System.ArgumentOutOfRangeException(nameof(fontSize), "Table cell paragraph font size must be a positive finite value.");
        if (justificationMode < PdfJustificationMode.Words || justificationMode > PdfJustificationMode.Characters)
            throw new System.ArgumentOutOfRangeException(nameof(justificationMode));

        var snapshot = new System.Collections.Generic.List<PdfTextRun>();
        foreach (PdfTextRun run in runs) {
            if (run is null) {
                throw new System.ArgumentException("Table cell paragraph runs cannot contain null entries.", nameof(runs));
            }

            snapshot.Add(run);
        }

        var tabStopSnapshot = new System.Collections.Generic.List<PdfTabStop>();
        if (tabStops != null) {
            foreach (PdfTabStop tabStop in tabStops) {
                if (tabStop is null) {
                    throw new System.ArgumentException("Table cell paragraph tab stops cannot contain null entries.", nameof(tabStops));
                }

                tabStopSnapshot.Add(tabStop.Clone());
            }
        }

        FontSize = fontSize;
        LineSpacing = lineSpacing;
        WidowControl = widowControl;
        KeepTogether = keepTogether;
        KeepWithNext = keepWithNext;
        JustificationMode = justificationMode;
        JustifyExplicitLineBreaks = justifyExplicitLineBreaks;
        JustifyLastLine = justifyLastLine;
        UseWordJustificationSpacing = useWordJustificationSpacing;
        FitText = fitText;
        Runs = snapshot.AsReadOnly();
        SpacingBefore = spacingBefore;
        SpacingAfter = spacingAfter;
        Alignment = alignment;
        LeftIndent = leftIndent;
        RightIndent = rightIndent;
        FirstLineIndent = firstLineIndent;
        LineHeight = lineHeight;
        DefaultTabStopWidth = defaultTabStopWidth;
        TabStops = tabStopSnapshot.AsReadOnly();
    }

    public System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs { get; }

    public global::OfficeIMO.OfficeLength SpacingBefore { get; }

    public global::OfficeIMO.OfficeLength SpacingAfter { get; }

    public OfficeAlignment? Alignment { get; }

    public global::OfficeIMO.OfficeLength LeftIndent { get; }

    public global::OfficeIMO.OfficeLength RightIndent { get; }

    public global::OfficeIMO.OfficeLength FirstLineIndent { get; }

    public global::OfficeIMO.OfficeLength? FontSize { get; }

    public PdfLineSpacing? LineSpacing { get; }

    /// <summary>Resolved widow/orphan policy; null retains the shared table's default first-fragment rule.</summary>
    public bool? WidowControl { get; }

    /// <summary>Keeps a fitting cell paragraph in one frame.</summary>
    public bool KeepTogether { get; }

    /// <summary>Keeps the paragraph's last line with the next cell paragraph's first line.</summary>
    public bool KeepWithNext { get; }

    public PdfJustificationMode JustificationMode { get; }
    public bool JustifyExplicitLineBreaks { get; }
    public bool JustifyLastLine { get; }
    internal bool AlignJustifiedRemainderRight { get; init; }
    internal bool IndentsFromRight { get; init; }
    internal bool CompressJustifiedWordSpaces { get; init; } = true;
    internal bool UseWordJustificationSpacing { get; }

    /// <summary>Stretches or condenses each source line to fill the paragraph's cell width without changing font height.</summary>
    internal bool FitText { get; }

    public double? LineHeight { get; }

    public global::OfficeIMO.OfficeLength? DefaultTabStopWidth { get; }

    public System.Collections.Generic.IReadOnlyList<PdfTabStop> TabStops { get; }

    /// <summary>Projects the same captured cell paragraph into the shared contained-flow planner.</summary>
    /// <summary>Drawings placed from the paragraph's top and the cell's content edge, which take no room in the cell.</summary>
    internal PdfCanvasBlock? AnchoredCanvas { get; init; }

    /// <summary>The line drawn below the paragraph's text. Its room is part of <see cref="SpacingAfter"/>.</summary>
    internal PdfTableCellParagraphFrame? Frame { get; init; }

    internal RichParagraphBlock ToBlock() {
        var style = new PdfParagraphStyle {
            FontSize = FontSize, LayoutLineSpacing = LineSpacing, LineHeight = LineHeight,
            SpacingBefore = SpacingBefore, SpacingAfter = SpacingAfter,
            IndentStart = LeftIndent, IndentEnd = RightIndent, FirstLineIndent = FirstLineIndent,
            DefaultTabStopWidth = DefaultTabStopWidth, WidowControl = WidowControl ?? false,
            KeepTogether = KeepTogether, KeepWithNext = KeepWithNext,
            JustificationMode = JustificationMode, JustifyExplicitLineBreaks = JustifyExplicitLineBreaks,
            JustifyLastLine = JustifyLastLine, AlignJustifiedRemainderRight = AlignJustifiedRemainderRight, IndentsFromRight = IndentsFromRight, CompressJustifiedWordSpaces = CompressJustifiedWordSpaces,
            UseWordJustificationSpacing = UseWordJustificationSpacing, AnchoredCanvas = AnchoredCanvas, CellFrame = Frame, FitsCellWidth = FitText
        };
        foreach (PdfTabStop stop in TabStops) style.AddTabStop(stop.Clone());
        return new RichParagraphBlock(Runs, Alignment ?? OfficeAlignment.Left, null, style);
    }

    /// <summary>The rest of the paragraph after its first lines, without what belongs to its start.</summary>
    internal PdfTableCellParagraph Continue(System.Collections.Generic.IEnumerable<PdfTextRun> runs) => new PdfTableCellParagraph(runs, SpacingAfter, Alignment, default, LeftIndent, RightIndent, default, LineHeight, DefaultTabStopWidth, TabStops, FontSize, LineSpacing, WidowControl, KeepTogether, KeepWithNext, JustificationMode, JustifyExplicitLineBreaks, JustifyLastLine, UseWordJustificationSpacing, FitText) { AlignJustifiedRemainderRight = AlignJustifiedRemainderRight, IndentsFromRight = IndentsFromRight, CompressJustifiedWordSpaces = CompressJustifiedWordSpaces,
        // Its shading and borders still start where the first line did; the top border is painted above that line.
        Frame = Frame == null ? null : Frame with { Top = null, JoinsPrevious = false, Hanging = Frame.Hanging - System.Math.Min(0D, FirstLineIndent.ToPoints()) }
    };
    internal PdfTableCellParagraph WithRuns(System.Collections.Generic.IEnumerable<PdfTextRun> runs) => new PdfTableCellParagraph(runs, SpacingAfter, Alignment, SpacingBefore, LeftIndent, RightIndent, FirstLineIndent, LineHeight, DefaultTabStopWidth, TabStops, FontSize, LineSpacing, WidowControl, KeepTogether, KeepWithNext, JustificationMode, JustifyExplicitLineBreaks, JustifyLastLine, UseWordJustificationSpacing, FitText) { AlignJustifiedRemainderRight = AlignJustifiedRemainderRight, IndentsFromRight = IndentsFromRight, CompressJustifiedWordSpaces = CompressJustifiedWordSpaces, AnchoredCanvas = AnchoredCanvas, Frame = Frame };
    internal PdfTableCellParagraph Clone() => new PdfTableCellParagraph(Runs, SpacingAfter, Alignment, SpacingBefore, LeftIndent, RightIndent, FirstLineIndent, LineHeight, DefaultTabStopWidth, TabStops, FontSize, LineSpacing, WidowControl, KeepTogether, KeepWithNext, JustificationMode, JustifyExplicitLineBreaks, JustifyLastLine, UseWordJustificationSpacing, FitText) { AlignJustifiedRemainderRight = AlignJustifiedRemainderRight, IndentsFromRight = IndentsFromRight, CompressJustifiedWordSpaces = CompressJustifiedWordSpaces, AnchoredCanvas = AnchoredCanvas, Frame = Frame };
}
