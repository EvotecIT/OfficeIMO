using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private const double TableCellClipBleed = 2D;
    private const double TableCellCheckBoxGap = 2D;
    private const double TableCellNoWrapWidth = 1000000D;

    // Helper shapes for column pagination
    private abstract class ColItem {
        public string Kind = string.Empty;
        public double ColumnXOffset;
        public double ColumnWidth;
    }
    private sealed class ColPar : ColItem { public RichParagraphBlock Block = null!; public System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines = null!; public System.Collections.Generic.List<double> Heights = null!; public double Leading; public double Size; public double XOffset; public double TextWidth; public double FirstLineXOffset; public double FirstLineTextWidth; public BidiParagraphLine?[]? BidiLevels; public ColPar() { Kind = "P"; } }
    private sealed class ColHead : ColItem { public HeadingBlock Block = null!; public System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs = null!; public System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines = null!; public System.Collections.Generic.List<double> Heights = null!; public double Leading; public double Size; public double SpacingBefore; public double SpacingAfter; public bool Bold; public bool ApplySpacingBeforeAtTop; public bool KeepWithNext; public global::OfficeIMO.OfficeColor? Color; public ColHead() { Kind = "H"; } }
    private sealed class ColRule : ColItem { public HorizontalRuleBlock Block = null!; public ColRule() { Kind = "R"; } }
    private sealed class ColImg : ColItem { public ImageBlock Block = null!; public PdfImageStyle Style = null!; public double Width; public double Height; public ColImg() { Kind = "I"; } }
    private sealed class ColShape : ColItem { public ShapeBlock Block = null!; public ColShape() { Kind = "S"; } }
    private sealed class ColDrawing : ColItem { public DrawingBlock Block = null!; public ColDrawing() { Kind = "D"; } }
    private sealed class ColForm : ColItem { public FormFieldBlock Block = null!; public ColForm() { Kind = "FORM"; } }
    private sealed class ColAnnotation : ColItem { public IPdfBlock Block = null!; public ColAnnotation() { Kind = "ANNOTATION"; } }
    private sealed class ColBookmark : ColItem { public BookmarkBlock Block = null!; public ColBookmark() { Kind = "B"; } }
    private sealed class ColSpacer : ColItem { public SpacerBlock Block = null!; public ColSpacer() { Kind = "SPACE"; } }
    private sealed class ColListItem : ColItem {
        public PdfListNumbering? ListNumbering;
        public System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs = null!;
        public System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines = null!;
        public System.Collections.Generic.List<double> Heights = null!;
        public string Marker = string.Empty;
        public ListMarkerFallbackLayout? MarkerFallback;
        public PdfStandardFont MarkerFont;
        public PdfNamedFontFace? MarkerNamedFont;
        public OfficeTextFeatureSettings? MarkerFeatureSettings;
        public double MarkerSize;
        public global::OfficeIMO.OfficeColor? MarkerColor;
        public double MarkerXOffset;
        public double MarkerWidth;
        public OfficeAlignment MarkerAlignment;
        public double TextXOffset;
        public bool IsRightToLeft;
        public double TextWidth;
        public OfficeAlignment TextAlignment;
        public PdfParagraphStyle? TextStyle;
        public global::OfficeIMO.OfficeColor? Color;
        public double Leading;
        public double Size;
        public double SpacingBefore;
        public double SpacingAfter;
        public string? BookmarkName;
        public IReadOnlyList<string> BookmarkAliases = Array.Empty<string>();
        public int ListGroupId;
        public bool KeepTogether;
        public bool IsFirstInKeepGroup;
        public double KeepGroupHeight;
        public int KeepGroupItemCount;
        public bool KeepWithNext;
        public bool IsFirstInKeepWithNextGroup;
        public int KeepWithNextGroupItemCount;
        public double KeepWithNextGroupHeight;
        public PageStructElement? StructureElement;

        public ColListItem() {
            Kind = "L";
        }
    }
    private sealed class ColTable : ColItem { public PreparedFlowTableRows PreparedRows = null!; public TableSpanFlow SpanFlow = null!; public int PendingSpanTailRow = -1; public TableBlock Block = null!; public PdfTableStyle Style = null!; public int Columns; public double[] ColumnWidths = null!; public TableCellTextLayout[][] RowLines = null!; public int[] RowLineCounts = null!; public double[] RowHeights = null!; public double[] RowLeadings = null!; public double[] RowSizes = null!; public double[] RowRunFontSizeScales = null!; public bool[] RowBold = null!; public double Width; public double Size; public int HeaderRowCount; public int RepeatHeaderRowCount; public int FooterStartRowIndex; public System.Collections.Generic.IReadOnlyList<PdfTextRun>? CaptionRuns; public System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>? CaptionLines; public System.Collections.Generic.List<double>? CaptionLineHeights; public double CaptionLeading; public double CaptionHeight; public ColTable() { Kind = "T"; } }
    private sealed class TableColumnLayout { public double[] Widths = null!; public double Width; }
    /// <summary>The fonts a list of runs paints with under one set of page options.</summary>
    private sealed class RichFontUse {
        internal RichFontUse(PdfCreateOptions options) => Options = options;

        internal PdfCreateOptions Options { get; }
        // A paragraph uses a few fonts at most, so a short list is searched instead of hashed.
        internal List<(PdfStandardFont Font, PdfNamedFontFace? Named)> Fonts { get; } = new(1);
        internal bool HasBold { get; set; }
        internal bool HasItalic { get; set; }
        internal bool HasBoldItalic { get; set; }
    }

    private sealed class TableCellTextLayout {
        // The fonts of the cell's runs, once something painted them, for cells that share this layout.
        public RichFontUse? FontUse;

        public TableCellTextLayout(System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> lines, System.Collections.Generic.List<double> lineHeights, System.Collections.Generic.List<OfficeAlignment?>? lineAlignments = null, System.Collections.Generic.List<double>? lineXOffsets = null, System.Collections.Generic.List<double>? lineWidths = null, double topSpacing = 0D, System.Collections.Generic.List<double>? lineBoxHeights = null, System.Collections.Generic.List<TableCellParagraphRange>? paragraphRanges = null) {
            Lines = lines;
            LineHeights = lineHeights;
            LineHeightPrefix = new double[lineHeights.Count + 1];
            for (int index = 0; index < lineHeights.Count; index++)
                LineHeightPrefix[index + 1] = LineHeightPrefix[index] + lineHeights[index];
            LineBoxHeights = lineBoxHeights ?? lineHeights;
            LineAlignments = lineAlignments;
            LineXOffsets = lineXOffsets;
            LineWidths = lineWidths;
            TopSpacing = topSpacing;
            ParagraphRanges = paragraphRanges;
        }

        public System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines { get; }
        public System.Collections.Generic.List<double> LineHeights { get; }
        public double[] LineHeightPrefix { get; }
        public System.Collections.Generic.List<double> LineBoxHeights { get; }
        public System.Collections.Generic.List<OfficeAlignment?>? LineAlignments { get; }
        public System.Collections.Generic.List<double>? LineXOffsets { get; }
        public System.Collections.Generic.List<double>? LineWidths { get; }
        public double TopSpacing { get; }
        public System.Collections.Generic.List<TableCellParagraphRange>? ParagraphRanges { get; }
        public int LineCount => System.Math.Max(1, Lines.Count);
    }
    private readonly record struct TableCellParagraphRange(PdfTableCellParagraph Paragraph, int StartLine, int LineCount, double DrawingRise = 0D);
    // A class rather than a struct: rows hold a dozen references per cell, and layout reads cells from their lists many times.
    private sealed class TableCellLayout {
        public TableCellLayout(int column, int columnSpan, int rowSpan, string text, System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> paragraphs, string? linkUri, string? linkDestinationName, string? linkContents, string? namedDestinationName, System.Collections.Generic.IReadOnlyList<PdfTableCellCheckBox> checkBoxes, System.Collections.Generic.IReadOnlyList<PdfTableCellFormField> formFields, System.Collections.Generic.IReadOnlyList<PdfTableCellImage> images, bool noWrap, PdfTableCellViewport? viewport, int textRotation) {
            Column = column;
            ColumnSpan = columnSpan;
            RowSpan = rowSpan;
            Text = text;
            Runs = runs;
            Paragraphs = paragraphs;
            LinkUri = linkUri;
            LinkDestinationName = linkDestinationName;
            LinkContents = linkContents;
            NamedDestinationName = namedDestinationName;
            CheckBoxes = checkBoxes;
            FormFields = formFields;
            AnchoredImages = images.Count > 0 && images.Any(image => image.Anchor != null)
                ? images.Where(image => image.Anchor != null).ToArray() : System.Array.Empty<PdfTableCellImage>();
            Images = AnchoredImages.Count == 0 ? images : images.Where(image => image.Anchor == null).ToArray();
            NoWrap = noWrap;
            Viewport = viewport;
            TextRotation = textRotation;
            Blocks = System.Array.Empty<IPdfBlock>();
        }

        public int Column { get; }
        public int ColumnSpan { get; }
        public int RowSpan { get; }
        public string Text { get; }
        public System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs { get; }
        public System.Collections.Generic.IReadOnlyList<PdfTableCellParagraph> Paragraphs { get; }
        public string? LinkUri { get; }
        public string? LinkDestinationName { get; }
        public string? LinkContents { get; }
        public string? NamedDestinationName { get; }
        public System.Collections.Generic.IReadOnlyList<PdfTableCellCheckBox> CheckBoxes { get; }
        public System.Collections.Generic.IReadOnlyList<PdfTableCellFormField> FormFields { get; }
        /// <summary>The pictures stacked below the cell's text, which make the cell taller.</summary>
        public System.Collections.Generic.IReadOnlyList<PdfTableCellImage> Images { get; }
        /// <summary>The pictures placed from the cell's content corner, which take no room in the cell.</summary>
        public System.Collections.Generic.IReadOnlyList<PdfTableCellImage> AnchoredImages { get; init; }
        public bool NoWrap { get; }
        public PdfTableCellViewport? Viewport { get; }
        public int TextRotation { get; }
        public double? OrientedRowTextHeight { get; init; }
        public bool SuppressEmptyLine { get; init; }
        /// <summary>How far the inside of the borders lies beyond the content of a cell that anchors drawings.</summary>
        public (double Left, double Right) AnchorOutsets { get; init; }
        public bool IsGridFiller { get; init; }
        public bool ShrinkTextToFit { get; init; }
        public System.Collections.Generic.IReadOnlyList<IPdfBlock> Blocks { get; init; }
    }

    private static LayoutResult LayoutPreparedPages(IEnumerable<PageBlock> pages, PdfCreateOptions options,
        CancellationToken cancellationToken) {
        using var diagnostics = options.BeginLayoutDiagnosticBuffer();
        using var context = new LayoutContext(options, cancellationToken: cancellationToken);
        LayoutResult result = context.LayoutPreparedPages(pages);
        diagnostics.Commit();
        return result;
    }

    private static LayoutResult LayoutBlocks(
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions opts,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var blockList = blocks as IReadOnlyList<IPdfBlock> ?? blocks.ToList();
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<SectionBlock> sections = Array.Empty<SectionBlock>();
        IReadOnlyDictionary<string, int>? pageNumbers = null;
        var deferredMaterializations = new Dictionary<FlowMaterializationKey, IReadOnlyList<IPdfBlock>>();
        var runningAssets = new RunningContentImageAssets();
        var drawingPatternAnnotations = new DrawingPatternAnnotationBudget();
        var svgForms = new SvgFormRegistry();
        IReadOnlyList<PageNumberInfo>? previousRunningPages = null;
        int previousDocumentPages = 1;
        IReadOnlyList<IReadOnlyList<int>>? previousPageMarks = null;
        IReadOnlyDictionary<PictureAnchorKey, PictureAnchorPlacement>? previousPictures = null;
        IReadOnlyDictionary<int, PageBodyExtent>? previousBodyExtents = null;
        IReadOnlyDictionary<TableBlock, EarlierTextTable>? previousTables = null;
        LayoutResult result = null!;
        bool picturesStable = true;
        var pushedPictures = new PushedPictureAnchors();
        int passes = MaxLayoutPasses;
        for (int pass = 0; pass < passes; pass++) {
            cancellationToken.ThrowIfCancellationRequested();
            result?.Dispose();
            using var layoutDiagnostics = opts.BeginLayoutDiagnosticBuffer();
            var pictures = new PictureAnchorState(previousPictures);
            using var context = new LayoutContext(opts, sections, pageNumbers, deferredMaterializations,
                runningAssets: runningAssets, previousRunningPages: previousRunningPages,
                previousDocumentPages: previousDocumentPages, cancellationToken: cancellationToken,
                drawingPatternAnnotations: drawingPatternAnnotations, pictureAnchors: pictures, svgForms: svgForms, previousBodyExtents: previousBodyExtents) {
                NumbersLines = true, PreviousEarlierTextTables = previousTables, PreviousPageMarks = previousPageMarks,
                PushedPictures = pushedPictures
            };
            result = context.Layout(blockList);
            IReadOnlyList<PageNumberInfo> runningPages = BuildPageNumberInfos(result.Pages);
            IReadOnlyList<IReadOnlyList<int>> pageMarks = ReadPageMarks(result);
            // A heading can move to the next page because of the header or page number that shows it, and back without it. The last pass
            // keeps what they show, and where that changed the number of pages, one more pass with the same headers shows the new number.
            bool lastPass = pass >= MaxLayoutPasses - 1, contextsMatch = RunningContentContextsMatch(result, runningPages);
            bool runningStable = contextsMatch && (lastPass ||
                RunningContentMarksMatch(result, pageMarks) && RefreshPageNumberTexts(result, opts.PageNumberTexts, pageMarks, runningPages));
            // A new number can move its reference to another page and back, so the numbers stay as they are after a few passes.
            bool keepsNoteNumbers = pass >= MaxNoteNumberUpdates;
            if (!PdfFootnoteDefinition.UpdateNumbers(context.FootnotePages, keepsNoteNumbers)) {
                runningStable &= keepsNoteNumbers;
                if (keepsNoteNumbers) opts.AddLayoutDiagnostic("footnote-numbers-unstable", "footnotes",
                    "Footnote numbers that restart on every page kept moving their references between pages; the last numbers were used.",
                    PdfLayoutDiagnosticKind.AdjustedGeometry);
            }
            if (!lastPass) previousPageMarks = pageMarks;
            else if (!contextsMatch && !RunningContentMarksMatch(result, pageMarks)) passes = MaxLayoutPasses + 1;
            picturesStable = PictureAnchorsEqual(previousPictures, pictures.Observed);
            pushedPictures.Observe(pictures.Observed);
            previousPictures = pictures.Observed;
            // An aligned page keeps its last position when its content still changes after the final pass.
            bool alignmentStable = PageBodyExtent.AreEqual(previousBodyExtents, context.BodyExtents) &&
                EarlierTextTablesEqual(previousTables, context.EarlierTextTables) || lastPass;
            previousTables = context.EarlierTextTables;
            previousBodyExtents = context.BodyExtents;
            previousRunningPages = runningPages;
            previousDocumentPages = result.Pages.Count;
            // Wrapped anchored pictures can move the flow that anchors them, and some layouts
            // alternate between two placements. The last pass is kept with a diagnostic
            // rather than failing the whole document.
            // Imported documents keep that layout even when running page numbers or a table of
            // contents would change again; otherwise those must settle too.
            if (!picturesStable && lastPass &&
                (opts.KeepLastUnstableAnchoredPictureLayout || (runningStable && !result.HasTableOfContents))) {
                opts.AddLayoutDiagnostic("anchored-picture-layout-unstable", "anchored image",
                    "Anchored picture placement did not settle within " + MaxLayoutPasses +
                    " layout passes; the last placement was used.", PdfLayoutDiagnosticKind.AdjustedGeometry);
                ApplySectionReferences(result);
                layoutDiagnostics.Commit();
                opts.CompleteTableCellDiagnosticSummary();
                return result;
            }

            if (!result.HasTableOfContents && runningStable && picturesStable && alignmentStable) {
                ApplySectionReferences(result);
                layoutDiagnostics.Commit();
                opts.CompleteTableCellDiagnosticSummary();
                return result;
            }

            IReadOnlyDictionary<string, int> resolved = BuildSectionPageNumbers(result);
            IReadOnlyList<SectionBlock> resolvedSections = result.SectionDefinitions;
            if (pageNumbers != null && runningStable && picturesStable && alignmentStable &&
                SectionPageNumbersEqual(pageNumbers, resolved) &&
                SectionDefinitionsEqual(sections, resolvedSections)) {
                try {
                    context.ValidateTableOfContentsDestinations(resolved);
                } catch {
                    result.Dispose();
                    throw;
                }
                ApplySectionReferences(result);
                layoutDiagnostics.Commit();
                opts.CompleteTableCellDiagnosticSummary();
                return result;
            }

            pageNumbers = resolved;
            sections = resolvedSections;
        }

        bool hasDynamicRunningContent = result?.Pages.Any(page => page.HasDynamicRunningContent) == true;
        result?.Dispose();
        if (!picturesStable)
            throw new InvalidOperationException("Anchored picture layout did not stabilize within five layout passes.");
        throw new InvalidOperationException(hasDynamicRunningContent
            ? "Running PDF content did not stabilize within five layout passes."
            : "Generated table of contents did not stabilize within five layout passes.");
    }

    private const int MaxLayoutPasses = 5;
    private const int MaxNoteNumberUpdates = 3;

    private static bool SectionDefinitionsEqual(IReadOnlyList<SectionBlock> left, IReadOnlyList<SectionBlock> right) {
        if (left.Count != right.Count) return false;
        for (int i = 0; i < left.Count; i++) {
            SectionBlock first = left[i];
            SectionBlock second = right[i];
            if (!string.Equals(first.DestinationName, second.DestinationName, StringComparison.Ordinal) ||
                !string.Equals(first.Title, second.Title, StringComparison.Ordinal) ||
                first.Options.Level != second.Options.Level ||
                first.Options.IncludeInTableOfContents != second.Options.IncludeInTableOfContents) {
                return false;
            }
        }

        return true;
    }

    private static Dictionary<string, int> BuildSectionPageNumbers(LayoutResult result) {
        var pageNumbers = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int pageIndex = 0; pageIndex < result.Pages.Count; pageIndex++) {
            foreach (PageNamedDestination destination in result.Pages[pageIndex].NamedDestinations) {
                pageNumbers[destination.Name] = pageIndex + 1;
            }
            foreach (PageSection section in result.Pages[pageIndex].Sections) {
                pageNumbers[section.DestinationName] = pageIndex + 1;
            }
        }

        return pageNumbers;
    }

    private static bool SectionPageNumbersEqual(IReadOnlyDictionary<string, int> left, IReadOnlyDictionary<string, int> right) {
        if (left.Count != right.Count) return false;
        foreach (KeyValuePair<string, int> pair in left) {
            if (!right.TryGetValue(pair.Key, out int page) || page != pair.Value) return false;
        }

        return true;
    }

    private static void ApplySectionReferences(LayoutResult result) {
        for (int pageIndex = 0; pageIndex < result.Pages.Count; pageIndex++) {
            foreach (PageSection section in result.Pages[pageIndex].Sections) {
                section.Reference?.Set(section.DestinationName, section.Title, pageIndex + 1, section.Y);
            }
        }
    }
}
