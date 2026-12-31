using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>
/// Shared analysis helpers for logical PDF tables produced by <see cref="PdfDocumentReadResult"/>.
/// </summary>
public static class PdfLogicalTableAnalysis {
    private const int DefaultMaximumScopeAnalysisComparisons = 10_000;
    private const int MaximumScopeComparisonTextCharacters = 512;
    private const int MaximumScopeSourceCharactersPerValue = 2048;
    /// <summary>
    /// Establishes structured extraction metadata for a logical PDF table from structural evidence.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <param name="cancellationToken">Cancels the analysis between rows and cells.</param>
    /// <returns>Column names, body-row boundary, and table-shape flags for structured consumers.</returns>
    public static PdfLogicalTableStructure Analyze(
        PdfLogicalTable table,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(table, nameof(table));
        cancellationToken.ThrowIfCancellationRequested();

        int columnCount = GetColumnCount(table, cancellationToken);
        PdfTaggedTableSegment? tagged = table.TaggedSegment;
        IReadOnlyList<string>? taggedNames = tagged?.ColumnNames is { } names && names.Count == columnCount ? names : null;
        bool hasHeader;
        int bodyStartRowIndex;
        IReadOnlyList<string> columns;
        if (taggedNames is not null && tagged!.HeaderRowCount > 0 && tagged.HeaderRowCount <= table.Rows.Count) {
            // Every tagged header row the segment starts with is header, not body data.
            hasHeader = true;
            bodyStartRowIndex = tagged.HeaderRowCount;
            columns = taggedNames;
        } else {
            // A tagged continuation names its columns from the tagged header and starts with body data,
            // so styling never turns its first row into a header.
            bool taggedContinuation = taggedNames is not null && tagged!.HeaderRowCount == 0;
            string[]? headerColumns = taggedContinuation ? null : DetectHeaderColumns(table, cancellationToken);
            hasHeader = headerColumns != null && headerColumns.Length == columnCount;
            bodyStartRowIndex = hasHeader ? CountHeaderRows(table, columnCount) : 0;
            // A tagged table continued from an earlier page names its columns from the tagged header rows.
            columns = hasHeader
                ? headerColumns!
                : (tagged?.HeaderRowCount == 0 ? taggedNames : null) ?? BuildUnnamedColumns(columnCount);
        }
        int totalBodyRowCount = Math.Max(0, table.Rows.Count - bodyStartRowIndex);
        PdfLogicalTableSchemaKind schemaKind = hasHeader
            ? PdfLogicalTableSchemaKind.HeaderRow
            : PdfLogicalTableSchemaKind.Unknown;
        PdfInferenceEvidence[] schemaEvidence = BuildSchemaEvidence(table, hasHeader);
        double schemaConfidence = !hasHeader ? 0D
            : table.Evidence.Any(static evidence => evidence.Code == "table-tagged-header-row") ? 0.99D
            : schemaEvidence.Length == 1 && schemaEvidence[0].Code == TypedColumnHeaderEvidenceCode ? TypedColumnHeaderSchemaConfidence
            : 0.95D;

        return new PdfLogicalTableStructure(
            columnCount,
            columns,
            bodyStartRowIndex,
            totalBodyRowCount,
            hasHeader,
            schemaKind,
            schemaConfidence,
            schemaEvidence);
    }

    /// <summary>
    /// Extracts a normalized, structured table view for document readers and text emitters.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <param name="maxRows">Maximum number of body rows to return. Values less than or equal to zero return all body rows.</param>
    /// <returns>Inferred columns, normalized body rows, numeric-column flags, and truncation metadata.</returns>
    public static PdfLogicalTableData Extract(PdfLogicalTable table, int maxRows = 0) =>
        Extract(table, maxRows, CancellationToken.None);

    private static PdfLogicalTableData Extract(
        PdfLogicalTable table,
        int maxRows,
        CancellationToken cancellationToken) {
        Guard.NotNull(table, nameof(table));
        cancellationToken.ThrowIfCancellationRequested();

        PdfLogicalTableStructure structure = Analyze(table, cancellationToken);
        IReadOnlyList<IReadOnlyList<string>> rows = GetBodyRows(table, structure, maxRows, cancellationToken);
        IReadOnlyList<bool> numericColumns = DetectNumericColumns(table, structure, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfLogicalTableDiagnostics diagnostics = PdfLogicalTableDiagnostics.Create(table, structure);
        return new PdfLogicalTableData(
            structure,
            diagnostics,
            rows,
            numericColumns,
            rows.Count < structure.TotalBodyRowCount) {
            CellSpans = table.CellSpans.Count == 0 ? table.CellSpans : table.CellSpans
                .Where(span => span.Row >= structure.BodyStartRowIndex || structure.BodyStartRowIndex == 1)
                .Select(span => span with { Row = span.Row - structure.BodyStartRowIndex })
                .ToArray()
        };
    }

    /// <summary>
    /// Extracts normalized tables from every logical page in document order.
    /// </summary>
    /// <param name="document">Logical PDF document to inspect.</param>
    /// <param name="maxRows">Maximum number of body rows per table. Values less than or equal to zero return all body rows.</param>
    /// <returns>Page-aware normalized table extractions.</returns>
    public static IReadOnlyList<PdfLogicalTableExtraction> ExtractTables(PdfDocumentReadResult document, int maxRows = 0) =>
        ExtractTables(document, maxRows, CancellationToken.None);

    internal static IReadOnlyList<PdfLogicalTableExtraction> ExtractTables(
        PdfDocumentReadResult document,
        int maxRows,
        CancellationToken cancellationToken) {
        Guard.NotNull(document, nameof(document));

        return ExtractTables(document.Pages, maxRows, cancellationToken);
    }

    /// <summary>
    /// Extracts normalized tables from the supplied logical pages in their current order.
    /// </summary>
    /// <param name="pages">Logical pages to inspect.</param>
    /// <param name="maxRows">Maximum number of body rows per table. Values less than or equal to zero return all body rows.</param>
    /// <returns>Page-aware normalized table extractions.</returns>
    public static IReadOnlyList<PdfLogicalTableExtraction> ExtractTables(IReadOnlyList<PdfLogicalPage> pages, int maxRows = 0) =>
        ExtractTables(pages, maxRows, CancellationToken.None);

    private static IReadOnlyList<PdfLogicalTableExtraction> ExtractTables(
        IReadOnlyList<PdfLogicalPage> pages,
        int maxRows,
        CancellationToken cancellationToken) {
        Guard.NotNull(pages, nameof(pages));
        cancellationToken.ThrowIfCancellationRequested();

        var extractions = new List<PdfLogicalTableExtraction>();
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalPage page = pages[pageIndex];
            for (int tableIndex = 0; tableIndex < page.Tables.Count; tableIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfLogicalTable table = page.Tables[tableIndex];
                extractions.Add(new PdfLogicalTableExtraction(
                    pageIndex,
                    page.PageNumber,
                    tableIndex,
                    table,
                    Extract(table, maxRows, cancellationToken)));
            }
        }

        return extractions.Count == 0 ? Array.Empty<PdfLogicalTableExtraction>() : extractions.AsReadOnly();
    }

    /// <summary>
    /// Extracts normalized tables from a single logical page.
    /// </summary>
    /// <param name="page">Logical page to inspect.</param>
    /// <param name="maxRows">Maximum number of body rows per table. Values less than or equal to zero return all body rows.</param>
    /// <returns>Normalized table extractions for the page.</returns>
    public static IReadOnlyList<PdfLogicalTableExtraction> ExtractTables(PdfLogicalPage page, int maxRows = 0) {
        Guard.NotNull(page, nameof(page));

        return ExtractTables(new[] { page }, maxRows, CancellationToken.None);
    }

    /// <summary>
    /// Describes the source-page content considered by table-only adapters.
    /// </summary>
    /// <param name="document">Logical PDF document to inspect.</param>
    /// <returns>
    /// Table counts plus visible and interactive page content that a table-only adapter will not import.
    /// </returns>
    /// <exception cref="InvalidOperationException">An optional image, widget, or visual primitive projection was not inspected.</exception>
    public static PdfTableExtractionScopeReport AnalyzeExtractionScope(PdfDocumentReadResult document) {
        return AnalyzeExtractionScope(document, DefaultMaximumScopeAnalysisComparisons);
    }

    /// <summary>
    /// Describes table extraction scope while bounding attacker-controlled text/table comparisons.
    /// </summary>
    /// <exception cref="InvalidOperationException">An optional image, widget, or visual primitive projection was not inspected.</exception>
    public static PdfTableExtractionScopeReport AnalyzeExtractionScope(
        PdfDocumentReadResult document,
        int maxComparisons) {
        Guard.NotNull(document, nameof(document));
        PdfLogicalContentProjection.RequireComplete(document);
        bool hasOpenAction = document.SourceFidelityFacts.HasOpenAction;
        int documentActionCount = document.SourceFidelityFacts.CatalogActionCount;
        if (hasOpenAction && !document.SourceFidelityFacts.CatalogContainsOpenAction) {
            documentActionCount++;
        }
        return AnalyzeExtractionScope(
            document.Pages,
            document.SourceFidelityFacts.RelevantFormFieldCount,
            document.Catalog.HasAcroFormXfa,
            document.SourceFidelityFacts.OptionalContentGroupCount,
            document.SourceFidelityFacts.CatalogActionCount,
            hasOpenAction,
            documentActionCount,
            document.SourceFidelityFacts.UnplacedFormFieldCount,
            CountOutlines(document.Catalog.Bookmarks),
            document.SourceFidelityFacts.AttachmentCount,
            document.SourceFidelityFacts.HasTaggedContent,
            maxComparisons,
            hasSourceSecurityState: document.Catalog.HasSecurityState,
            pageLabelCount: document.Catalog.PageLabels.Count,
            hasDocumentMetadata: document.SourceFidelityFacts.HasDocumentMetadata);
    }

    /// <summary>
    /// Describes table extraction scope for a selected collection of logical pages.
    /// Page-level optional-content usage is reported even when document-level group metadata is unavailable.
    /// </summary>
    /// <param name="pages">Logical pages to inspect.</param>
    /// <returns>Page-scoped table counts plus visible and interactive content outside detected tables.</returns>
    /// <exception cref="InvalidOperationException">A page's optional image, widget, or visual primitive projection was not inspected.</exception>
    public static PdfTableExtractionScopeReport AnalyzeExtractionScope(IReadOnlyList<PdfLogicalPage> pages) {
        return AnalyzeExtractionScope(pages, DefaultMaximumScopeAnalysisComparisons);
    }

    /// <summary>
    /// Describes table extraction scope for selected logical pages while bounding attacker-controlled text/table comparisons.
    /// Page-level optional-content usage is reported even when document-level group metadata is unavailable.
    /// </summary>
    /// <exception cref="InvalidOperationException">A page's optional image, widget, or visual primitive projection was not inspected.</exception>
    public static PdfTableExtractionScopeReport AnalyzeExtractionScope(
        IReadOnlyList<PdfLogicalPage> pages,
        int maxComparisons) {
        Guard.NotNull(pages, nameof(pages));
        PdfLogicalContentProjection.RequireComplete(pages);
        return AnalyzeExtractionScope(
            pages,
            formFieldCount: 0,
            hasAcroFormXfa: false,
            optionalContentGroupCount: 0,
            catalogActionCount: 0,
            hasOpenAction: false,
            documentActionCount: 0,
            unplacedFormFieldCount: 0,
            outlineCount: 0,
            attachmentCount: 0,
            hasTaggedContent: false,
            maxComparisons);
    }

    private static PdfTableExtractionScopeReport AnalyzeExtractionScope(
        IReadOnlyList<PdfLogicalPage> pages,
        int formFieldCount,
        bool hasAcroFormXfa,
        int optionalContentGroupCount,
        int catalogActionCount,
        bool hasOpenAction,
        int documentActionCount,
        int unplacedFormFieldCount,
        int outlineCount,
        int attachmentCount,
        bool hasTaggedContent,
        int maxComparisons,
        bool hasSourceSecurityState = false,
        int pageLabelCount = 0,
        bool hasDocumentMetadata = false) {
#pragma warning disable CA1512 // ThrowIfNegative is unavailable on netstandard2.0 and net472.
        ArgumentOutOfRangeException.ThrowIfNegative(maxComparisons);
#pragma warning restore CA1512

        int pagesWithTables = 0;
        int detectedTableCount = 0;
        int nonTableTextBlockCount = 0;
        int vectorPrimitiveCount = 0;
        int imageCount = 0;
        int linkCount = 0;
        int formWidgetCount = 0;
        int annotationCount = 0;
        int pageActionCount = 0;
        int pagesWithOptionalContent = 0;
        int interactiveMediaAnnotationCount = 0;
        int remainingComparisons = Math.Min(maxComparisons, DefaultMaximumScopeAnalysisComparisons);
        bool analysisTruncated = false;
        var normalizedRows = new Dictionary<PdfLogicalTable, Dictionary<int, ScopeComparisonText>>();

        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfLogicalPage page = pages[pageIndex];
            if (page.Tables.Count > 0) {
                pagesWithTables++;
                detectedTableCount += page.Tables.Count;
            }

            for (int blockIndex = 0; blockIndex < page.TextBlocks.Count; blockIndex++) {
                PdfLogicalTextBlock block = page.TextBlocks[blockIndex];
                ScopeRepresentation representation = IsTextBlockRepresentedByAnyTable(
                    block,
                    page,
                    normalizedRows,
                    ref remainingComparisons);
                if (representation == ScopeRepresentation.NotRepresented) {
                    nonTableTextBlockCount++;
                } else if (representation == ScopeRepresentation.Incomplete) {
                    analysisTruncated = true;
                }
            }

            vectorPrimitiveCount += page.VectorPrimitiveCount;
            imageCount += page.Images.Count(image =>
                PdfImagePlacementImportPolicy.HasVisiblePlacement(page, image));
            linkCount += page.Links.Count;
            formWidgetCount += page.FormWidgets.Count;
            annotationCount += page.Annotations.Count;
            pageActionCount += page.PageActions.Count;
            if (page.HasOptionalContentUsage) pagesWithOptionalContent++;
            interactiveMediaAnnotationCount += page.Annotations.Count(static annotation =>
                IsInteractiveMediaAnnotationSubtype(annotation.Subtype));
        }

        return new PdfTableExtractionScopeReport(
            pages.Count,
            pagesWithTables,
            detectedTableCount,
            nonTableTextBlockCount,
            vectorPrimitiveCount,
            imageCount,
            linkCount,
            formWidgetCount,
            formFieldCount,
            hasAcroFormXfa,
            annotationCount,
            pageActionCount,
            catalogActionCount,
            hasOpenAction,
            documentActionCount,
            optionalContentGroupCount,
            pagesWithOptionalContent,
            interactiveMediaAnnotationCount,
            unplacedFormFieldCount,
            outlineCount,
            attachmentCount,
            hasTaggedContent,
            analysisTruncated,
            hasSourceSecurityState,
            pageLabelCount,
            hasDocumentMetadata);
    }

    private static int CountOutlines(IReadOnlyList<PdfBookmarkItem> outlines) {
        int count = 0;
        var pending = new Stack<PdfBookmarkItem>(outlines.Reverse());
        while (pending.Count > 0) {
            PdfBookmarkItem outline = pending.Pop();
            count++;
            for (int childIndex = outline.Children.Count - 1; childIndex >= 0; childIndex--)
                pending.Push(outline.Children[childIndex]);
        }
        return count;
    }

    private static bool IsInteractiveMediaAnnotationSubtype(string subtype) =>
        string.Equals(subtype, "Movie", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(subtype, "Sound", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(subtype, "Screen", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(subtype, "RichMedia", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(subtype, "3D", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Detects a header row from tagged or typographic structure, or, when the read inferred it, from a first row of text
    /// over a column of numbers or dates.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <returns>Header column names when the evidence establishes the first row as a header; otherwise null.</returns>
    public static IReadOnlyList<string>? DetectHeaderColumns(PdfLogicalTable table) =>
        DetectHeaderColumns(table, CancellationToken.None);

    private static string[]? DetectHeaderColumns(
        PdfLogicalTable table,
        CancellationToken cancellationToken) {
        Guard.NotNull(table, nameof(table));
        cancellationToken.ThrowIfCancellationRequested();

        int columnCount = GetColumnCount(table, cancellationToken);
        if (table.Rows.Count == 0 || columnCount == 0) {
            return null;
        }

        // Column types are weaker than tags or styling; a table that tags any header cell never carries that evidence.
        if (!HasExplicitHeaderEvidence(table) && !HasStyledHeaderRow(table) && !HasTypedColumnHeaderEvidence(table)) {
            return null;
        }

        return NameColumns(table, CountHeaderRows(table, columnCount), columnCount);
    }

    /// <summary>Joins the texts of the header rows above each column, with a heading over several columns repeated for each.</summary>
    private static string[] NameColumns(PdfLogicalTable table, int headerRows, int columnCount) {
        var headers = new string[columnCount];
        for (int column = 0; column < columnCount; column++) headers[column] = string.Empty;
        for (int row = 0; row < headerRows; row++) {
            var texts = new string[columnCount];
            for (int column = 0; column < columnCount; column++) texts[column] = column < table.Rows[row].Count ? table.Rows[row][column].Trim() : string.Empty;
            if (headerRows > 1 && table.Layout is { } layout) {
                foreach (PdfLogicalTableMergedCell cell in layout.MergedCells) {
                    // A heading over the whole table tells no column from another.
                    if (cell.TextRow != row || cell.ColumnSpan < 2 || cell.ColumnSpan == columnCount) continue;
                    string text = texts[cell.TextColumn];
                    for (int column = cell.Column; column < cell.Column + cell.ColumnSpan; column++) texts[column] = text;
                }
            }
            for (int column = 0; column < columnCount; column++) {
                if (texts[column].Length > 0) headers[column] = headers[column].Length == 0 ? texts[column] : headers[column] + " " + texts[column];
            }
        }
        return headers;
    }

    /// <summary>The rows of a table with a header that belong to it: those above the first figures, or that look like the first one.</summary>
    private static int CountHeaderRows(PdfLogicalTable table, int columnCount) {
        int typed = CountTypedColumnHeaderRows(table.Rows, columnCount);
        if (typed > 1) {
            // Where the first row alone is set apart, the rows below it are data.
            return HasStyledHeaderRow(table) && !LooksLikeFirstRow(table, 1) && !IsGroupedRow(table, 0) ? 1 : typed;
        }
        if (typed == 1 || !IsGroupedRow(table, 0)) return 1;
        int rows = 1;
        while (rows < PdfLogicalTableLayout.MaximumHeaderRows && rows + 1 < table.Rows.Count && IsGroupedRow(table, rows - 1) && LooksLikeFirstRow(table, rows) &&
            !LooksLikeFirstRow(table, table.Rows.Count - 1)) rows++;
        return rows;
    }

    private static bool IsGroupedRow(PdfLogicalTable table, int row) =>
        table.Layout?.MergedCells.Any(cell => cell.Row == row && cell.ColumnSpan > 1 && cell.ColumnSpan < table.Columns.Count) == true;

    // Whether the texts of a row are filled or set in bold as those of the first row are.
    private static bool LooksLikeFirstRow(PdfLogicalTable table, int row) {
        if (table.CellStyles is not { } styles || row >= styles.Count) return false;
        PdfLogicalTableCellStyle? first = styles[0].FirstOrDefault(static style => style?.TextColor is not null || style?.FontSize is not null);
        if (first is null || !first.HasVisibleStyle) return false;
        bool any = false;
        foreach (PdfLogicalTableCellStyle? style in styles[row]) {
            if (style?.FontSize is null) continue;
            any = true;
            if (style.IsBold != first.IsBold || !Nullable.Equals(style.FillColor, first.FillColor)) return false;
        }
        return any;
    }

    internal static bool HasExplicitHeaderEvidence(PdfLogicalTable table) => table.Evidence.Any(static evidence =>
        string.Equals(evidence.Code, "table-header-emphasis", StringComparison.Ordinal) ||
        string.Equals(evidence.Code, "table-tagged-header-row", StringComparison.Ordinal));

    /// <summary>
    /// A first row whose cells are filled or bold while the next row is styled differently is a header row, as
    /// drawn by most report and invoice generators. Rows of values alone never qualify, nor does an instruction above them.
    /// </summary>
    internal static bool HasStyledHeaderRow(PdfLogicalTable table) {
        IReadOnlyList<IReadOnlyList<PdfLogicalTableCellStyle?>>? styles = table.CellStyles;
        if (styles == null || styles.Count < 2 || table.Rows.Count < 2) return false;
        IReadOnlyList<string> firstRow = table.Rows[0];
        int filled = 0, styledHeader = 0, textual = 0;
        for (int column = 0; column < firstRow.Count; column++) {
            string value = firstRow[column]?.Trim() ?? string.Empty;
            if (value.Length == 0) continue;
            if (IsSentence(value)) return false;
            filled++;
            if (value.Any(char.IsLetter)) textual++;
            PdfLogicalTableCellStyle? header = column < styles[0].Count ? styles[0][column] : null;
            PdfLogicalTableCellStyle? body = column < styles[1].Count ? styles[1][column] : null;
            bool headerFill = header?.FillColor.HasValue == true;
            bool distinctFill = headerFill && !Nullable.Equals(header!.FillColor, body?.FillColor);
            bool distinctWeight = header?.IsBold == true && body?.IsBold != true;
            if (distinctFill || distinctWeight) styledHeader++;
        }
        return filled > 0 && textual * 2 >= filled && styledHeader * 2 > filled;
    }

    // Labels can end in an abbreviation, such as "Order no."; a sentence has more words before its full stop.
    private static bool IsSentence(string text) => text[text.Length - 1] is '.' or '!' && text.Count(char.IsWhiteSpace) >= 4;

    private static ScopeRepresentation IsTextBlockRepresentedByAnyTable(
        PdfLogicalTextBlock block,
        PdfLogicalPage page,
        IDictionary<PdfLogicalTable, Dictionary<int, ScopeComparisonText>> normalizedRows,
        ref int remainingComparisons) {
        ScopeComparisonText? normalizedBlock = null;
        for (int tableIndex = 0; tableIndex < page.Tables.Count; tableIndex++) {
            if (remainingComparisons-- <= 0) return ScopeRepresentation.Incomplete;
            PdfLogicalTable table = page.Tables[tableIndex];
            (double left, double bottom, double right, double top) = table.GetUserBounds(page);
            if (block.BaselineY > top + 1D || block.BaselineY < bottom - 1D) {
                continue;
            }
            // Beside a sideways table are the lines above and below it.
            if (table.CoordinateSpace == PdfTableCoordinateSpace.VisualTopLeft && (block.XStart > right + 1D || block.XEnd < left - 1D)) {
                continue;
            }

            normalizedBlock ??= NormalizeForScopeComparison(block.Text);
            if (normalizedBlock.Value.Truncated) return ScopeRepresentation.Incomplete;
            string blockText = normalizedBlock.Value.Value;
            if (blockText.Length == 0) {
                return ScopeRepresentation.Represented;
            }

            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
                if (remainingComparisons-- <= 0) return ScopeRepresentation.Incomplete;
                ScopeComparisonText normalizedRow = GetNormalizedScopeRow(table, rowIndex, normalizedRows);
                if (normalizedRow.Truncated) return ScopeRepresentation.Incomplete;
                string rowText = normalizedRow.Value;
                if (rowText.Length > 0 &&
                    (ContainsOrdinal(rowText, blockText) ||
                     ContainsOrdinal(blockText, rowText))) {
                    return ScopeRepresentation.Represented;
                }
            }
        }

        return ScopeRepresentation.NotRepresented;
    }

    private static ScopeComparisonText GetNormalizedScopeRow(
        PdfLogicalTable table,
        int rowIndex,
        IDictionary<PdfLogicalTable, Dictionary<int, ScopeComparisonText>> normalizedRows) {
        if (!normalizedRows.TryGetValue(table, out Dictionary<int, ScopeComparisonText>? rows)) {
            rows = new Dictionary<int, ScopeComparisonText>();
            normalizedRows.Add(table, rows);
        }
        if (rows.TryGetValue(rowIndex, out ScopeComparisonText cached)) return cached;

        ScopeComparisonText normalized = NormalizeForScopeComparison(table.Rows[rowIndex]);
        rows.Add(rowIndex, normalized);
        return normalized;
    }

    private static ScopeComparisonText NormalizeForScopeComparison(string? value) {
        if (string.IsNullOrEmpty(value)) return new ScopeComparisonText(string.Empty, truncated: false);

        string normalizedValue = value!;
        var builder = new System.Text.StringBuilder(Math.Min(normalizedValue.Length, MaximumScopeComparisonTextCharacters));
        int inspected = 0;
        for (int index = 0; index < normalizedValue.Length; index++) {
            if (inspected++ == MaximumScopeSourceCharactersPerValue) {
                return new ScopeComparisonText(builder.ToString(), truncated: true);
            }
            char character = normalizedValue[index];
            if (!char.IsWhiteSpace(character)) {
                if (builder.Length == MaximumScopeComparisonTextCharacters) {
                    return new ScopeComparisonText(builder.ToString(), truncated: true);
                }
                builder.Append(char.ToUpperInvariant(character));
            }
        }

        return new ScopeComparisonText(builder.ToString(), truncated: false);
    }

    private static ScopeComparisonText NormalizeForScopeComparison(IReadOnlyList<string> row) {
        var builder = new System.Text.StringBuilder(MaximumScopeComparisonTextCharacters);
        int inspected = 0;
        for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
            string value = row[cellIndex] ?? string.Empty;
            for (int index = 0; index < value.Length; index++) {
                if (inspected++ == MaximumScopeSourceCharactersPerValue) {
                    return new ScopeComparisonText(builder.ToString(), truncated: true);
                }
                char character = value[index];
                if (!char.IsWhiteSpace(character)) {
                    if (builder.Length == MaximumScopeComparisonTextCharacters) {
                        return new ScopeComparisonText(builder.ToString(), truncated: true);
                    }
                    builder.Append(char.ToUpperInvariant(character));
                }
            }
        }

        return new ScopeComparisonText(builder.ToString(), truncated: false);
    }

    private enum ScopeRepresentation {
        NotRepresented,
        Represented,
        Incomplete
    }

    private readonly struct ScopeComparisonText {
        internal ScopeComparisonText(string value, bool truncated) {
            Value = value;
            Truncated = truncated;
        }

        internal string Value { get; }
        internal bool Truncated { get; }
    }

    private static bool ContainsOrdinal(string value, string candidate) {
#if NETSTANDARD2_0 || NETFRAMEWORK
        return value.IndexOf(candidate, StringComparison.Ordinal) >= 0;
#else
        return value.Contains(candidate, StringComparison.Ordinal);
#endif
    }

    /// <summary>
    /// Gets the maximum visible cell count across all logical table rows.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <returns>The maximum row width, or zero when the table has no visible cells.</returns>
    public static int GetColumnCount(PdfLogicalTable table) =>
        GetColumnCount(table, CancellationToken.None);

    private static int GetColumnCount(PdfLogicalTable table, CancellationToken cancellationToken) {
        Guard.NotNull(table, nameof(table));

        int columnCount = 0;
        for (int i = 0; i < table.Rows.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            columnCount = Math.Max(columnCount, table.Rows[i].Count);
        }

        return columnCount;
    }

    /// <summary>
    /// Detects body columns whose non-empty cells look numeric and can be right-aligned by text emitters.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <returns>A Boolean value per visible table column. True means all non-empty body cells in that column look numeric.</returns>
    public static bool[] DetectNumericColumns(PdfLogicalTable table) {
        Guard.NotNull(table, nameof(table));

        return DetectNumericColumns(table, GetColumnCount(table));
    }

    /// <summary>
    /// Detects extracted logical table columns whose non-empty cells can be safely converted to decimal values.
    /// </summary>
    /// <param name="data">Extracted logical table data to inspect.</param>
    /// <param name="culture">Preferred culture for localized numeric text. Invariant parsing is also attempted.</param>
    /// <returns>A Boolean value per extracted table column. True means every non-empty cell in that column parses as a decimal value.</returns>
    public static bool[] DetectParsableNumericColumns(PdfLogicalTableData data, CultureInfo? culture = null) {
        Guard.NotNull(data, nameof(data));

        var columns = new bool[data.Columns.Count];
        CultureInfo effectiveCulture = culture ?? CultureInfo.InvariantCulture;
        for (int columnIndex = 0; columnIndex < columns.Length; columnIndex++) {
            if (!data.IsNumericColumn(columnIndex)) {
                continue;
            }

            columns[columnIndex] = CanParseNumericColumn(data.Rows, columnIndex, effectiveCulture);
        }

        return columns;
    }

    /// <summary>
    /// Detects numeric body columns using a previously inferred table structure.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <param name="structure">Inferred table structure that provides column count and body-row boundary.</param>
    /// <returns>A Boolean value per visible table column. True means all non-empty body cells in that column look numeric.</returns>
    public static bool[] DetectNumericColumns(PdfLogicalTable table, PdfLogicalTableStructure structure) {
        return DetectNumericColumns(table, structure, CancellationToken.None);
    }

    private static bool[] DetectNumericColumns(
        PdfLogicalTable table,
        PdfLogicalTableStructure structure,
        CancellationToken cancellationToken) {
        Guard.NotNull(table, nameof(table));
        Guard.NotNull(structure, nameof(structure));

        return DetectNumericColumns(
            table,
            structure.ColumnCount,
            structure.BodyStartRowIndex,
            cancellationToken);
    }

    /// <summary>
    /// Returns normalized logical body rows using a previously inferred table structure.
    /// </summary>
    /// <param name="table">Logical table to inspect.</param>
    /// <param name="structure">Inferred table structure that provides column count and body-row boundary.</param>
    /// <param name="maxRows">Maximum number of rows to return. Values less than or equal to zero return all body rows.</param>
    /// <returns>Body rows padded or trimmed to the inferred column count.</returns>
    public static IReadOnlyList<IReadOnlyList<string>> GetBodyRows(PdfLogicalTable table, PdfLogicalTableStructure structure, int maxRows = 0) {
        return GetBodyRows(table, structure, maxRows, CancellationToken.None);
    }

    private static IReadOnlyList<IReadOnlyList<string>> GetBodyRows(
        PdfLogicalTable table,
        PdfLogicalTableStructure structure,
        int maxRows,
        CancellationToken cancellationToken) {
        Guard.NotNull(table, nameof(table));
        Guard.NotNull(structure, nameof(structure));
        cancellationToken.ThrowIfCancellationRequested();

        int availableRows = Math.Max(0, table.Rows.Count - structure.BodyStartRowIndex);
        int rowCount = maxRows > 0 ? Math.Min(maxRows, availableRows) : availableRows;
        if (rowCount == 0 || structure.ColumnCount == 0) {
            return Array.Empty<IReadOnlyList<string>>();
        }

        var rows = new IReadOnlyList<string>[rowCount];
        for (int rowIndex = 0; rowIndex < rowCount; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            rows[rowIndex] = NormalizeRow(table.Rows[structure.BodyStartRowIndex + rowIndex], structure.ColumnCount);
        }

        return Array.AsReadOnly(rows);
    }

    internal static bool[] DetectNumericColumns(PdfLogicalTable table, int columnCount) {
        return DetectNumericColumns(table, columnCount, startRow: 1, CancellationToken.None);
    }

    private static bool[] DetectNumericColumns(
        PdfLogicalTable table,
        int columnCount,
        int startRow,
        CancellationToken cancellationToken) {
        var numericColumns = new bool[columnCount];
        if (table.Rows.Count <= startRow) {
            return numericColumns;
        }

        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            bool sawValue = false;
            bool allNumeric = true;
            for (int rowIndex = startRow; rowIndex < table.Rows.Count; rowIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                IReadOnlyList<string> row = table.Rows[rowIndex];
                string value = columnIndex < row.Count ? row[columnIndex] : string.Empty;
                if (string.IsNullOrWhiteSpace(value)) {
                    continue;
                }

                sawValue = true;
                // Amounts with a currency code ("31,80 PLN") align like other figures.
                if (!LooksLikeNumericValue(value) && !PdfLogicalTableValueParser.TryParseCurrency(value, CultureInfo.InvariantCulture, out _, out _) &&
                    !LooksLikeCodedAmount(value)) {
                    allNumeric = false;
                    break;
                }
            }

            numericColumns[columnIndex] = sawValue && allNumeric;
        }

        return numericColumns;
    }

    /// <summary>A number followed by a short unit or currency code ("31,80 PLN", "1.2 h", "+2.4 pts"), or preceded by an uppercase code.</summary>
    private static bool LooksLikeCodedAmount(string value) {
        string trimmed = value.Trim();
        int space = trimmed.LastIndexOf(' ');
        int firstSpace = trimmed.IndexOf(' ');
        if (space <= 0) return false;
        string tail = trimmed.Substring(space + 1);
        string head = trimmed.Substring(0, firstSpace);
        if (tail.Length is >= 1 and <= 4 && tail.All(char.IsLetter) && LooksLikeNumericValue(trimmed.Substring(0, space))) return true;
        return head.Length is >= 1 and <= 4 && head.All(char.IsUpper) && LooksLikeNumericValue(trimmed.Substring(firstSpace + 1));
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<string> NormalizeRow(IReadOnlyList<string> row, int columnCount) {
        var normalized = new string[columnCount];
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            normalized[columnIndex] = columnIndex < row.Count ? row[columnIndex] : string.Empty;
        }

        return Array.AsReadOnly(normalized);
    }

    /// <summary>
    /// Reports whether a table cell value looks numeric for Markdown and HTML alignment purposes.
    /// </summary>
    /// <param name="text">Cell text to inspect.</param>
    /// <returns>True when the value contains at least one digit and only numeric punctuation, whitespace, or currency symbols.</returns>
    public static bool LooksLikeNumericValue(string? text) {
        string value = text?.Trim() ?? string.Empty;
        if (value.Length == 0) {
            return false;
        }

        bool hasDigit = false;
        for (int index = 0; index < value.Length;) {
            int digit = CharUnicodeInfo.GetDecimalDigitValue(value, index);
            if (digit >= 0) {
                hasDigit = true;
                index += char.IsSurrogatePair(value, index) ? 2 : 1;
                continue;
            }

            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(value, index);
            char c = value[index];
            if (char.IsWhiteSpace(c) || c == '.' || c == ',' || c == '-' || c == '+' || c == '(' || c == ')' || c == '%') {
                index++;
                continue;
            }

            if (category == UnicodeCategory.CurrencySymbol ||
                IsEquivalentNumericPunctuation(c)) {
                index += char.IsSurrogatePair(value, index) ? 2 : 1;
                continue;
            }

            return false;
        }

        return hasDigit;
    }

    /// <summary>
    /// Parses common invoice and statement numeric cell text into a decimal value for editable document exports.
    /// </summary>
    /// <param name="text">Cell text to parse.</param>
    /// <param name="culture">Preferred culture for localized numeric text. Invariant parsing is also attempted.</param>
    /// <param name="value">Parsed decimal value when parsing succeeds.</param>
    /// <returns>True when the text can be converted to a decimal value without treating percentages as ordinary numbers.</returns>
    public static bool TryParseNumericValue(string? text, CultureInfo? culture, out decimal value) {
        value = 0m;
        string source = text?.Trim() ?? string.Empty;
        if (source.Length == 0 || ContainsPercent(source)) {
            return false;
        }

        CultureInfo effectiveCulture = culture ?? CultureInfo.InvariantCulture;
        const NumberStyles styles = NumberStyles.Number | NumberStyles.AllowCurrencySymbol | NumberStyles.AllowParentheses;
        // decimal.TryParse accepts group separators anywhere, so "31,80" would become 3180 under
        // the invariant culture. Only accept a culture's reading when its digit grouping is valid.
        bool effectiveGrouping = HasValidDigitGrouping(source, effectiveCulture);
        bool invariantGrouping = ReferenceEquals(effectiveCulture, CultureInfo.InvariantCulture)
            ? effectiveGrouping
            : HasValidDigitGrouping(source, CultureInfo.InvariantCulture);
        if (effectiveGrouping && decimal.TryParse(source, styles, effectiveCulture, out value) ||
            invariantGrouping && decimal.TryParse(source, styles, CultureInfo.InvariantCulture, out value)) {
            return true;
        }

        if (!LooksLikeNumericValue(source)) {
            return false;
        }

        return effectiveGrouping && TryParseNormalizedNumericValue(source, effectiveCulture, out value) ||
            (!ReferenceEquals(effectiveCulture, CultureInfo.InvariantCulture) &&
             invariantGrouping && TryParseNormalizedNumericValue(source, CultureInfo.InvariantCulture, out value));
    }

    /// <summary>
    /// Checks that dot and comma separators in numeric text form a valid reading for the culture: at most one
    /// decimal separator, no group separators after it, and three-digit groups after the leading integer group.
    /// </summary>
    internal static bool HasValidDigitGrouping(string text, CultureInfo culture) {
        NumberFormatInfo format = culture.NumberFormat;
        char? decimalSeparator = GetSingleSeparator(format.NumberDecimalSeparator);
        char? groupSeparator = GetSingleSeparator(format.NumberGroupSeparator);
        int[] groupSizes = format.NumberGroupSizes;
        bool threeDigitGroups = groupSizes.Length == 1 && groupSizes[0] == 3;
        var core = new System.Text.StringBuilder(text.Length);
        for (int index = 0; index < text.Length;) {
            int length = char.IsSurrogatePair(text, index) ? 2 : 1;
            if (CharUnicodeInfo.GetDecimalDigitValue(text, index) >= 0) {
                core.Append('0');
            } else {
                char c = NormalizeSeparator(text[index]);
                if (c == '.' || c == ',') core.Append(c);
            }
            index += length;
        }
        if (core.Length == 0) return true;

        bool sawDecimal = false;
        bool integerHasGroups = false;
        for (int index = 0; index < core.Length && core[index] != decimalSeparator; index++) {
            if (core[index] == groupSeparator) { integerHasGroups = true; break; }
        }
        int runLength = 0;
        int integerRun = 0;
        for (int index = 0; index < core.Length; index++) {
            char c = core[index];
            if (c == '0') { runLength++; continue; }
            if (runLength == 0 && index > 0) return false;
            if (c == decimalSeparator) {
                if (sawDecimal || !IsValidIntegerRun()) return false;
                sawDecimal = true;
            } else if (c == groupSeparator) {
                if (sawDecimal || index == 0 || !IsValidIntegerRun()) return false;
            } else {
                return false;
            }
            runLength = 0;
        }
        if (runLength == 0) return core[core.Length - 1] != groupSeparator;
        return sawDecimal || IsValidIntegerRun();

        bool IsValidIntegerRun() {
            int run = integerRun++;
            if (!threeDigitGroups || !integerHasGroups) return true;
            return run == 0 ? runLength <= 3 : runLength == 3;
        }
    }

    private static char? GetSingleSeparator(string separator) =>
        separator.Length == 1 ? NormalizeSeparator(separator[0]) : null;

    private static char NormalizeSeparator(char value) => value switch {
        '\uFF0E' => '.',
        '\uFF0C' => ',',
        _ => value
    };

    private static bool CanParseNumericColumn(IReadOnlyList<IReadOnlyList<string>> rows, int columnIndex, CultureInfo culture) {
        bool sawValue = false;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            IReadOnlyList<string> row = rows[rowIndex];
            string value = columnIndex < row.Count ? row[columnIndex] : string.Empty;
            if (string.IsNullOrWhiteSpace(value)) {
                continue;
            }

            if (!TryParseNumericValue(value, culture, out _)) {
                return false;
            }

            sawValue = true;
        }

        return sawValue;
    }

    private static bool ContainsPercent(string value) {
        for (int i = 0; i < value.Length; i++) {
            if (IsPercentSign(value[i])) {
                return true;
            }
        }

        return false;
    }

    private static bool TryParseNormalizedNumericValue(string source, CultureInfo culture, out decimal value) {
        value = 0m;
        bool negative = source.Length > 2 && IsOpenParenthesis(source[0]) && IsCloseParenthesis(source[source.Length - 1]);
        int start = negative ? 1 : 0;
        int end = negative ? source.Length - 1 : source.Length;
        var chars = new char[source.Length];
        int count = 0;
        for (int index = start; index < end;) {
            int digit = CharUnicodeInfo.GetDecimalDigitValue(source, index);
            if (digit >= 0) {
                chars[count++] = (char)('0' + digit);
                index += char.IsSurrogatePair(source, index) ? 2 : 1;
                continue;
            }

            char c = source[index];
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(source, index);
            int scalarLength = char.IsSurrogatePair(source, index) ? 2 : 1;
            index += scalarLength;
            if (char.IsWhiteSpace(c) || category == UnicodeCategory.CurrencySymbol) {
                continue;
            }
            switch (c) {
                case '-':
                case '+':
                    chars[count++] = c;
                    break;
                case '\u066B': // Arabic decimal separator
                    chars[count++] = '.';
                    break;
                case '\u066C': // Arabic thousands separator
                    break;
                case '.':
                case ',':
                case '\uFF0E': // fullwidth full stop
                case '\uFF0C': // fullwidth comma
                    char separator = c == '\uFF0E' ? '.' : c == '\uFF0C' ? ',' : c;
                    if (MatchesNumberSeparator(separator, culture.NumberFormat.NumberDecimalSeparator)) {
                        chars[count++] = '.';
                    } else if (!MatchesNumberSeparator(separator, culture.NumberFormat.NumberGroupSeparator)) {
                        return false;
                    }
                    break;
                case '\u2212':
                case '\uFE63':
                case '\uFF0D':
                    chars[count++] = '-';
                    break;
                case '\uFE62':
                case '\uFF0B':
                    chars[count++] = '+';
                    break;
                case '\'':
                case '\u02BC':
                case '\u2019':
                    break;
                default:
                    // Parentheses are valid only as one matched outer pair. Any other permitted
                    // punctuation is not part of the normalized numeric grammar.
                    return false;
            }
        }

        if (count == 0) {
            return false;
        }

        string normalized = new string(chars, 0, count);
        if (negative && normalized.Length > 0 && normalized[0] != '-') {
            normalized = "-" + normalized;
        }

        return decimal.TryParse(normalized, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
    }

    private static bool MatchesNumberSeparator(char value, string separator) =>
        separator.Length == 1 && separator[0] == value;

    private static bool IsEquivalentNumericPunctuation(char value) =>
        value == '\u066B' || value == '\u066C' ||
        value == '\uFF0E' || value == '\uFF0C' ||
        value == '\u2212' || value == '\uFE63' || value == '\uFF0D' ||
        value == '\uFE62' || value == '\uFF0B' ||
        value == '\'' || value == '\u02BC' || value == '\u2019' ||
        IsOpenParenthesis(value) || IsCloseParenthesis(value) || IsPercentSign(value);

    private static bool IsOpenParenthesis(char value) => value == '(' || value == '\uFF08';

    private static bool IsCloseParenthesis(char value) => value == ')' || value == '\uFF09';

    internal static bool IsPercentSign(char value) =>
        value == '%' || value == '\u066A' || value == '\uFE6A' || value == '\uFF05';

    private static PdfInferenceEvidence[] BuildSchemaEvidence(PdfLogicalTable table, bool hasHeader) {
        if (!hasHeader) {
            return new[] { new PdfInferenceEvidence(
                "table-schema-unknown",
                "No tagged or structural evidence is strong enough to promote a row to table schema.",
                -0.5D) };
        }
        PdfInferenceEvidence? tagged = table.Evidence.FirstOrDefault(static evidence =>
            string.Equals(evidence.Code, "table-tagged-header-row", StringComparison.Ordinal));
        if (tagged is not null) return new[] { tagged };
        PdfInferenceEvidence? emphasis = table.Evidence.FirstOrDefault(static evidence =>
            string.Equals(evidence.Code, "table-header-emphasis", StringComparison.Ordinal));
        if (emphasis is not null) return new[] { emphasis };
        if (HasStyledHeaderRow(table)) return Array.Empty<PdfInferenceEvidence>();
        PdfInferenceEvidence? typed = table.Evidence.FirstOrDefault(static evidence =>
            string.Equals(evidence.Code, TypedColumnHeaderEvidenceCode, StringComparison.Ordinal));
        return typed is not null ? new[] { typed } : Array.Empty<PdfInferenceEvidence>();
    }

    private const string TypedColumnHeaderEvidenceCode = "table-header-typed-columns";
    private const double TypedColumnHeaderSchemaConfidence = 0.75D;

    internal static PdfInferenceEvidence TypedColumnHeaderEvidence() => new(
        TypedColumnHeaderEvidenceCode,
        "The first rows hold text only, and a column below them consistently holds numbers or dates.",
        TypedColumnHeaderSchemaConfidence);

    private static bool HasTypedColumnHeaderEvidence(PdfLogicalTable table) =>
        table.Evidence.Any(IsTypedColumnHeaderEvidence);

    internal static bool IsTypedColumnHeaderEvidence(PdfInferenceEvidence evidence) =>
        string.Equals(evidence.Code, TypedColumnHeaderEvidenceCode, StringComparison.Ordinal);

    /// <summary>
    /// A first row of text over a column of numbers or dates is that column's header, as spreadsheet importers infer
    /// it. Every first-row cell must be text that is neither a number nor a date (a letter, or a label such as "#"), and
    /// at least one column must hold the same kind of value in at least 80% of at least two body rows.
    /// </summary>
    internal static bool HasTypedColumnHeaderRow(IReadOnlyList<IReadOnlyList<string>> rows, int columnCount) {
        int bodyRows = rows.Count - 1;
        if (bodyRows < 2 || columnCount < 2) return false;
        IReadOnlyList<string> first = rows[0];
        if (first.Count < columnCount) return false;
        for (int column = 0; column < columnCount; column++) {
            string value = first[column]?.Trim() ?? string.Empty;
            if (value.Length == 0 || !value.Any(static c => char.IsLetter(c) || c is '#' or '%' or '\u2116') ||
                TypedCellKind(value) != TypedCell.None) return false;
        }
        int required = Math.Max(2, (int)Math.Ceiling(bodyRows * 0.8D));
        for (int column = 0; column < columnCount; column++) {
            int numbers = 0, dates = 0;
            for (int row = 1; row < rows.Count; row++) {
                IReadOnlyList<string> cells = rows[row];
                string value = column < cells.Count ? cells[column]?.Trim() ?? string.Empty : string.Empty;
                if (value.Length == 0) continue;
                TypedCell kind = TypedCellKind(value);
                if (kind == TypedCell.Number) numbers++;
                else if (kind == TypedCell.Date) dates++;
            }
            if (numbers >= required || dates >= required) return true;
        }
        return false;
    }

    /// <summary>
    /// The number of rows above the first figures of a table that are its header, or zero. Besides a first row of text
    /// (<see cref="HasTypedColumnHeaderRow"/>) this finds headers in several rows and those with an empty corner: every column
    /// of figures needs a heading, and a further header row leaves the corner empty or fills one the rows above left open.
    /// Years and units such as "£000" are headings.
    /// </summary>
    internal static int CountTypedColumnHeaderRows(IReadOnlyList<IReadOnlyList<string>> rows, int columnCount) {
        if (HasTypedColumnHeaderRow(rows, columnCount) && !HasHeadingsBelow()) return 1;
        if (columnCount < 2 || rows.Count < 3) return 0;
        int body = 0;
        while (body < rows.Count && !HasFigure(rows[body])) body++;
        if (body == 0 || body > PdfLogicalTableLayout.MaximumHeaderRows || rows.Count - body < 2) return 0;
        bool corner = Cell(0, 0).Length == 0;
        for (int row = 1; row < body; row++) {
            bool label = Cell(row, 0).Length > 0;
            bool others = false;
            for (int column = 1; column < columnCount && !others; column++) others = Cell(row, column).Length > 0;
            // A label alone names the rows below it, and a second label is a row of its own.
            if (!others && label || label && !corner) {
                body = row;
                break;
            }
            corner &= !label;
        }
        if (body == 1 && Cell(0, 0).Length > 0 && rows[0].Count(static cell => !string.IsNullOrWhiteSpace(cell)) < columnCount) return 0;
        int required = Math.Max(2, (int)Math.Ceiling((rows.Count - body) * 0.6D));
        int typedColumns = 0;
        for (int column = 1; column < columnCount; column++) {
            int figures = 0, texts = 0;
            for (int row = body; row < rows.Count; row++) {
                string value = Cell(row, column);
                if (value.Length == 0) continue;
                if (IsFigure(value)) figures++;
                else if (value.Any(char.IsLetter)) texts++;
            }
            if (figures < required || texts > figures / 4) continue;
            bool headed = false;
            for (int row = 0; row < body && !headed; row++) headed = Cell(row, column).Length > 0;
            if (!headed) return 0;
            typedColumns++;
        }
        return typedColumns > 0 ? body : 0;

        string Cell(int row, int column) => column < rows[row].Count ? rows[row][column]?.Trim() ?? string.Empty : string.Empty;

        // Units or years below headings of one row belong to them.
        bool HasHeadingsBelow() {
            if (Cell(1, 0).Length > 0) return false;
            bool any = false;
            for (int column = 1; column < columnCount; column++) {
                string value = Cell(1, column);
                if (value.Length == 0) continue;
                if (IsFigure(value)) return false;
                any = true;
            }
            return any;
        }

        static bool HasFigure(IReadOnlyList<string> row) {
            for (int column = 1; column < row.Count; column++) {
                string value = row[column]?.Trim() ?? string.Empty;
                if (value.Length > 0 && IsFigure(value)) return true;
            }
            return false;
        }

        static bool IsFigure(string value) => value.Any(char.IsDigit) && TypedCellKind(value) != TypedCell.None && !IsYear(value) && !IsUnit(value);

        static bool IsYear(string value) => value.Length == 4 && value.All(char.IsDigit) && value[0] is '1' or '2' && value[1] is '9' or '0' or '1';

        // "£000" and "$'000" count in thousands.
        static bool IsUnit(string value) => value.EndsWith("000", StringComparison.Ordinal) && !value.Any(static c => c is >= '1' and <= '9');
    }

    private enum TypedCell { None, Number, Date }

    private static TypedCell TypedCellKind(string value) {
        // The alignment heuristic also accepts digits joined by hyphens: ISO dates are dates, and phone numbers or
        // other codes such as 555-123-4567 are neither kind.
        if (HasHyphenBetweenDigits(value)) {
            return PdfLogicalTableValueParser.TryParseDateTime(value, CultureInfo.InvariantCulture, out _) ? TypedCell.Date : TypedCell.None;
        }
        if (LooksLikeNumericValue(value) || LooksLikeCodedAmount(value) ||
            PdfLogicalTableValueParser.TryParseCurrency(value, CultureInfo.InvariantCulture, out _, out _)) return TypedCell.Number;
        return PdfLogicalTableValueParser.TryParseDateTime(value, CultureInfo.InvariantCulture, out _) ? TypedCell.Date : TypedCell.None;
    }

    private static bool HasHyphenBetweenDigits(string value) {
        for (int index = 1; index < value.Length - 1; index++) {
            if (value[index] == '-' && char.IsDigit(value[index - 1]) && char.IsDigit(value[index + 1])) return true;
        }
        return false;
    }

    private static string[] BuildUnnamedColumns(int columnCount) {
        return new string[columnCount];
    }
}
