using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    [ThreadStatic]
    private static List<RecordedShapingFindings>? t_shapingFindings;

    private List<RecordedShapingFindings>? _passedTextPreflight;

    private void DiscardPassedTextPreflight() => Volatile.Write(ref _passedTextPreflight, null);

    private readonly struct RecordedShapingFindings {
        internal RecordedShapingFindings(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics, string text, bool deferProviderCoverable) {
            Diagnostics = diagnostics;
            Text = text;
            DeferProviderCoverable = deferProviderCoverable;
        }

        internal IReadOnlyList<PdfTextShapingDiagnostic> Diagnostics { get; }
        internal string Text { get; }
        internal bool DeferProviderCoverable { get; }
    }

    private static void AddTextShapingDiagnostics(PdfCreateOptions options, IReadOnlyList<PdfTextShapingDiagnostic> diagnostics, string text, bool deferProviderCoverable) {
        if (t_deferredTextCheck is { } check) {
            check.HasFindings |= diagnostics.Count > 0;
            return;
        }
        if (diagnostics.Count > 0) t_shapingFindings?.Add(new RecordedShapingFindings(diagnostics, text, deferProviderCoverable));
        options.AddTextShapingDiagnostics(diagnostics, text, deferProviderCoverable);
    }

    /// <summary>Analyzes generated document text against the configured PDF text encoding before rendering.</summary>
    /// <param name="cancellationToken">Token checked before preflight and while visiting generated content.</param>
    /// <returns>Encoding diagnostics in generated document order.</returns>
    /// <exception cref="OperationCanceledException">The supplied token is canceled.</exception>
    /// <remarks>Opened byte-backed PDFs have no generated blocks and return an empty result after checking cancellation.</remarks>
    public IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeTextEncoding(
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_source is not null) {
            return Array.Empty<PdfTextEncodingDiagnostic>();
        }

        lock (_scriptFallbackGate) {
            IReadOnlyList<PdfTextEncodingDiagnostic> found = AnalyzeWithScriptFallbacks(cancellationToken);
            // Most documents pass with the standard fonts. Text beyond them is checked against the installed fonts that output
            // embeds in their place, and only for characters those can't draw does another font join them.
            if (found.Count > 0 && LayoutOptions().Any(options => options.EmbedDefaultFonts)) {
                PdfWriter.ApplyDefaultFontEmbedding(_blocks, _options);
                found = AnalyzeWithScriptFallbacks(cancellationToken);
                if (found.Count > 0 && AddDefaultFontFallbacks(found)) found = AnalyzeWithScriptFallbacks(cancellationToken);
            }
            return found;
        }
    }

    private IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeWithScriptFallbacks(System.Threading.CancellationToken cancellationToken) {
        var unresolved = new Dictionary<PdfCreateOptions, Dictionary<string, HashSet<string>>>();
        Dictionary<PdfCreateOptions, Dictionary<string, HashSet<string>>>? previous = t_unresolvedScriptText;
        t_unresolvedScriptText = unresolved;
        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics;
        try {
            diagnostics = AnalyzeGeneratedContent(cancellationToken);
        } finally {
            t_unresolvedScriptText = previous;
        }
        if (unresolved.Count == 0) return diagnostics;

        // The analysis skipped text whose fallback fonts can only be chosen now that it is known.
        foreach (KeyValuePair<PdfCreateOptions, Dictionary<string, HashSet<string>>> runs in unresolved)
            runs.Key.ResolveScriptFallbacks(runs.Value, cancellationToken);
        return AnalyzeGeneratedContent(cancellationToken);
    }

    /// <summary>The settings of the document, its pages and its sections, each of which has fonts of its own.</summary>
    private IEnumerable<PdfCreateOptions> LayoutOptions() {
        yield return _options;
        foreach (IPdfBlock block in _blocks) {
            if (block is PageBlock page) yield return page.Options;
            else if (block is RunningContentSectionBlock { ContinuationOptions: { } continuation }) yield return continuation;
        }
    }

    private bool AddDefaultFontFallbacks(IEnumerable<PdfTextEncodingDiagnostic> uncovered) {
        string[] characters = uncovered.Where(diagnostic => !diagnostic.IsControlCharacter && !IsBlankSpaceDiagnostic(diagnostic))
            .Select(diagnostic => diagnostic.Text).Distinct(StringComparer.Ordinal).ToArray();
        if (characters.Length == 0) return false;
        bool added = false;
        foreach (PdfCreateOptions options in LayoutOptions()) added |= options.AddDefaultFontFallbacks(characters);
        return added;
    }

    private readonly object _scriptFallbackGate = new();

    // A few text samples of each script, so that a long table doesn't keep all of its text.
    [ThreadStatic]
    private static Dictionary<PdfCreateOptions, Dictionary<string, HashSet<string>>>? t_unresolvedScriptText;

    private static bool AwaitsScriptFallbacks(PdfCreateOptions options, string? text) {
        if (t_unresolvedScriptText == null || !options.HasUnresolvedScriptText(text)) return false;
        if (!t_unresolvedScriptText.TryGetValue(options, out Dictionary<string, HashSet<string>>? runs))
            t_unresolvedScriptText.Add(options, runs = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal));
        PdfCreateOptions.CollectScriptRuns(text!, runs);
        return true;
    }

    private static bool AwaitsScriptFallbacks(PdfCreateOptions options, IEnumerable<PdfTextRun> runs) {
        if (t_unresolvedScriptText == null) return false;
        bool awaits = false;
        foreach (PdfTextRun run in runs) awaits |= AwaitsScriptFallbacks(options, run?.Text);
        return awaits;
    }

    private System.Collections.ObjectModel.ReadOnlyCollection<PdfTextEncodingDiagnostic> AnalyzeGeneratedContent(System.Threading.CancellationToken cancellationToken) {
        var diagnostics = new List<PdfTextEncodingDiagnostic>();
        ValidateFootnoteDocument();
        AnalyzeOptionsText(_options, diagnostics, string.Empty, cancellationToken);
        AnalyzeBlocks(_blocks, _options, diagnostics, string.Empty, cancellationToken);
        foreach (PdfFootnoteDefinition note in _blocks.SelectMany(PdfFootnoteTraversal.References).Distinct()) {
            cancellationToken.ThrowIfCancellationRequested();
            AnalyzeBlocks(note.Blocks, _options, diagnostics, "Footnote", cancellationToken);
            AnalyzeBlocks(note.Separator, _options, diagnostics, "FootnoteSeparator", cancellationToken);
            AnalyzeBlocks(note.ContinuationSeparator, _options, diagnostics, "FootnoteContinuationSeparator", cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return diagnostics.AsReadOnly();
    }

    /// <summary>
    /// Analyzes text for a conversion that serializes this model next. A passing analysis is kept for that
    /// serialization, which replays its shaping findings instead of analyzing unchanged content again.
    /// The first serialization or any model change discards it.
    /// </summary>
    internal IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeTextEncodingForNextOutput(
        System.Threading.CancellationToken cancellationToken) {
        var findings = new List<RecordedShapingFindings>();
        List<RecordedShapingFindings>? previous = t_shapingFindings;
        t_shapingFindings = findings;
        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics;
        try {
            diagnostics = AnalyzeTextEncoding(cancellationToken);
        } finally {
            t_shapingFindings = previous;
        }
        Volatile.Write(ref _passedTextPreflight, diagnostics.Count == 0 && _source is null ? findings : null);
        return diagnostics;
    }

    private bool TryCreateTextEncodingPreflightException(
        out PdfTextEncodingPreflightException? exception,
        System.Threading.CancellationToken cancellationToken = default) {
        if (Interlocked.Exchange(ref _passedTextPreflight, null) is { } passed) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (RecordedShapingFindings findings in passed) {
                _options.AddTextShapingDiagnostics(findings.Diagnostics, findings.Text, findings.DeferProviderCoverable);
            }
            exception = null;
            return false;
        }

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = AnalyzeTextEncoding(cancellationToken);
        if (diagnostics.Count == 0) {
            exception = null;
            return false;
        }

        if (_options.SubstituteUncoveredText && diagnostics.All(IsSubstitutableTextDiagnostic)) {
            // Layout paints these characters with a replacement and reports each of them.
            exception = null;
            return false;
        }
        _options.AddTextDiagnostics(diagnostics);
        exception = new PdfTextEncodingPreflightException(diagnostics);
        return true;
    }

    /// <summary>
    /// Whether the text is a space that output gives its width without a font for it. Form field values are drawn from
    /// their own font only and keep their findings.
    /// </summary>
    private static bool IsKeptSpace(PdfTextEncodingDiagnostic diagnostic, PdfCreateOptions options) =>
        options.KeepUncoveredSpaces && IsBlankSpaceDiagnostic(diagnostic);

    private static bool IsBlankSpaceDiagnostic(PdfTextEncodingDiagnostic diagnostic) =>
        PdfBlankSpaceFont.IsBlankSpace(diagnostic.Text) && IsSubstitutableTextDiagnostic(diagnostic);

    private static bool IsSubstitutableTextDiagnostic(PdfTextEncodingDiagnostic diagnostic) =>
        !diagnostic.IsUnpaintableColorGlyph &&
        diagnostic.Code is "missing-embedded-font-glyph" or "missing-embedded-font-fallback-glyph" or "unsupported-text-glyph";

    private static void AnalyzeBlocks(
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions options,
        List<PdfTextEncodingDiagnostic> diagnostics,
        string locationPrefix,
        System.Threading.CancellationToken cancellationToken) {
        int blockIndex = 0;
        foreach (IPdfBlock block in blocks) {
            cancellationToken.ThrowIfCancellationRequested();
            AnalyzeBlock(block, options, diagnostics, AppendLocation(locationPrefix, GetBlockLocation(block, blockIndex)), cancellationToken);
            blockIndex++;
        }
    }

    private static void AnalyzeBlock(
        IPdfBlock block,
        PdfCreateOptions options,
        List<PdfTextEncodingDiagnostic> diagnostics,
        string location,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfStandardFont defaultFont = PdfStandardFontMapper.GetFontFamily(options.DefaultFont);
        switch (block) {
            case RichParagraphBlock paragraph:
                AddRuns(diagnostics, paragraph.Runs, options, defaultFont, "PdfParagraph", location);
                break;
            case ParagraphBlock paragraph:
                AddText(diagnostics, paragraph.Text, options, defaultFont, "PdfParagraph", location);
                break;
            case HeadingBlock heading:
                if (heading.Runs != null) {
                    AddRuns(diagnostics, heading.Runs, options, GetHeadingFont(heading, options), "PdfHeading", location);
                } else {
                    AddText(diagnostics, heading.Text, options, GetHeadingFont(heading, options), "PdfHeading", location);
                }
                break;
            case PdfListBlock list:
                AnalyzeListItems(list.RichItems, list.Style ?? options.DefaultListStyleSnapshot, options, defaultFont, diagnostics, location, list.IsNumbered, list.StartingNumber, cancellationToken);
                break;
            case TableBlock table:
                AnalyzeTable(table, options, defaultFont, diagnostics, "PdfTableCell", location, cancellationToken);
                break;
            case DeferredTableBlock table:
                AnalyzeDeferredTable(table, options, defaultFont, diagnostics, location, cancellationToken);
                break;
            case TextFieldBlock textField:
                AddFormWidgetText(diagnostics, textField.Value, options, "PdfTextField", location, fieldName: textField.Name);
                break;
            case ChoiceFieldBlock choiceField:
                AnalyzeChoiceField(choiceField, options, diagnostics, location, cancellationToken);
                break;
            case FreeTextAnnotationBlock freeText:
                AddFreeTextAppearanceText(diagnostics, freeText.Contents, options, "PdfFreeTextAnnotation", location);
                break;
            case DrawingBlock drawing:
                AnalyzeDrawing(drawing, options, defaultFont, diagnostics, location, cancellationToken);
                break;
            case PdfCanvasBlock { AwaitsTextCheck: true }:
            case PdfCanvasBlock { HasCheckedText: true }:
                break;
            case PdfCanvasBlock canvas:
                AnalyzeCanvasItems(canvas.Items, options, defaultFont, diagnostics, location, cancellationToken);
                break;
            case PagedFlowBlock pagedFlow:
                AnalyzeCanvasItems(pagedFlow.Flow.PreflightItems, options, defaultFont, diagnostics, location, cancellationToken);
                break;
            case RowBlock row:
                for (int columnIndex = 0; columnIndex < row.Columns.Count; columnIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AnalyzeBlocks(row.Columns[columnIndex].Blocks, options, diagnostics, AppendLocation(location, "Column[" + columnIndex.ToString(CultureInfo.InvariantCulture) + "]"), cancellationToken);
                }
                break;
            case PageBlock page:
                AnalyzeOptionsText(page.Options, diagnostics, location, cancellationToken);
                AnalyzeBlocks(page.Blocks, page.Options, diagnostics, location, cancellationToken);
                break;
            default:
                foreach (PagedFlowBlock nested in PdfFootnoteTraversal.Descendants(block).OfType<PagedFlowBlock>())
                    AnalyzeBlock(nested, options, diagnostics, location, cancellationToken);
                break;
        }
    }

    private static void AnalyzeListItems(IReadOnlyList<PdfListItem> items, PdfListStyle? style, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, bool numbered, int startNumber, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfStandardFont markerFont = PdfStandardFontMapper.GetFontFamily(style?.MarkerFont ?? defaultFont);
        for (int itemIndex = 0; itemIndex < items.Count; itemIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfListItem item = items[itemIndex];
            string itemLocation = AppendLocation(locationPrefix, "PdfListItem[" + itemIndex.ToString(CultureInfo.InvariantCulture) + "]");
            string marker = item.Marker ??
                (numbered
                    ? (startNumber + itemIndex).ToString(CultureInfo.InvariantCulture) + "."
                    : "•");
            var markerRuns = new[] {
                new PdfTextRun(
                    marker,
                    bold: style?.MarkerBold == true,
                    italic: style?.MarkerItalic == true,
                    standardFont: markerFont,
                    fontFamily: style?.MarkerFontFamily)
            };
            AddRuns(diagnostics, markerRuns, options, markerFont, "PdfListMarker", AppendLocation(itemLocation, "Marker"));
            AddRuns(diagnostics, item.Runs, options, defaultFont, "PdfListItem", itemLocation);
        }
    }

    private static void AnalyzeTable(TableBlock table, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, string source, string locationPrefix, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        AnalyzeTableCaption(table, options, defaultFont, diagnostics, locationPrefix);
        for (int rowIndex = 0; rowIndex < table.Cells.Count; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<PdfTableCell> row = table.Cells[rowIndex];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfTableCell cell = row[cellIndex];
                if (cell.Blocks.Count == 0) AddCellRuns(diagnostics, cell.Runs, options, defaultFont, source, locationPrefix, rowIndex, cellIndex);
                else AnalyzeBlocks(cell.Blocks, options, diagnostics, CellLocation(locationPrefix, source, rowIndex, cellIndex), cancellationToken);
                AnalyzeTableFormFields(cell, options, diagnostics, source, locationPrefix, rowIndex, cellIndex, cancellationToken);
            }
        }
    }

    private static void AnalyzeDeferredTable(
        DeferredTableBlock table,
        PdfCreateOptions options,
        PdfStandardFont defaultFont,
        List<PdfTextEncodingDiagnostic> diagnostics,
        string locationPrefix,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string? caption = table.Style?.Caption;
        if (!string.IsNullOrWhiteSpace(caption)) {
            AddText(diagnostics, caption, options, defaultFont, "PdfTableCaption", AppendLocation(locationPrefix, "PdfTableCaption"));
        }

        int rowIndex = 0;
        foreach (PdfTableCell[] row in table.EnumerateRows()) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int cellIndex = 0; cellIndex < row.Length; cellIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfTableCell cell = row[cellIndex];
                AddCellRuns(diagnostics, cell.Runs, options, defaultFont, "PdfTableCell", locationPrefix, rowIndex, cellIndex);
                AnalyzeTableFormFields(cell, options, diagnostics, "PdfTableCell", locationPrefix, rowIndex, cellIndex, cancellationToken);
            }

            rowIndex++;
        }
    }

    private static string CellLocation(string locationPrefix, string source, int rowIndex, int cellIndex) =>
        AppendLocation(locationPrefix, source + "[" + rowIndex.ToString(CultureInfo.InvariantCulture) + "," + cellIndex.ToString(CultureInfo.InvariantCulture) + "]");

    // Most cells encode cleanly, so a cell's location path is built only when its text reports a finding.
    private static void AddCellRuns(List<PdfTextEncodingDiagnostic> diagnostics, IEnumerable<PdfTextRun> runs, PdfCreateOptions options,
        PdfStandardFont defaultFont, string source, string locationPrefix, int rowIndex, int cellIndex) {
        if (AwaitsScriptFallbacks(options, runs)) return;
        if (options.HasDiagnosticsReport) {
            AddRunTextShapingDiagnostics(runs, options, defaultFont, source);
        }

        if (PdfTextDiagnostics.AnalyzeGeneratedTextRuns(runs, options, defaultFont, source, string.Empty).Count == 0) return;
        string location = CellLocation(locationPrefix, source, rowIndex, cellIndex);
        foreach (PdfTextEncodingDiagnostic diagnostic in PdfTextDiagnostics.AnalyzeGeneratedTextRuns(runs, options, defaultFont, source, location)) {
            if (!IsKeptSpace(diagnostic, options)) diagnostics.Add(AnnotateDiagnostic(diagnostic, null, rowIndex, cellIndex));
        }
    }

    private static void AnalyzeTableFormFields(PdfTableCell cell, PdfCreateOptions options, List<PdfTextEncodingDiagnostic> diagnostics,
        string source, string locationPrefix, int rowIndex, int cellIndex, System.Threading.CancellationToken cancellationToken) {
        if (cell.FormFields.Count == 0) return;
        string cellLocation = CellLocation(locationPrefix, source, rowIndex, cellIndex);
        foreach (PdfTableCellFormField field in cell.FormFields) {
            cancellationToken.ThrowIfCancellationRequested();
            AnalyzeTableFormField(field, options, diagnostics, cellLocation, rowIndex, cellIndex, cancellationToken);
        }
    }

    private static void AnalyzeTableCaption(TableBlock table, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix) {
        string? caption = table.Style?.Caption;
        if (string.IsNullOrWhiteSpace(caption)) {
            return;
        }

        AddText(diagnostics, caption, options, defaultFont, "PdfTableCaption", AppendLocation(locationPrefix, "PdfTableCaption"));
    }

    private static void AnalyzeChoiceField(ChoiceFieldBlock choiceField, PdfCreateOptions options, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        for (int optionIndex = 0; optionIndex < choiceField.Options.Count; optionIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            AddFormWidgetText(diagnostics, choiceField.Options[optionIndex], options, "PdfChoiceFieldOption", AppendLocation(locationPrefix, "Option[" + optionIndex.ToString(CultureInfo.InvariantCulture) + "]"), fieldName: choiceField.Name);
        }

        for (int valueIndex = 0; valueIndex < choiceField.Values.Count; valueIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            AddFormWidgetText(diagnostics, choiceField.Values[valueIndex], options, "PdfChoiceFieldValue", AppendLocation(locationPrefix, "Value[" + valueIndex.ToString(CultureInfo.InvariantCulture) + "]"), fieldName: choiceField.Name);
        }
    }

    private static void AnalyzeTableFormField(PdfTableCellFormField field, PdfCreateOptions options, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, int rowIndex, int cellIndex, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (field.Kind == PdfTableCellFormFieldKind.Text) {
            AddFormWidgetText(diagnostics, field.Value, options, "PdfTableTextField", AppendLocation(locationPrefix, "PdfTableTextField"), tableRowIndex: rowIndex, tableColumnIndex: cellIndex, fieldName: field.Name);
            return;
        }

        for (int optionIndex = 0; optionIndex < field.Options.Count; optionIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            AddFormWidgetText(diagnostics, field.Options[optionIndex], options, "PdfTableChoiceFieldOption", AppendLocation(locationPrefix, "PdfTableChoiceFieldOption[" + optionIndex.ToString(CultureInfo.InvariantCulture) + "]"), tableRowIndex: rowIndex, tableColumnIndex: cellIndex, fieldName: field.Name);
        }

        for (int valueIndex = 0; valueIndex < field.Values.Count; valueIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            AddFormWidgetText(diagnostics, field.Values[valueIndex], options, "PdfTableChoiceFieldValue", AppendLocation(locationPrefix, "PdfTableChoiceFieldValue[" + valueIndex.ToString(CultureInfo.InvariantCulture) + "]"), tableRowIndex: rowIndex, tableColumnIndex: cellIndex, fieldName: field.Name);
        }
    }

    private static void AnalyzeDrawing(DrawingBlock drawing, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, System.Threading.CancellationToken cancellationToken) =>
        AnalyzeDrawing(drawing, options, defaultFont, diagnostics, new CanvasLocation(null, locationPrefix, null), cancellationToken);

    // Most canvas drawings are borders and fills without text, which have nothing to analyze.
    private static bool HasText(OfficeDrawing drawing) {
        for (int index = 0; index < drawing.Elements.Count; index++) {
            if (drawing.Elements[index] is OfficeDrawingText or OfficeDrawingRichText) return true;
        }
        return false;
    }

    private static void AnalyzeDrawing(DrawingBlock drawing, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, CanvasLocation locationPrefix, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        for (int elementIndex = 0; elementIndex < drawing.Drawing.Elements.Count; elementIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDrawingElement element = drawing.Drawing.Elements[elementIndex];
            PdfTextRun[] runs = element switch {
                OfficeDrawingText text when !string.IsNullOrEmpty(text.Text) => new[] {
                    CreateDiagnosticRun(text.Text, text.Font.IsBold, text.Font.IsUnderline, text.Font.IsItalic, text.Font.FamilyName)
                },
                OfficeDrawingRichText rich => rich.Runs.Where(run => run.Text.Length > 0)
                    .Select(run => CreateDiagnosticRun(run.Text, run.Bold, run.Underline, run.Italic, run.FontFamily)).ToArray(),
                _ => Array.Empty<PdfTextRun>()
            };
            if (runs.Length == 0) continue;

            AddRuns(diagnostics, runs, options, defaultFont, "PdfDrawingText", AppendLocation(locationPrefix.ToString(), "PdfDrawingText[" + elementIndex.ToString(CultureInfo.InvariantCulture) + "]"));
        }

        PdfTextRun CreateDiagnosticRun(string text, bool bold, bool underline, bool italic, string? fontFamily) =>
            new PdfTextRun(text, bold: bold, underline: underline, italic: italic,
                // The same choice painting makes: an unknown family falls back to Helvetica.
                standardFont: string.IsNullOrWhiteSpace(fontFamily) ? defaultFont
                    : PdfStandardFontMapper.TryMapFontFamily(fontFamily, out PdfStandardFont mapped) ? PdfStandardFontMapper.GetFontFamily(mapped)
                    : PdfStandardFont.Helvetica,
                fontFamily: fontFamily);
    }

    private static void AnalyzeCanvasItems(IReadOnlyList<PdfCanvasItem> items, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, System.Threading.CancellationToken cancellationToken) =>
        AnalyzeCanvasItems(items, options, defaultFont, diagnostics, new CanvasLocation(null, locationPrefix, null), cancellationToken);

    // Imported layouts nest a clip, structure or artifact around nearly every item. Their
    // location paths are only read by a diagnostic, so they are built when one is reported.
    private static void AnalyzeCanvasItems(IReadOnlyList<PdfCanvasItem> items, PdfCreateOptions options, PdfStandardFont defaultFont, List<PdfTextEncodingDiagnostic> diagnostics, CanvasLocation locationPrefix, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        for (int itemIndex = 0; itemIndex < items.Count; itemIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfCanvasItem item = items[itemIndex];
            switch (item) {
                case PdfCanvasTextItem text:
                    AddRuns(diagnostics, text.Runs, options, defaultFont, "PdfCanvasText", new CanvasLocation(locationPrefix, "PdfCanvasText", itemIndex));
                    break;
                case PdfCanvasTextBoxItem textBox:
                    AddRuns(diagnostics, textBox.GetLayoutRuns(options, cancellationToken), options, defaultFont, "PdfCanvasTextBox", new CanvasLocation(locationPrefix, "PdfCanvasTextBox", itemIndex));
                    break;
                case PdfCanvasFreeTextAnnotationItem freeText:
                    AddFreeTextAppearanceText(diagnostics, freeText.Contents, options, "PdfCanvasFreeTextAnnotation", AppendLocation(locationPrefix.ToString(), "PdfCanvasFreeTextAnnotation[" + itemIndex.ToString(CultureInfo.InvariantCulture) + "]"));
                    break;
                case PdfCanvasFormFieldItem formField:
                    AnalyzeCanvasFormField(formField, options, diagnostics, AppendLocation(locationPrefix.ToString(), "PdfCanvasFormField[" + itemIndex.ToString(CultureInfo.InvariantCulture) + "]"), cancellationToken);
                    break;
                case PdfCanvasTableItem table:
                    AnalyzeTable(table.Block, options, defaultFont, diagnostics, "PdfCanvasTableCell", AppendLocation(locationPrefix.ToString(), "PdfCanvasTable[" + itemIndex.ToString(CultureInfo.InvariantCulture) + "]"), cancellationToken);
                    break;
                case PdfCanvasClipItem clip:
                    AnalyzeCanvasItems(clip.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasClip", itemIndex), cancellationToken);
                    break;
                case PdfCanvasEffectItem effect:
                    AnalyzeCanvasItems(effect.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasEffect", itemIndex), cancellationToken);
                    break;
                case PdfCanvasStructureItem structure:
                    AnalyzeCanvasItems(structure.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasStructure", itemIndex), cancellationToken);
                    break;
                case PdfCanvasActualTextItem actualText:
                    AnalyzeCanvasItems(actualText.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasActualText", itemIndex), cancellationToken);
                    break;
                case PdfCanvasArtifactItem artifact:
                    AnalyzeCanvasItems(artifact.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasArtifact", itemIndex), cancellationToken);
                    break;
                case PdfCanvasFigureItem figure:
                    AnalyzeCanvasItems(figure.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasFigure", itemIndex), cancellationToken);
                    break;
                case PdfCanvasCellAnchorItem cellAnchor:
                    AnalyzeCanvasItems(cellAnchor.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasCellAnchor", itemIndex), cancellationToken);
                    break;
                case PdfCanvasParagraphAnchorItem paragraphAnchor:
                    AnalyzeCanvasItems(paragraphAnchor.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasParagraphAnchor", itemIndex), cancellationToken);
                    break;
                case PdfCanvasVerticalMarginAnchorItem verticalAnchor:
                    AnalyzeCanvasItems(verticalAnchor.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasMarginAnchor", itemIndex), cancellationToken);
                    break;
                case PdfCanvasMarginAnchorItem marginAnchor:
                    AnalyzeCanvasItems(marginAnchor.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasMarginAnchor", itemIndex), cancellationToken);
                    break;
                case PdfCanvasBehindTextItem behindText:
                    AnalyzeCanvasItems(behindText.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasBehindText", itemIndex), cancellationToken);
                    break;
                case PdfCanvasInFrontOfTextItem inFrontOfText:
                    AnalyzeCanvasItems(inFrontOfText.Items, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasInFrontOfText", itemIndex), cancellationToken);
                    break;
                case PdfCanvasDrawingItem drawing:
                    if (HasText(drawing.Block.Drawing)) AnalyzeDrawing(drawing.Block, options, defaultFont, diagnostics, new CanvasLocation(locationPrefix, "PdfCanvasDrawing", itemIndex), cancellationToken);
                    break;
            }
        }
    }

    private static void AnalyzeCanvasFormField(PdfCanvasFormFieldItem field, PdfCreateOptions options, List<PdfTextEncodingDiagnostic> diagnostics, string location, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (field.Kind == PdfCanvasFormFieldKind.Text) {
            AddFormWidgetText(diagnostics, field.Value, options, "PdfCanvasTextField", location, fieldName: field.Name);
            return;
        }
        if (field.Kind != PdfCanvasFormFieldKind.Choice) return;
        if (field.ChoiceOptions.Count > 0) {
            for (int optionIndex = 0; optionIndex < field.ChoiceOptions.Count; optionIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfFormFieldOption option = field.ChoiceOptions[optionIndex];
                string optionLocation = AppendLocation(location, "Option[" + optionIndex.ToString(CultureInfo.InvariantCulture) + "]");
                AddFormWidgetText(diagnostics, option.ExportValue, options, "PdfCanvasChoiceFieldExportValue", AppendLocation(optionLocation, "ExportValue"), fieldName: field.Name);
                AddFormWidgetText(diagnostics, option.DisplayText, options, "PdfCanvasChoiceFieldDisplayText", AppendLocation(optionLocation, "DisplayText"), fieldName: field.Name);
            }
        } else {
            for (int optionIndex = 0; optionIndex < field.Options.Count; optionIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                AddFormWidgetText(diagnostics, field.Options[optionIndex], options, "PdfCanvasChoiceFieldOption", AppendLocation(location, "Option[" + optionIndex.ToString(CultureInfo.InvariantCulture) + "]"), fieldName: field.Name);
            }
        }
        for (int valueIndex = 0; valueIndex < field.Values.Count; valueIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            AddFormWidgetText(diagnostics, field.Values[valueIndex], options, "PdfCanvasChoiceFieldValue", AppendLocation(location, "Value[" + valueIndex.ToString(CultureInfo.InvariantCulture) + "]"), fieldName: field.Name);
        }
    }

    private static void AnalyzeOptionsText(PdfCreateOptions options, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var seenPageText = new HashSet<string>(StringComparer.Ordinal);
        AnalyzeTextWatermark(options.TextWatermarkSnapshot, options, diagnostics, locationPrefix, "PdfTextWatermark");
        AnalyzeTextWatermark(options.FirstPageTextWatermarkSnapshot, options, diagnostics, locationPrefix, "PdfFirstPageTextWatermark");
        AnalyzeTextWatermark(options.EvenPageTextWatermarkSnapshot, options, diagnostics, locationPrefix, "PdfEvenPageTextWatermark");

        AnalyzePageTextForVariant(options, pageNumber: 1, diagnostics, seenPageText, locationPrefix, cancellationToken);
        AnalyzePageTextForVariant(options, pageNumber: 2, diagnostics, seenPageText, locationPrefix, cancellationToken);
        AnalyzePageTextForVariant(options, pageNumber: 3, diagnostics, seenPageText, locationPrefix, cancellationToken);
    }

    private static void AnalyzeTextWatermark(PdfTextWatermark? watermark, PdfCreateOptions options, List<PdfTextEncodingDiagnostic> diagnostics, string locationPrefix, string source) {
        if (watermark is null) {
            return;
        }

        PdfStandardFont watermarkFont = PdfStandardFontMapper.GetStyledFont(watermark.Font, watermark.Bold, watermark.Italic);
        AddText(diagnostics, watermark.Text, options, watermarkFont, source, AppendLocation(locationPrefix, source));
    }

    private static void AnalyzePageTextForVariant(PdfCreateOptions options, int pageNumber, List<PdfTextEncodingDiagnostic> diagnostics, HashSet<string> seenPageText, string locationPrefix, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        AnalyzePageText(isHeader: true);
        AnalyzePageText(isHeader: false);

        void AnalyzePageText(bool isHeader) {
            if (!(isHeader ? options.HasHeaderTextContentForPage(pageNumber) : options.HasFooterTextContentForPage(pageNumber))) return;
            string source = isHeader ? "PdfHeader" : "PdfFooter";
            string location = AppendLocation(locationPrefix, source + "[page=" + pageNumber.ToString(CultureInfo.InvariantCulture) + "]");
            PdfStandardFont font = isHeader ? options.HeaderFont : options.FooterFont;
            string? family = isHeader ? options.HeaderFontFamily : options.FooterFontFamily;
            PdfPageTextZoneSegments? zoneSegments = isHeader ? options.GetHeaderZoneSegmentsForPage(pageNumber) : options.GetFooterZoneSegmentsForPage(pageNumber);
            var zones = isHeader ? options.GetHeaderZonesForPage(pageNumber) : options.GetFooterZonesForPage(pageNumber);
            IReadOnlyList<PdfFooterSegment>? segments = isHeader ? options.GetHeaderSegmentsForPage(pageNumber) : options.GetFooterSegmentsForPage(pageNumber);
            // Match the effective content chosen by page text painting and font-resource preparation.
            if (zoneSegments?.HasContent == true) {
                AddZoneSegments(diagnostics, seenPageText, zoneSegments, options, font, family, source, location, pageNumber, cancellationToken);
            } else if (!string.IsNullOrEmpty(zones.Left) || !string.IsNullOrEmpty(zones.Center) || !string.IsNullOrEmpty(zones.Right)) {
                AddZones(diagnostics, seenPageText, zones, options, font, family, source, location, pageNumber);
            } else if (segments != null && segments.Count > 0) {
                AddSegments(diagnostics, seenPageText, segments, options, font, family, source, location, pageNumber, cancellationToken);
            } else {
                AddPageText(diagnostics, seenPageText,
                    isHeader ? options.GetHeaderFormatForPage(pageNumber) : options.GetFooterFormatForPage(pageNumber),
                    options, font, family, source, location, pageNumber);
            }
        }
    }

    private static void AddSegments(List<PdfTextEncodingDiagnostic> diagnostics, HashSet<string> seenPageText, IReadOnlyList<PdfFooterSegment>? segments, PdfCreateOptions options, PdfStandardFont font, string? fontFamily, string source, string locationPrefix, int pageNumber, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (segments is null) {
            return;
        }

        for (int segmentIndex = 0; segmentIndex < segments.Count; segmentIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfFooterSegment? segment = segments[segmentIndex];
            if (segment is null) {
                throw new ArgumentException(source + " segments cannot contain null entries.");
            }

            if (segment.Kind == PdfFooterSegmentKind.Text) {
                string location = AppendLocation(locationPrefix, "Segment[" + segmentIndex.ToString(CultureInfo.InvariantCulture) + "]");
                if (segment.StyledRun != null) {
                    AddPageStyledRun(diagnostics, seenPageText, segment.StyledRun, options, font, fontFamily, source, location, pageNumber);
                } else {
                    AddPageText(diagnostics, seenPageText, segment.Text, options, font, fontFamily, source, location, pageNumber);
                }
            }
        }
    }

    private static void AddPageStyledRun(List<PdfTextEncodingDiagnostic> diagnostics, HashSet<string> seenPageText, PdfTextRun run, PdfCreateOptions options, PdfStandardFont font, string? fontFamily, string source, string location, int pageNumber) {
        string effectiveFontFamily = run.FontFamily ?? fontFamily ?? string.Empty;
        string key = source + "|StyledRun|" + (run.StandardFont?.ToString() ?? font.ToString()) + "|" + effectiveFontFamily + "|" + run.Bold + "|" + run.Italic + "|" + run.Text;
        if (!seenPageText.Add(key)) {
            return;
        }

        var effectiveRun = new PdfTextRun(
            run.Text,
            bold: run.Bold,
            underline: run.Underline,
            color: run.Color,
            italic: run.Italic,
            strikethrough: run.Strikethrough,
            fontSize: run.FontSize,
            standardFont: run.StandardFont,
            baseline: run.Baseline,
            backgroundColor: run.BackgroundColor,
            fontFamily: string.IsNullOrEmpty(effectiveFontFamily) ? null : effectiveFontFamily,
            underlineStyle: run.UnderlineStyle,
            strikethroughStyle: run.StrikethroughStyle,
            decorationColor: run.DecorationColor)
            .WithSpacingFrom(run).WithFeatureSettings(run.FeatureSettings)
            .WithTextDirection(run.TextDirection);
        AddRuns(diagnostics, new[] { effectiveRun }, options, font, source, location, pageNumber: pageNumber);
    }

    private static void AddZones(List<PdfTextEncodingDiagnostic> diagnostics, HashSet<string> seenPageText, (string? Left, string? Center, string? Right) zones, PdfCreateOptions options, PdfStandardFont font, string? fontFamily, string source, string locationPrefix, int pageNumber) {
        AddPageText(diagnostics, seenPageText, zones.Left, options, font, fontFamily, source, AppendLocation(locationPrefix, "Left"), pageNumber);
        AddPageText(diagnostics, seenPageText, zones.Center, options, font, fontFamily, source, AppendLocation(locationPrefix, "Center"), pageNumber);
        AddPageText(diagnostics, seenPageText, zones.Right, options, font, fontFamily, source, AppendLocation(locationPrefix, "Right"), pageNumber);
    }

    private static void AddZoneSegments(List<PdfTextEncodingDiagnostic> diagnostics, HashSet<string> seenPageText, PdfPageTextZoneSegments? zones, PdfCreateOptions options, PdfStandardFont font, string? fontFamily, string source, string locationPrefix, int pageNumber, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (zones == null) return;
        AddSegments(diagnostics, seenPageText, zones.Left, options, font, fontFamily, source, AppendLocation(locationPrefix, "Left"), pageNumber, cancellationToken);
        AddSegments(diagnostics, seenPageText, zones.Center, options, font, fontFamily, source, AppendLocation(locationPrefix, "Center"), pageNumber, cancellationToken);
        AddSegments(diagnostics, seenPageText, zones.Right, options, font, fontFamily, source, AppendLocation(locationPrefix, "Right"), pageNumber, cancellationToken);
    }

    private static void AddText(List<PdfTextEncodingDiagnostic> diagnostics, string? text, PdfCreateOptions options, PdfStandardFont font, string source, string location, int? pageNumber = null, int? tableRowIndex = null, int? tableColumnIndex = null, string? fieldName = null) {
        if (string.IsNullOrEmpty(text) || AwaitsScriptFallbacks(options, text)) {
            return;
        }

        if (options.HasDiagnosticsReport) {
            AddTextShapingDiagnostics(options,
                PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text!, source),
                text!,
                ShouldDeferProviderCoveredTextShapingDiagnostics(options, font, text!));
        }

        IReadOnlyList<PdfTextEncodingDiagnostic> textDiagnostics = PdfTextDiagnostics.AnalyzeGeneratedText(text!, options, font, source, location);
        foreach (PdfTextEncodingDiagnostic diagnostic in textDiagnostics) {
            if (IsKeptSpace(diagnostic, options)) continue;
            diagnostics.Add(AnnotateDiagnostic(diagnostic, pageNumber, tableRowIndex, tableColumnIndex, fieldName));
        }
    }

    private static void AddFormWidgetText(List<PdfTextEncodingDiagnostic> diagnostics, string? text, PdfCreateOptions options, string source, string location, int? tableRowIndex = null, int? tableColumnIndex = null, string? fieldName = null) {
        if (string.IsNullOrEmpty(text) || AwaitsScriptFallbacks(options, text)) {
            return;
        }

        IReadOnlyList<PdfTextEncodingDiagnostic> textDiagnostics = AnalyzeFormWidgetText(text!, options, source, location);
        foreach (PdfTextEncodingDiagnostic diagnostic in textDiagnostics) {
            diagnostics.Add(AnnotateDiagnostic(diagnostic, pageNumber: null, tableRowIndex, tableColumnIndex, fieldName));
        }
    }

    private static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeFormWidgetText(string text, PdfCreateOptions options, string source, string location) {
        IReadOnlyList<PdfTextEncodingDiagnostic> generatedDiagnostics = PdfTextDiagnostics.AnalyzeGeneratedText(text, options, PdfStandardFont.Helvetica, source, location);
        if (generatedDiagnostics.Count == 0) {
            return Array.Empty<PdfTextEncodingDiagnostic>();
        }

        PdfEmbeddedFontFallbackSet? fallbackSet = options.EmbeddedFontFallbacksSnapshot;
        if (fallbackSet != null) {
            PdfTextFallbackPlan plan = fallbackSet.PlanText(text, source);
            if (plan.IsFullyCovered) {
                return Array.Empty<PdfTextEncodingDiagnostic>();
            }

            return plan.Diagnostics;
        }

        return generatedDiagnostics;
    }

    private static void AddFreeTextAppearanceText(List<PdfTextEncodingDiagnostic> diagnostics, string? text, PdfCreateOptions options, string source, string location) {
        if (string.IsNullOrEmpty(text) || !options.TryGetEmbeddedStandardFont(PdfStandardFont.Helvetica, out _)) {
            return;
        }

        IReadOnlyList<PdfTextEncodingDiagnostic> textDiagnostics = PdfTextDiagnostics.AnalyzeWinAnsiText(text!, source, location);
        foreach (PdfTextEncodingDiagnostic diagnostic in textDiagnostics) {
            diagnostics.Add(AnnotateDiagnostic(diagnostic, pageNumber: null, tableRowIndex: null, tableColumnIndex: null));
        }
    }

    private static void AddPageText(List<PdfTextEncodingDiagnostic> diagnostics, HashSet<string> seenPageText, string? text, PdfCreateOptions options, PdfStandardFont font, string? fontFamily, string source, string location, int pageNumber) {
        if (string.IsNullOrEmpty(text) || AwaitsScriptFallbacks(options, text)) {
            return;
        }

        string key = source + "|" + font + "|" + fontFamily + "|" + text;
        if (seenPageText.Add(key)) {
            PdfStandardFont fallbackFont = PdfStandardFontMapper.GetFontFamily(font);
            var runs = new[] {
                new PdfTextRun(
                    text!,
                    bold: IsBoldStandardFont(font),
                    italic: IsItalicStandardFont(font),
                    standardFont: fallbackFont,
                    fontFamily: fontFamily)
            };
            if (options.HasDiagnosticsReport) {
                AddRunTextShapingDiagnostics(runs, options, fallbackFont, source);
            }

            IReadOnlyList<PdfTextEncodingDiagnostic> runDiagnostics = PdfTextDiagnostics.AnalyzeGeneratedTextRuns(runs, options, fallbackFont, source, location);
            foreach (PdfTextEncodingDiagnostic diagnostic in runDiagnostics) {
                if (!IsKeptSpace(diagnostic, options)) diagnostics.Add(diagnostic.WithPageLocation(location, pageNumber));
            }
        }
    }

    private static void AddRuns(List<PdfTextEncodingDiagnostic> diagnostics, IEnumerable<PdfTextRun> runs, PdfCreateOptions options, PdfStandardFont defaultFont, string source, CanvasLocation location) {
        if (AwaitsScriptFallbacks(options, runs)) return;
        if (options.HasDiagnosticsReport) {
            AddRunTextShapingDiagnostics(runs, options, defaultFont, source);
        }

        // Analyse once without the path; only text that reports a finding is analysed again with it.
        if (PdfTextDiagnostics.AnalyzeGeneratedTextRuns(runs, options, defaultFont, source, string.Empty).Count == 0) return;
        foreach (PdfTextEncodingDiagnostic diagnostic in PdfTextDiagnostics.AnalyzeGeneratedTextRuns(runs, options, defaultFont, source, location.ToString())) {
            if (!IsKeptSpace(diagnostic, options)) diagnostics.Add(AnnotateDiagnostic(diagnostic, null, null, null));
        }
    }

    /// <summary>A canvas item path, joined into its diagnostic location only when read.</summary>
    private sealed class CanvasLocation {
        private readonly CanvasLocation? _parent;
        private readonly string _segment;
        private readonly int? _index;
        private string? _text;

        internal CanvasLocation(CanvasLocation? parent, string segment, int? index) {
            _parent = parent;
            _segment = segment;
            _index = index;
        }

        public override string ToString() => _text ??= _parent == null
            ? _segment
            : AppendLocation(_parent.ToString(), _segment + "[" + _index!.Value.ToString(CultureInfo.InvariantCulture) + "]");
    }

    private static void AddRuns(List<PdfTextEncodingDiagnostic> diagnostics, IEnumerable<PdfTextRun> runs, PdfCreateOptions options, PdfStandardFont defaultFont, string source, string location, int? tableRowIndex = null, int? tableColumnIndex = null, int? pageNumber = null) {
        if (AwaitsScriptFallbacks(options, runs)) return;
        if (options.HasDiagnosticsReport) {
            AddRunTextShapingDiagnostics(runs, options, defaultFont, source);
        }

        IReadOnlyList<PdfTextEncodingDiagnostic> runDiagnostics = PdfTextDiagnostics.AnalyzeGeneratedTextRuns(runs, options, defaultFont, source, location);
        foreach (PdfTextEncodingDiagnostic diagnostic in runDiagnostics) {
            if (!IsKeptSpace(diagnostic, options)) diagnostics.Add(AnnotateDiagnostic(diagnostic, pageNumber, tableRowIndex, tableColumnIndex));
        }
    }

    private static bool IsBoldStandardFont(PdfStandardFont font) =>
        font is PdfStandardFont.HelveticaBold or
            PdfStandardFont.HelveticaBoldOblique or
            PdfStandardFont.TimesBold or
            PdfStandardFont.TimesBoldItalic or
            PdfStandardFont.CourierBold or
            PdfStandardFont.CourierBoldOblique;

    private static bool IsItalicStandardFont(PdfStandardFont font) =>
        font is PdfStandardFont.HelveticaOblique or
            PdfStandardFont.HelveticaBoldOblique or
            PdfStandardFont.TimesItalic or
            PdfStandardFont.TimesBoldItalic or
            PdfStandardFont.CourierOblique or
            PdfStandardFont.CourierBoldOblique;

    private static void AddRunTextShapingDiagnostics(IEnumerable<PdfTextRun> runs, PdfCreateOptions options, PdfStandardFont defaultFont, string source) {
        foreach (PdfTextRun sourceRun in runs) {
            // Adapter-owned runs already carry contextual forms and visual order. The writer
            // preserves those glyphs, while the separate encoding pass still validates coverage.
            if (sourceRun == null || sourceRun.PreservesPaintedGlyphs || string.Equals(sourceRun.Text, "\n", StringComparison.Ordinal) || string.Equals(sourceRun.Text, "\t", StringComparison.Ordinal)) {
                continue;
            }

            if (PdfCharacterFallback.TrySplit(sourceRun, options, defaultFont) is { } parts) {
                int offset = 0;
                foreach (PdfTextRun part in parts) {
                    AddResolvedRunTextShapingDiagnostics(part, options, defaultFont, source, offset);
                    offset += PdfCharacterFallback.GetSourceLength(sourceRun.Text, offset, part);
                }
            } else {
                AddResolvedRunTextShapingDiagnostics(sourceRun, options, defaultFont, source);
            }
        }
    }

    private static void AddResolvedRunTextShapingDiagnostics(PdfTextRun part, PdfCreateOptions options, PdfStandardFont defaultFont, string source, int indexOffset = 0) {
        // Only a run carrying a planned fallback can resolve to other runs.
        if (part.PlannedFontFallback == null) {
            AddRunTextShapingDiagnostic(part, options, defaultFont, source, indexOffset);
            return;
        }
        foreach (PdfTextRun run in options.ResolvePlannedNamedFallbackRuns(part)) {
            AddRunTextShapingDiagnostic(run, options, defaultFont, source);
        }
    }

    private static void AddRunTextShapingDiagnostic(PdfTextRun run, PdfCreateOptions options, PdfStandardFont defaultFont, string source, int indexOffset = 0) {
        PdfStandardFont runFont = ResolveDiagnosticRunFont(defaultFont, run);
        AddTextShapingDiagnostics(options,
            PdfTextDiagnostics.AnalyzeAdvancedTextLayoutPart(run.Text, source, indexOffset),
            run.Text,
            ShouldDeferProviderCoveredTextShapingDiagnostics(options, runFont, run.Text, run));
    }

    private static bool ShouldDeferProviderCoveredTextShapingDiagnostics(
        PdfCreateOptions options, PdfStandardFont font, string text, PdfTextRun? run = null) {
        if (options.TextShapingProviderSnapshot == null && options.TextShapingModeFor(text) != PdfTextShapingMode.OpenTypeLigatures) {
            return false;
        }

        // Named families use the same provider path as embedded standard slots.
        // Leave their shaping warning to the writer, which observes actual provider
        // success and still reports a declined run rather than assuming coverage.
        if (run != null && options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace face)
            && ((options.TryGetNamedFontProgram(face, out PdfTrueTypeFontProgram? trueType) && trueType != null)
                || (options.TryGetNamedOpenTypeCffFontProgram(face, out PdfOpenTypeCffFontProgram? cff) && cff != null))) {
            return true;
        }

        if (HasEmbeddedFontProgram(options, font)) {
            return true;
        }

        PdfEmbeddedFontFallbackSet? fallbackSet = options.EmbeddedFontFallbacksSnapshot;
        if (fallbackSet == null || string.IsNullOrEmpty(text)) {
            return false;
        }

        PdfTextFallbackPlan plan = fallbackSet.PlanText(text, shapingMode: options.TextShapingModeFor(text));
        if (!plan.IsFullyCovered) {
            return false;
        }

        foreach (PdfTextFallbackSegment segment in plan.Segments) {
            if (segment.FontIndex >= 0 &&
                segment.FontIndex < fallbackSet.FontSlots.Count &&
                HasEmbeddedFontProgram(options, fallbackSet.FontSlots[segment.FontIndex])) {
                return true;
            }
        }

        return false;
    }

    private static bool HasEmbeddedFontProgram(PdfCreateOptions options, PdfStandardFont font) =>
        (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? fontProgram) && fontProgram != null) ||
        (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cffFontProgram) && cffFontProgram != null);

    private static PdfStandardFont ResolveDiagnosticRunFont(PdfStandardFont defaultFont, PdfTextRun run) {
        PdfStandardFont font = run.StandardFont ?? defaultFont;
        if (run.Bold && run.Italic) {
            return PdfStandardFontMapper.GetStyledFont(font, bold: true, italic: true);
        }

        if (run.Bold) {
            return PdfStandardFontMapper.GetStyledFont(font, bold: true, italic: false);
        }

        if (run.Italic) {
            return PdfStandardFontMapper.GetStyledFont(font, bold: false, italic: true);
        }

        return font;
    }

    private static PdfTextEncodingDiagnostic AnnotateDiagnostic(PdfTextEncodingDiagnostic diagnostic, int? pageNumber, int? tableRowIndex, int? tableColumnIndex, string? fieldName = null) {
        PdfTextEncodingDiagnostic annotated = diagnostic;
        if (pageNumber.HasValue) {
            annotated = annotated.WithPageNumber(pageNumber.Value);
        }

        if (tableRowIndex.HasValue && tableColumnIndex.HasValue) {
            annotated = annotated.WithTableCell(tableRowIndex.Value, tableColumnIndex.Value);
        }

        if (!string.IsNullOrWhiteSpace(fieldName)) {
            annotated = annotated.WithFieldName(fieldName!);
        }

        return annotated;
    }

    private static PdfStandardFont GetHeadingFont(HeadingBlock heading, PdfCreateOptions options) {
        PdfHeadingStyle? style = heading.Style ?? options.DefaultHeadingStylesSnapshot?.GetSnapshot(heading.Level);
        return PdfStandardFontMapper.GetStyledFont(options.DefaultFont, style?.Bold ?? true, italic: false);
    }

    private static string GetBlockLocation(IPdfBlock block, int blockIndex) {
        string index = blockIndex.ToString(CultureInfo.InvariantCulture);
        return block switch {
            RichParagraphBlock => "PdfParagraph[" + index + "]",
            ParagraphBlock => "PdfParagraph[" + index + "]",
            HeadingBlock => "PdfHeading[" + index + "]",
            BulletListBlock => "PdfBulletList[" + index + "]",
            NumberedListBlock => "PdfNumberedList[" + index + "]",
            TableBlock => "PdfTable[" + index + "]",
            TextFieldBlock => "PdfTextField[" + index + "]",
            SignatureFieldBlock => "PdfSignatureField[" + index + "]",
            ChoiceFieldBlock => "PdfChoiceField[" + index + "]",
            FreeTextAnnotationBlock => "PdfFreeTextAnnotation[" + index + "]",
            DrawingBlock => "PdfDrawing[" + index + "]",
            PdfCanvasBlock => "PdfCanvas[" + index + "]",
            RowBlock => "PdfRow[" + index + "]",
            PageBlock => "PdfPage[" + index + "]",
            _ => "PdfBlock[" + index + "]"
        };
    }

    private static string AppendLocation(string prefix, string segment) {
        if (string.IsNullOrWhiteSpace(prefix)) {
            return segment ?? string.Empty;
        }

        if (string.IsNullOrWhiteSpace(segment)) {
            return prefix;
        }

        return prefix + "." + segment;
    }
}
