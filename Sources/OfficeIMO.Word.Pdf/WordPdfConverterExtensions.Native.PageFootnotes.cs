using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private sealed record NativePageFootnoteSource(NativeNoteKey Key, WordSection Section,
        IReadOnlyList<WordParagraph> Paragraphs, PdfCore.PdfFootnoteDefinition Definition);

    private static void RegisterNativePageFootnoteFonts(WordDocument document, PdfCore.PdfCreateOptions options,
        HashSet<string> families, HashSet<PdfCore.PdfStandardFont> slots, bool embedSystemFonts, NativeFontMap fonts) {
        HashSet<NativeNoteKey> referenced = CollectNativeRenderedNoteKeys(document);
        if (referenced.Count == 0) return;
        IEnumerable<OfficeXmlNode> ordinaryNotes = document.FootnotesNode().WElements("footnote")
            .Where(note => WordXml.ParseInt64(note.WAttr("id")) is long id && referenced.Contains(GetNativeFootnoteKey(id)) && WordConverterNodes.IsOrdinaryNote(note))
            .Concat(document.EndnotesNode().WElements("endnote")
                .Where(note => WordXml.ParseInt64(note.WAttr("id")) is long id && referenced.Contains(GetNativeEndnoteKey(id)) && WordConverterNodes.IsOrdinaryNote(note)));
        var selectedStories = new List<OfficeXmlNode>();
        if (referenced.Any(key => key.Kind == NativeNoteKind.Footnote)) {
            var stories = ResolveNativePageFootnoteStories(document);
            selectedStories.AddRange(new[] { stories.Separator, stories.ContinuationSeparator,
                stories.ContinuationNotice }.Where(story => story.Exists));
        }
        if (referenced.Any(key => key.Kind == NativeNoteKind.Endnote)) {
            var stories = ResolveNativeEndnoteStories(document);
            selectedStories.AddRange(new[] { stories.Separator, stories.ContinuationSeparator,
                stories.ContinuationNotice }.Where(story => story.Exists));
        }
        foreach (OfficeXmlNode note in ordinaryNotes.Concat(selectedStories).Distinct()) {
            IReadOnlyList<WordParagraph> paragraphs = note.ModelDescendants("p")
                .Select(paragraph => document.ParagraphView(paragraph)).ToArray();
            using WordDocumentTraversal.ListMarkerRenderScope markerScope = WordDocumentTraversal
                .BuildNoteListMarkersForRendering(document, paragraphs);
            foreach (WordElement element in GetNativeNoteElements(document, note))
                RegisterNativeElementFonts(element, options, families, slots, embedSystemFonts, fonts);
        }
    }

    /// <summary>The notes the export draws: those referenced from visible runs of the body and the active headers and footers.</summary>
    private static HashSet<NativeNoteKey> CollectNativeRenderedNoteKeys(WordDocument document) {
        var referenced = new HashSet<NativeNoteKey>();
        foreach (WordSection section in document.Sections) {
            foreach (OfficeXmlNode reference in EnumerateNativeNoteParagraphs(section.Elements)
                .SelectMany(paragraph => EnumerateNativeVisibleNoteReferences(paragraph)))
                if (GetNativeNoteReferenceKey(reference) is NativeNoteKey key) referenced.Add(key);
            foreach (WordHeaderFooter story in EnumerateNativeActiveRunningStories(section))
                foreach (OfficeXmlNode reference in EnumerateNativeRunningFootnoteReferences(story))
                    if (WordXml.ParseInt64(reference.WAttr("id")) is long id) referenced.Add(GetNativeFootnoteKey(id));
        }
        return referenced;
    }

    private static IEnumerable<OfficeXmlNode> EnumerateNativeRunningFootnoteReferences(WordHeaderFooter story) =>
        EnumerateNativeNoteParagraphs(CollapseNativeParagraphElements(story.Elements))
            .SelectMany(paragraph => EnumerateNativeVisibleNoteReferences(paragraph))
            .Where(reference => reference.IsW("footnoteReference")).Distinct();

    private static bool IsNativeNoteReference(OfficeXmlNode element) =>
        element.IsW("footnoteReference") || element.IsW("endnoteReference");

    private static IEnumerable<OfficeXmlNode> EnumerateNativeVisibleNoteReferences(WordParagraph paragraph, int textBoxDepth = 0) {
        // Note-free paragraphs need no recursive inventory. In particular, do
        // not impose note traversal limits on an otherwise supported cell box.
        OfficeXmlNode source = paragraph.Node();
        if (source.IsNone || !source.DescendantElements().Any(IsNativeNoteReference)) yield break;
        if (textBoxDepth > MaximumNativeHeaderFooterTextBoxNestingDepth)
            throw new InvalidDataException($"Text-box nesting exceeds the supported limit of {MaximumNativeHeaderFooterTextBoxNestingDepth} levels.");
        List<WordParagraph> runs = GetNativeRuns(paragraph, includeInlineContentControls: true);
        foreach (WordParagraph run in runs) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            foreach (OfficeXmlNode child in run.EffectiveRunContentNodes())
                if (IsNativeNoteReference(child)) yield return child;
        }
        foreach (WordTextBox box in GetNativeVisibleTextBoxes(paragraph, runs))
            foreach (WordParagraph inner in GetNativeTextBoxParagraphs(box))
                foreach (OfficeXmlNode reference in EnumerateNativeVisibleNoteReferences(inner, textBoxDepth + 1))
                    yield return reference;
    }

    private static void CollectNativeRunningFootnoteFallback(WordSection section, List<PdfFootnote> fallback,
        NativeNoteNumbering notes, WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fonts) {
        var seen = new HashSet<OfficeXmlNode>();
        foreach (WordHeaderFooter story in EnumerateNativeActiveRunningStories(section)) {
            foreach (OfficeXmlNode reference in EnumerateNativeRunningFootnoteReferences(story)) {
                if (!seen.Add(reference) || WordXml.ParseInt64(reference.WAttr("id")) is not long id) continue;
                OfficeXmlNode source = section._document.FindFootnoteNode(id);
                if (source.IsNone) continue;
                AddNativeFootnote(section._document, id, fallback, notes);
                if (!CanProjectNativePageNote(source, section, defaults, fonts, options, recordDiagnostics: false))
                    ReportNativeFootnoteFallbackContent(source, options);
                notes.ReportPlacementFallback();
            }
        }
    }

    private static bool TryPrepareNativePageFootnotes(INativePdfFlow flow, WordSection section,
        IReadOnlyList<WordElement> elements, NativeNoteNumbering notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fonts, double? narrowestFrame) {
        List<OfficeXmlNode> references = EnumerateNativeNoteParagraphs(elements)
            .SelectMany(paragraph => EnumerateNativeVisibleNoteReferences(paragraph))
            .Where(reference => reference.IsW("footnoteReference") && WordXml.ParseInt64(reference.WAttr("id")) is long)
            .Distinct().ToList();
        if (references.Count == 0) return true;
        bool qualified = true;
        string? bodyProfileGap = null;
        var sources = new List<(NativeNoteKey Key, OfficeXmlNode Source)>();
        foreach (OfficeXmlNode reference in references) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (WordXml.ParseInt64(reference.WAttr("id")) is not long id) continue;
            OfficeXmlNode source = section._document.FindFootnoteNode(id);
            if (source.IsNone) continue;
            if (!CanProjectNativePageNoteReference(section._document, reference) ||
                reference.Ancestors().Any(control => control.IsRunContentControl() && !CanProjectNativePageNoteControl(control)) ||
                !CanProjectNativePageNote(source, section, defaults, fonts, options)) {
                qualified = false;
            } else if (narrowestFrame is double frameWidth && !FitsNativePageNoteFrame(source, section, defaults, frameWidth)) {
                qualified = false;
                bodyProfileGap ??= "A note holds a table or picture that does not fit a narrower column or page where the note can stand.";
            }
            NativeNoteKey key = GetNativeFootnoteKey(id);
            if (!sources.Any(item => item.Key == key)) sources.Add((key, source));
        }
        if (sources.Count == 0) return true;
        if (!qualified) {
            notes.ReportPlacementFallback(bodyProfileGap);
            ReportPlainTextNotes();
            return false;
        }
        var pendingSources = sources.Where(item => !notes.TryGetPageFootnote(item.Key, out _) &&
            notes.TryGetValue(item.Key, out _)).ToList();
        if (pendingSources.Count == 0) return true;
        var stories = ResolveNativePageFootnoteStories(section._document);
        OfficeXmlNode separator = stories.Separator;
        OfficeXmlNode continuation = stories.ContinuationSeparator;
        OfficeXmlNode notice = stories.ContinuationNotice;
        const int maximumComposedNoteParagraphs = 100000;
        int composedParagraphs = 0;
        foreach (OfficeXmlNode story in pendingSources.Select(item => item.Source)
            .Concat(new[] { separator, continuation, notice }.Where(story => story.Exists))) {
            foreach (OfficeXmlNode _ in story.ModelDescendants("p")) {
                options?.CancellationToken.ThrowIfCancellationRequested();
                if (++composedParagraphs > maximumComposedNoteParagraphs)
                    throw new InvalidDataException($"Footnote composition exceeds {maximumComposedNoteParagraphs} paragraphs.");
            }
        }
        if (!CanProjectNativePageNote(separator, section, defaults, fonts, options) ||
            !CanProjectNativePageNote(continuation, section, defaults, fonts, options) ||
            notice.Exists && !CanProjectNativePageNote(notice, section, defaults, fonts, options)) {
            notes.ReportPlacementFallback();
            ReportPlainTextNotes();
            ReportNativeFootnoteFallbackContent(separator, options);
            ReportNativeFootnoteFallbackContent(continuation, options);
            if (notice.Exists) ReportNativeFootnoteFallbackContent(notice, options);
            return false;
        }
        var noteOptions = new PdfCore.PdfFootnoteOptions {
            SharesPageAfterBreak = true,
            SharesPageAfterAnyBreak = !UsesModernNativeWordLayout(section._document),
            StaysInTextColumn = !UsesModernNativeWordLayout(section._document),
            NoteColumnCount = GetNativeNoteColumnCount(section),
            Placement = section.FootnoteSettings.Position == WordFootnotePosition.BeneathText
                ? PdfCore.PdfFootnotePlacement.BeneathText : PdfCore.PdfFootnotePlacement.BottomOfPage,
            ReserveContinuationNoticeSpaceOnFinalPage = notice.Exists && !UsesModernNativeWordLayout(section._document),
            Separator = content => RenderNativeNoteStory(content, separator, section,
                notes, options, defaults with { IsNoteSeparator = true }, fonts, label: null),
            ContinuationSeparator = content => RenderNativeNoteStory(content, continuation,
                section, notes, options, defaults with { IsNoteSeparator = true }, fonts, label: null)
        };
        if (notice.Exists) noteOptions.ContinuationNotice = content => RenderNativeNoteStory(content,
            notice, section, notes, options, defaults, fonts, label: null);
        foreach (var item in pendingSources) {
            if (!notes.TryGetValue(item.Key, out int token)) continue;
            string label = notes.GetLabel(token);
            IReadOnlyList<WordParagraph> paragraphs = item.Source.ModelDescendants("p")
                .Select(paragraph => section._document.ParagraphView(paragraph)).ToList();
            PdfCore.PdfFootnoteDefinition definition = flow.DefineFootnote(content => {
                content.Bookmark(GetNativePageNoteDestination(item.Key));
                RenderNativeNoteStory(content, item.Source, section, notes, options, defaults with { NoteBodyNumber = notes.GetPageNumber(token) }, fonts, label);
            }, noteOptions);
            if (noteOptions.SharedDecorationOwner == null) noteOptions.ReuseDecorations(definition);
            notes.SetPageFootnote(new NativePageFootnoteSource(item.Key, section, paragraphs, definition));
        }
        return true;

        // The section flow draws a supported note whole and only the others as plain text.
        void ReportPlainTextNotes() {
            foreach (var item in sources)
                if (!CanProjectNativePageNote(item.Source, section, defaults, fonts, options, recordDiagnostics: false))
                    ReportNativeFootnoteFallbackContent(item.Source, options);
        }
    }

    private static IEnumerable<WordParagraph> EnumerateNativeNoteParagraphs(IReadOnlyList<WordElement> elements,
        int structuredDepth = 0, int tableDepth = 0) {
        // Each run of a paragraph is its own paragraph view; the references are read from the
        // whole paragraph, so only its first view is returned.
        OfficeXmlNode previous = default;
        foreach (WordElement element in elements) {
            if (element is WordParagraph paragraph) {
                OfficeXmlNode node = paragraph.Node();
                if (!node.IsNone && node.Equals(previous)) continue;
                previous = node;
                yield return paragraph;
            } else if (element is WordTable table) {
                EnsureNativeTableDepth(tableDepth);
                foreach (WordTableRow row in table.Rows)
                    foreach (WordTableCell cell in row.Cells)
                        foreach (WordParagraph nested in EnumerateNativeNoteParagraphs(cell.Elements, structuredDepth, tableDepth + 1))
                            yield return nested;
            } else if (element is WordStructuredDocumentTag structured) {
                EnsureNativeStructuredDocumentTagDepth(structuredDepth);
                if (TryGetNativeReplacingPropertyValue(structured.Document, structured.SdtBlockNode(), out _)) continue;
                foreach (WordParagraph nested in EnumerateNativeNoteParagraphs(
                    GetNativeStructuredBlockElements(structured.Document, structured.SdtBlockNode()), structuredDepth + 1, tableDepth))
                    yield return nested;
            } else if (element is WordCoverPage cover) {
                EnsureNativeStructuredDocumentTagDepth(structuredDepth);
                foreach (WordParagraph nested in EnumerateNativeNoteParagraphs(
                    GetNativeStructuredBlockElements(cover.Document, cover.SdtBlockNode()), structuredDepth + 1, tableDepth))
                    yield return nested;
            }
        }
    }

    private static bool CanProjectNativePageNoteReference(WordDocument document, OfficeXmlNode reference) {
        if (reference.Parent.AncestorOrSelf(WordXml.W, "txbxContent").Exists) return false;
        // A table in a cell can float within that cell only.
        if (reference.Ancestors().Any(table => table.IsW("tbl") && table.WChild("tblPr").WChild("tblpPr").Exists &&
            table.Parent.AncestorOrSelf(WordXml.W, "tc").Exists)) return false;
        OfficeXmlNode paragraph = reference.Parent.AncestorOrSelf(WordXml.W, "p");
        if (paragraph.WChild("pPr").WChild("framePr").IsNone) return true;
        WordParagraph framed = document.ParagraphView(paragraph);
        return CanRenderNativeParagraphFrame(framed) && ResolveNativeParagraphFrame(framed).WAttr("wrap") != "notBeside";
    }


    private static bool CanProjectNativePageNoteControl(OfficeXmlNode control) =>
        IsNativeSimpleTextContentControl(control) &&
        (control.WChild("sdtPr").IsNone || !IsNativePropertyBoundStructuredBlock(control.WChild("sdtPr")));

    private static bool CanProjectNativePageNote(OfficeXmlNode note, WordSection section,
        NativeDocumentDefaults defaults, NativeFontMap fonts, WordPdfExportOptions? options = null, bool recordDiagnostics = true) {
        // Ordinary paragraph and qualified inline-table flow share their existing
        // owners. Floating objects, recursive notes and active fields retain the
        // explicitly reported section-flow fallback.
        defaults = CreateNativeNoteStoryDefaults(defaults, section, label: null);
        if (note.Elements().Any(child => !child.IsW("p") && !child.IsW("tbl")) ||
            !WordConverterNodes.IsOrdinaryNote(note) && note.WElements("tbl").Any() ||
            note.WElements("tbl").Any(table => !CanProjectNativeNoteTable(table, section, options, defaults, fonts))) return false;
        // A field shows its stored result, so it has to end inside the note.
        int fieldDepth = 0;
        foreach (OfficeXmlNode element in note.DescendantElements()) {
            if (element.NamespaceId == WordXml.W) {
                switch (element.LocalName) {
                    case "fldChar":
                        string? type = element.WAttr("fldCharType");
                        if (type == "begin") fieldDepth++;
                        else if (type == "end" && --fieldDepth < 0) return false;
                        break;
                    case "footnoteReference": case "endnoteReference": case "txbxContent": case "pict":
                    case "object": case "altChunk": case "framePr":
                        return false;
                    case "pageBreakBefore" when element.OnOff() == true:
                        return false;
                    case "br" when element.WAttr("type") is { } breakType && breakType != "textWrapping":
                        return false;
                    case "sdt" when element.IsRunContentControl() && !CanProjectNativePageNoteControl(element):
                        return false;
                    case "drawing":
                        OfficeXmlNode data = GetNativeInlinePictureFrame(element).Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData");
                        if (data.Attr("uri") != "http://schemas.openxmlformats.org/drawingml/2006/picture" ||
                            data.Elements(WordXml.Pic, "pic").Count() != 1) return false;
                        break;
                }
            } else if (element.Is(WordXml.Wp, "anchor") && !IsNativeInlineAnchor(element)) return false;
        }
        if (fieldDepth != 0) return false;
        foreach (OfficeXmlNode source in note.ModelDescendants("p")) {
            // Match the style actually sent to the PDF owner, including the
            // paragraph's inherited style and explicit false overrides.
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(section._document.ParagraphView(source), defaults, fonts);
            if (style.AnchoredCanvas != null) return false;
        }
        // Definitions can be painted after the operation report is captured.
        // Record admitted note decoration now, after all profile checks pass.
        if (recordDiagnostics)
            foreach (OfficeXmlNode source in note.ModelDescendants("p"))
                RecordNativeParagraphBarTabDiagnostics(section._document.ParagraphView(source), options, "note paragraph");
        if (recordDiagnostics) RecordNativeDeferredEquations(section._document, note.ModelDescendants("p"), section, options, defaults, fonts);
        return true;
    }

    private static void ReportNativeFootnoteFallbackContent(OfficeXmlNode source, WordPdfExportOptions? options) {
        if (options != null && source.DescendantElements().Any(element => element.IsW("drawing") || element.IsW("pict") ||
            element.IsW("object") || element.IsW("altChunk") || IsNativeNoteReference(element) || element.Is(WordXml.M, "oMath")))
            AddNativeExportWarning(options, "native-footnote-content-omitted", "footnote",
                "Non-text footnote content is omitted by the unsupported-profile plain-text fallback.");
    }

    private static void RenderNativeNoteStory(PdfCore.PdfContentBuilder content, OfficeXmlNode source,
        WordSection section, NativeNoteNumbering notes, WordPdfExportOptions? options,
        NativeDocumentDefaults defaults, NativeFontMap fonts, string? label) {
        INativePdfFlow flow = new NativeSpacingCollapseFlow(new NativePdfColumnFlow(content,
            GetNativePageSize(section, options)), defaults);
        RenderNativeNoteParagraphs(flow, source, section, notes, options, defaults, fonts, label);
    }

    private static NativeDocumentDefaults CreateNativeNoteStoryDefaults(NativeDocumentDefaults defaults,
        WordSection section, string? label) => defaults with {
            NoteContentSection = section, NoteBodyLabel = label,
            RunningContentContext = null, RunningContentSection = null
        };
}
