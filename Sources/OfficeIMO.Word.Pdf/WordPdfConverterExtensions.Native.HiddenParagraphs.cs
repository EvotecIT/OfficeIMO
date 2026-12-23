using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    // A hidden paragraph mark removes the boundary, while each source run retains
    // its own paragraph/style context. Copying runs into the first XML paragraph
    // would change inherited fonts, visibility and hyperlink formatting.
    private static bool TryRenderNativeJoinedParagraphs(
        INativePdfFlow pdf, IReadOnlyList<WordElement> elements, ref int index, ref int rejectedJoinUntil,
        Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options,
        NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
        if (index <= rejectedJoinUntil ||
            elements[index] is not WordParagraph candidate ||
            ShouldRenderNativeEmptyParagraphLineBox(candidate) ||
            index + 1 >= elements.Count || elements[index + 1] is not WordParagraph) return false;
        if (IsNativeParagraphWithoutVisibleContent(candidate)) {
            // Nothing of this paragraph shows, so its numbering, borders, shading and spacing do not either.
            if (nativeDefaults.RunningContentContext == null) RenderNativeParagraphBookmarks(pdf, candidate);
            return true;
        }
        if (!CanJoinNativeTextParagraph(candidate, getMarker, nativeDefaults, nativeFontMap)) {
            ReportUnsupportedJoin();
            return false;
        }
        if (!TryGetNativeParagraphJoinChain(elements, index, out var paragraphs, out int lastIndex)) return false;
        WordParagraph first = paragraphs[0];
        int unsupportedOffset = FirstUnsupportedNativeJoinIndex(paragraphs, getMarker, nativeDefaults, nativeFontMap);
        if (unsupportedOffset >= 0) {
            rejectedJoinUntil = index + unsupportedOffset - 1;
            ReportUnsupportedJoin();
            return false;
        }

        void ReportUnsupportedJoin() {
            if (options != null) AddNativeExportWarning(options, "native-hidden-paragraph-join-unsupported",
                nativeDefaults.RunningContentContext == null ? "body" : "header/footer",
                "Hidden paragraph marks beside lists, headings, decorated paragraphs, flow breaks or objects retain separate PDF paragraph boundaries.");
        }

        WordParagraph last = paragraphs[paragraphs.Count - 1];
        PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(first, nativeDefaults, nativeFontMap);
        PdfCore.PdfParagraphStyle finalStyle = CreateNativeParagraphStyle(last, nativeDefaults, nativeFontMap);
        if (ShouldSuppressNativeContextualSpacingBefore(first)) style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
        // Seed rich line measurement with the smallest visible source font, just
        // as an ordinary rich paragraph does. Hidden marks and preceding large
        // runs must not enlarge later wrapped or explicitly broken lines.
        List<WordParagraph> visibleParagraphs = paragraphs.Where(paragraph => GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext).Any(run =>
            IsNativeRenderableTextRun(run, paragraph))).ToList();
        if (visibleParagraphs.Count > 0) {
            style.FontSize = global::OfficeIMO.OfficeLength.Points(visibleParagraphs.Min(paragraph => ResolveNativeParagraphLayoutFontSize(paragraph,
                nativeDefaults, GetNativeParagraphStyleDefaults(paragraph))));
            double naturalLineHeight = visibleParagraphs.Max(paragraph => ResolveNativeParagraphSingleLineHeight(paragraph,
                nativeDefaults, GetNativeParagraphStyleDefaults(paragraph), nativeFontMap: nativeFontMap));
            style.LayoutLineSpacing = ResolveNativeParagraphLineSpacing(first, GetNativeParagraphStyleDefaults(first),
                nativeDefaults).ToPdfLineSpacing(naturalLineHeight);
        }
        style.SpacingAfter = ((ShouldSuppressNativeContextualSpacingAfter(last,
            GetNextNativeRenderableElement(elements, lastIndex) as WordParagraph) ? 0D : (finalStyle.SpacingAfter?.ToPoints())) is { } pdfLength2980 ? global::OfficeIMO.OfficeLength.Points(pdfLength2980) : (global::OfficeIMO.OfficeLength?)null);
        style.KeepWithNext = finalStyle.KeepWithNext;
        if (HasNativePageBreakBefore(first)) RenderNativePageBreakBefore(pdf, first, nativeDefaults);
        foreach (WordParagraph paragraph in paragraphs) {
            RecordNativeBodyParagraphDiagnostics(paragraph, options, "joined body paragraph",
                mapsCheckBoxes: false, mapsFormFields: false, mapsPictureControls: false, mapsRepeatingSections: false);
            if (nativeDefaults.RunningContentContext == null) RenderNativeParagraphBookmarks(pdf, paragraph);
        }
        bool hasNoteReferences = paragraphs.Any(paragraph => GetNativeParagraphFootnoteNumbers(paragraph,
            GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext), Array.Empty<int>(), footnoteNumbersById).Count > 0);
        if (!hasNoteReferences && !paragraphs.Any(paragraph => GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext).Any(run =>
                IsNativeRenderableTextRun(run, paragraph) ||
                (IsNativeTextWrappingBreak(run) && !IsNativeHiddenTextRun(run, paragraph))))) {
            RenderNativeEmptyParagraph(pdf, last, style, nativeDefaults, nativeFontMap);
            if ((style.SpacingAfter?.ToPoints()) == 0D && pdf is NativeSpacingCollapseFlow emptyCollapse)
                emptyCollapse.RetainSuppressedSpacingAfter((finalStyle.SpacingAfter?.ToPoints()));
            index = lastIndex;
            return true;
        }
        pdf.Paragraph(builder => {
            foreach (WordParagraph paragraph in paragraphs) {
                List<WordParagraph> runs = GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext);
                bool hasRuns = runs.Any(run => IsNativeRenderableTextRun(run, paragraph) ||
                    (IsNativeTextWrappingBreak(run) && !IsNativeHiddenTextRun(run, paragraph)));
                string content = paragraph.IsHyperlink && paragraph.Hyperlink != null ? paragraph.Hyperlink.Text : paragraph.Text;
                if (nativeDefaults.RunningContentContext != null) content = string.Concat(runs.Select(run => run.Text));
                string renderContent = hasRuns || ShouldRenderNativeDirectText(paragraph, runs, content) ? content : string.Empty;
                AddNativeParagraphContent(builder, paragraph, null, runs, hasRuns, renderContent,
                    GetNativeParagraphFootnoteNumbers(paragraph, runs, Array.Empty<int>(), footnoteNumbersById),
                    footnoteNumbersById, options, nativeDefaults, nativeFontMap);
            }
        }, ResolveNativeParagraphAlign(first), ResolveNativeParagraphDefaultColor(first), style);
        if ((style.SpacingAfter?.ToPoints()) == 0D && pdf is NativeSpacingCollapseFlow collapseFlow)
            collapseFlow.RetainSuppressedSpacingAfter((finalStyle.SpacingAfter?.ToPoints()));
        index = lastIndex;
        return true;
    }

    private static bool IsNativeParagraphWithoutVisibleContent(WordParagraph paragraph) {
        OfficeXmlNode source = paragraph.Node();
        return !IsSectionMarkOnly(source) && source.WChild("pPr").WChild("sectPr").IsNone &&
            !source.HasDescendant(WordXml.M, "oMath") &&
            // A field without a stored result still shows the value it computes.
            source.ModelDescendants("fldSimple").All(field => field.ModelDescendants("r").Any()) &&
            source.ModelDescendants("r").All(run => run.WChild("rPr") == run.Elements().LastOrDefault() || IsNativeHiddenRunContent(paragraph._document, run));
    }

    private static bool TryGetNativeParagraphJoinChain(IReadOnlyList<WordElement> elements, int index,
        out List<WordParagraph> paragraphs, out int lastIndex) {
        paragraphs = new List<WordParagraph>();
        lastIndex = index;
        if (elements[index] is not WordParagraph first || ShouldRenderNativeEmptyParagraphLineBox(first) ||
            index + 1 >= elements.Count || elements[index + 1] is not WordParagraph) return false;
        paragraphs.Add(first);
        while (!ShouldRenderNativeEmptyParagraphLineBox(paragraphs[paragraphs.Count - 1]) &&
               lastIndex + 1 < elements.Count && elements[lastIndex + 1] is WordParagraph next) {
            paragraphs.Add(next);
            lastIndex++;
        }
        return true;
    }

    private static bool CanJoinNativeParagraphChain(IReadOnlyList<WordParagraph> paragraphs,
        Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) =>
        FirstUnsupportedNativeJoinIndex(paragraphs, getMarker, nativeDefaults, nativeFontMap) < 0;

    private static int FirstUnsupportedNativeJoinIndex(IReadOnlyList<WordParagraph> paragraphs,
        Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
        for (int offset = 0; offset < paragraphs.Count; offset++) {
            if ((offset > 0 && HasNativePageBreakBefore(paragraphs[offset])) ||
                !CanJoinNativeTextParagraph(paragraphs[offset], getMarker, nativeDefaults, nativeFontMap)) return offset;
        }
        return -1;
    }

    private static bool CanJoinNativeTextParagraph(WordParagraph paragraph,
        Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
        OfficeXmlNode source = paragraph.Node();
        OfficeXmlNode properties = source.WChild("pPr");
        if (IsSectionMarkOnly(paragraph.Node()) || properties.WChild("sectPr").Exists ||
            getMarker(paragraph) != null || GetHeadingLevel(paragraph) > 0 || HasNativeParagraphBarTabs(paragraph) ||
            properties.WChild("pBdr").Exists ||
            properties.WChild("shd").Exists ||
            source.HasDescendant(WordXml.W, "drawing") || source.HasDescendant(WordXml.W, "pict") ||
            source.HasDescendant(WordXml.W, "object") ||
            paragraph._document.EquationOccurrences(source).Count > 0 ||
            GetNativeCheckBoxControls(paragraph).Count > 0 || GetNativeFormFieldControls(paragraph).Count > 0 ||
            GetNativeRepeatingSectionControls(paragraph).Count > 0) return false;
        PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
        if (CreateNativeParagraphPanelStyle(paragraph, style) != null ||
            CreateNativeTopBorderRuleStyle(paragraph, style) != null ||
            CreateNativeBottomBorderRuleStyle(paragraph, style) != null) return false;
        foreach (WordParagraph run in GetNativeRunningContentRuns(paragraph, nativeDefaults.RunningContentContext)) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            IEnumerable<OfficeXmlNode> children = run.VisibleRunSourceChildNodes() ?? (IEnumerable<OfficeXmlNode>)run.RunNode().Elements();
            if (children.Any(boundary => boundary.IsW("br") && boundary.WAttr("type") is "page" or "column")) return false;
        }
        return true;
    }
}
