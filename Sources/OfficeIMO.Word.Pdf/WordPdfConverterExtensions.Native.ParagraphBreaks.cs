using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static bool TryRenderNativeParagraphFlowBreaks(
        INativePdfFlow pdf, WordParagraph paragraph, (int Level, string Marker)? marker,
        System.Func<WordParagraph, (int Level, string Marker)?> getMarker,
        NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options,
        IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations,
        NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap,
        WordParagraph? nextParagraph) {
        // Each split clones the remaining suffix. Bound the number of visible boundaries
        // before the first clone so one authored paragraph cannot amplify that work.
        const int maximumFlowBreaks = 256;
        int flowBreaks = 0;
        // What headers and page references find at the breaks, in order.
        NativeStyleReferences? references = CurrentNativeStyleReferences;
        var anchors = new List<(string? Before, string? After)>();
        var markupRunSources = references == null ? null : new Dictionary<OfficeXmlNode, OfficeXmlNode>();
        foreach (WordParagraph run in GetNativeRuns(paragraph, markupRunSources: markupRunSources)) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            int runBreaks = 0;
            foreach (OfficeXmlNode boundary in run.ProjectedRunChildNodes()) {
                if (!IsNativeFlowBreak(boundary)) continue;
                if (++flowBreaks > maximumFlowBreaks)
                    throw new NotSupportedException("A paragraph has more visible page or column breaks than PDF conversion supports.");
                if (references == null) continue;
                OfficeXmlNode node = markupRunSources!.TryGetValue(run.RunNode(), out OfficeXmlNode marked) ? marked : run.RunNode();
                anchors.Add(references.GetBreakAnchors((GetNativeNodeSource(node).Node, runBreaks++)));
            }
        }
        if (flowBreaks == 0) return false;
        using var copies = new NativeCopiedNodes();
        if (!TrySplitNativeParagraphAtVisibleFlowBreak(paragraph, out string breakType, out WordParagraph? before, out WordParagraph? after)) return false;

        // Splitting can leave no renderable fragment. Diagnose the authored frame
        // once, then keep its synthetic fragments out of the diagnostic count.
        if (options != null) {
            RecordNativeParagraphFrameDiagnostics(paragraph, options, "body paragraph");
            RecordNativeParagraphBarTabDiagnostics(paragraph, options, "body paragraph",
                omitted: before == null && after == null);
        }
        if (HasNativePageBreakBefore(paragraph)) RenderNativePageBreakBefore(pdf, paragraph, nativeDefaults);
        OfficeXmlNode source = paragraph.Node();
        if (source.Exists && !GetNativeParagraphBookmarkNames(paragraph).Any() &&
            headingDestinations.TryGetValue(source, out string? generatedDestination)) pdf.Bookmark(generatedDestination);
        bool continues = false;
        bool drewPart = false;
        // Whether a line stands for the start of the paragraph.
        bool started = false;
        int passedBreaks = 0;
        WordParagraph part = paragraph;
        using var broken = new NativeBrokenParagraph(source);
        // The parts are copies the numbering does not know. The first one takes the list item's own indents.
        double? listIndent = WordDocumentTraversal.GetListInfo(paragraph) is { } list
            ? ResolveNativeListIndentation(paragraph, GetNativeParagraphStyleDefaults(paragraph), list).Left : null;
        var listParts = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
        if (listIndent.HasValue && before != null) listParts[before.Node()] = source;
        else if (listIndent.HasValue && after != null) listParts[after.Node()] = source;
        using IDisposable listScope = WordDocumentTraversal.UseListParagraphAliases(paragraph._document, listParts);
        while (true) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            (string? breakAnchor, string? partAnchor) = passedBreaks < anchors.Count ? anchors[passedBreaks++] : default;
            bool splitsMark = breakType == "page" && !UsesModernNativeWordLayout(paragraph._document) &&
                paragraph._document.CompatibilitySettings.SplitPageBreakAndParagraphMark;
            // Floating drawings between the last page break and the paragraph mark stay with the mark on the page of the break.
            if (after != null && breakType == "page" && !splitsMark && HoldsOnlyNativeFloatingDrawings(after)) {
                if (before == null) before = after;
                else foreach (OfficeXmlNode child in after.Node().Elements().Where(child => !child.IsW("pPr")).ToList()) before.Node().Append(child.Clone());
                after = null;
            }
            bool precedesPart = after != null && HasNativeRenderableOpenXmlContent(after.Node(), keepDeletedText: true, countBookmarks: false);
            if (before != null) {
                OfficeXmlNode beforeNode = before.Node();
                if (beforeNode.Exists) {
                    options?.DiagnosedFrameParagraphs.Add(beforeNode);
                    options?.DiagnosedBarTabElements.Add(beforeNode);
                }
                before.PageBreakBeforeOverride = false;
                before.KeepWithNextOverride = false;
                before.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                broken.Draw(before, followsPart: drewPart, precedesPart);
                copies.Add(source, beforeNode, holdsStart: !started, holdsEnd: breakType == "page" && !splitsMark && !precedesPart);
                started = true;
                RenderNativeParagraph(pdf, before, marker, getMarker, System.Array.Empty<int>(), footnoteNumbersById,
                    options, headingDestinations, nativeDefaults, nativeFontMap, null);
                marker = null;
            }
            // Bookmarks between a page break and the paragraph mark take no line on the next page; they only point there.
            IReadOnlyList<string> trailingBookmarks = Array.Empty<string>();
            if (breakType == "page" && after != null && !precedesPart) {
                trailingBookmarks = GetNativeParagraphBookmarkNames(after).ToList();
                after = null;
            }
            // A page break that ends its paragraph right before an empty paragraph holding a next-page section
            // break, or in a paragraph that holds one itself, adds no page of its own: Word lets the section
            // break start the next page.
            if (after == null && breakType == "page" && !splitsMark &&
                (IsNativeEmptyNextPageSectionParagraph(paragraph._document, source.NextSibling, options) ||
                 source.WChild("pPr").WChild("sectPr").Exists && NextNativeSectionStartsOnNewPage(paragraph._document, source, options))) {
                if (breakAnchor != null) pdf.LayoutAnchor(breakAnchor);
                // The bookmarks point to the page the next section starts.
                if (options != null) options.CarriedBookmarks.AddRange(trailingBookmarks);
                else foreach (string bookmark in trailingBookmarks) pdf.Bookmark(bookmark);
                return true;
            }
            // A page break that starts its paragraph stands on a line of its own. Without room for that line, Word
            // 2013 and later layouts move it and its break to the next page, which stays blank; older ones let the
            // break hang below the page. An aligned page positions the line with its text in every layout. The borders and
            // the fill of the paragraph start after the break.
            bool breakLine = breakType == "page" && before == null && !continues &&
                (UsesModernNativeWordLayout(paragraph._document) || IsNativeVerticallyAligned(paragraph));
            if (breakLine) {
                PdfCore.PdfParagraphStyle breakStyle = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
                breakStyle.KeepWithNext = false;
                if (after != null || splitsMark || ShouldSuppressNativeContextualSpacingAfter(paragraph, nextParagraph))
                    breakStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                RenderNativeEmptyParagraph(pdf, paragraph, breakStyle, nativeDefaults, nativeFontMap, drawsPanel: false);
                started = true;
            }
            // Between two breaks the borders and the fill of the paragraph go on around an empty line. Only its last part closes the box.
            if (breakType == "page" && before == null && continues && DrawsNativeEmptyParagraphPanel(part)) {
                PdfCore.PdfParagraphStyle partStyle = CreateNativeParagraphStyle(part, nativeDefaults, nativeFontMap);
                partStyle.KeepWithNext = false;
                partStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                broken.Draw(part, followsPart: true, precedesPart: after != null);
                RenderNativeEmptyParagraph(pdf, part, partStyle, nativeDefaults, nativeFontMap);
            }
            if (breakAnchor != null) pdf.LayoutAnchor(breakAnchor);
            PdfCore.PdfPageBreakMark pageMark = after == null && !splitsMark && (before != null || continues)
                ? MeasureNativePageBreakMark(paragraph, nextParagraph, nativeDefaults, nativeFontMap) : default;
            if (breakType == "column") pdf.ColumnBreak();
            // The mark stays on the page of the break, so nothing is left for another page at the end of the document.
            else if (after == null && !splitsMark && EndsNativeDocument(source)) pdf.ParagraphSpacingAfter(pageMark.Height);
            else pdf.PageBreak(preserveEmptyPage: true, pageMark);
            foreach (string bookmark in trailingBookmarks) pdf.Bookmark(bookmark);
            if (partAnchor != null) pdf.LayoutAnchor(partAnchor);
            // Word moves the paragraph mark after a column break into the next column,
            // where it takes an empty line; after a page break it stays on the previous page.
            if (after == null && (breakType == "column" || splitsMark)) {
                OfficeXmlNode mark = CreateNativeDetachedBodyElement(paragraph._document, "p");
                OfficeXmlNode markProperties = source.WChild("pPr");
                if (markProperties.Exists) {
                    OfficeXmlNode copiedProperties = mark.Append(markProperties.Clone());
                    OfficeXmlNode sectionProperties = copiedProperties.WChild("sectPr");
                    if (sectionProperties.Exists) sectionProperties.Remove();
                }
                after = WordConverterNodes.ParagraphView(paragraph._document, mark);
            }
            if (after == null) return true;
            OfficeXmlNode afterNode = after.Node();
            copies.Add(source, afterNode, holdsStart: !started);
            if (afterNode.Exists) {
                options?.DiagnosedFrameParagraphs.Add(afterNode);
                options?.DiagnosedBarTabElements.Add(afterNode);
            }
            after.PageBreakBeforeOverride = false;
            after.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;
            OfficeXmlNode properties = after.Node().GetOrPrependChild(WordXml.W, "pPr");
            // The continuation is the same paragraph, so it has no space before; an explicit
            // off also stops a style or document default from turning automatic spacing back on.
            OfficeXmlNode continuationSpacing = properties.WChild("spacing");
            if (continuationSpacing.Exists) continuationSpacing.SetAttribute(WordXml.W, "beforeAutospacing", "0");
            OfficeXmlNode indentation = properties.WChild("ind");
            if (indentation.IsNone) indentation = properties.InsertOrdered(properties.CreateElement(WordXml.W, "ind"), WPPrView.Order);
            // The number of a list item that starts with the break stands in its usual place on the next page.
            if (marker is not { Marker.Length: > 0 }) {
                indentation.SetAttribute(WordXml.W, "firstLine", "0");
                indentation.SetAttribute(WordXml.W, "firstLineChars", null);
                indentation.SetAttribute(WordXml.W, "hanging", null);
                indentation.SetAttribute(WordXml.W, "hangingChars", null);
            }
            if (listIndent.HasValue && after.IndentStart == null)
                after.IndentStart = global::OfficeIMO.OfficeLength.Points(listIndent.Value);
            drewPart |= before != null;
            part = after;
            if (!TrySplitNativeParagraphAtVisibleFlowBreak(after, out breakType, out before, out WordParagraph? remaining)) {
                broken.Draw(after, drewPart, precedesPart: false);
                RenderNativeParagraph(pdf, after, marker, getMarker, System.Array.Empty<int>(), footnoteNumbersById,
                    options, headingDestinations, nativeDefaults, nativeFontMap, nextParagraph);
                return true;
            }
            after = remaining;
            continues = true;
        }
    }

    /// <summary>Whether no paragraph or table of the body follows <paramref name="node"/>, also when content controls hold it.</summary>
    private static bool EndsNativeDocument(OfficeXmlNode node) {
        for (; !node.IsW("body"); node = node.Parent) {
            if (!(node.IsW("p") || node.IsW("sdtContent") || node.IsW("sdt") || node.IsW("customXml"))) return false;
            for (OfficeXmlNode next = node.NextSibling; !next.IsNone; next = next.NextSibling)
                if (next.IsW("p") || next.IsW("tbl") || next.IsW("sdt") || next.IsW("customXml") || next.IsW("altChunk")) return false;
        }
        return true;
    }

    private static bool IsNativeVerticallyAligned(WordParagraph paragraph) =>
        paragraph.GetBodySection() is { VerticalAlignment: not OfficeSectionVerticalAlignment.Top };

    // The mark of a paragraph that ends in a page break stays on the broken page. Only a vertically aligned page
    // shows it: the paragraph's space after is part of the text the page positions.
    private static PdfCore.PdfPageBreakMark MeasureNativePageBreakMark(WordParagraph paragraph, WordParagraph? nextParagraph,
        NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
        if (!IsNativeVerticallyAligned(paragraph)) return default;
        PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
        if (ShouldSuppressNativeContextualSpacingAfter(paragraph, nextParagraph)) style.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        return new PdfCore.PdfPageBreakMark(style.SpacingAfter?.ToPoints() ?? nativeDefaults.ParagraphSpacingAfter);
    }

    private static bool HoldsOnlyNativeFloatingDrawings(WordParagraph paragraph) {
        bool found = false;
        foreach (OfficeXmlNode child in paragraph.Node().Elements()) {
            if (child.IsW("pPr") || child.IsW("proofErr") || child.IsW("bookmarkStart") || child.IsW("bookmarkEnd")) continue;
            if (!child.IsW("r")) return false;
            foreach (OfficeXmlNode content in paragraph._document.RunView(paragraph.Node(), child).EffectiveRunContentNodes()) {
                if (content.IsW("rPr") || content.IsW("lastRenderedPageBreak")) continue;
                if (!content.IsW("drawing") || content.Child(WordXml.Wp, "anchor").IsNone) return false;
                found = true;
            }
        }
        return found;
    }

    /// <summary>
    /// Whether <paramref name="node"/> is an empty paragraph that only ends its section, and the section after it
    /// starts on a new page.
    /// </summary>
    private static bool IsNativeEmptyNextPageSectionParagraph(WordDocument document, OfficeXmlNode node, WordPdfExportOptions? options) {
        if (!node.IsW("p") || node.WChild("pPr").WChild("sectPr").IsNone) return false;
        foreach (OfficeXmlNode element in node.DescendantElements()) {
            if (element.IsW("t") || element.IsW("delText") || element.IsW("drawing") || element.IsW("pict") ||
                element.IsW("object") || element.IsW("sym") || element.IsW("br") || element.IsW("cr") ||
                element.IsW("fldChar") || element.IsW("fldSimple") || element.IsW("tab") && element.Parent.IsW("r") ||
                element.IsW("footnoteReference") || element.IsW("endnoteReference") || element.IsW("noBreakHyphen") || element.IsW("ptab") ||
                element.Is(WordXml.M, "oMath") || element.Is(WordXml.M, "oMathPara")) return false;
        }
        return NextNativeSectionStartsOnNewPage(document, node, options);
    }

    /// <summary>
    /// A section's own type says how it starts, so the following section's properties decide. A continuous section on
    /// paper of another size cannot share the page either.
    /// </summary>
    private static bool NextNativeSectionStartsOnNewPage(WordDocument document, OfficeXmlNode sectionParagraph, WordPdfExportOptions? options) {
        OfficeXmlNode ending = sectionParagraph.WChild("pPr").WChild("sectPr");
        for (OfficeXmlNode next = sectionParagraph.NextSibling; !next.IsNone; next = next.NextSibling) {
            OfficeXmlNode sectionProperties = next.IsW("sectPr") ? next : next.IsW("p") ? next.WChild("pPr").WChild("sectPr") : default;
            if (!sectionProperties.Exists) continue;
            string? type = sectionProperties.WChild("type").WAttr("val");
            if (type != "continuous") return type is null or "nextPage";
            // The export options can give both sections the same paper.
            return document.Sections.FirstOrDefault(section => section.Node() == ending) is { } previous &&
                document.Sections.FirstOrDefault(section => section.Node() == sectionProperties) is { } current &&
                !NativePageSizesEquivalent(GetNativePageSize(previous, options), GetNativePageSize(current, options));
        }
        return false;
    }

    /// <summary>Whether the element is a <c>w:br</c> that ends a page or a column.</summary>
    private static bool IsNativeFlowBreak(OfficeXmlNode element) {
        if (!element.IsW("br")) return false;
        string? type = element.WAttr("type");
        return type == "page" || type == "column";
    }

    /// <summary>
    /// A new, detached element of the main story, such as a <c>w:p</c> or <c>w:tbl</c>, made as the body's own child
    /// so it reads like any other element of that kind.
    /// </summary>
    private static OfficeXmlNode CreateNativeDetachedBodyElement(WordDocument document, string localName) {
        OfficeXmlNode body = document.BodyNode();
        if (body.IsNone) throw new InvalidOperationException("The document has no body to create content for.");
        return body.CreateElement(WordXml.W, localName);
    }

    private static bool TrySplitNativeParagraphAtVisibleFlowBreak(WordParagraph paragraph, out string breakType, out WordParagraph? before, out WordParagraph? after) {
        foreach (WordParagraph run in GetNativeRuns(paragraph)) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            OfficeXmlNode boundary = run.ProjectedRunChildNodes().FirstOrDefault(IsNativeFlowBreak);
            if (boundary.Exists) {
                breakType = boundary.WAttr("type")!;
                return TrySplitNativeParagraphAtVisibleBreak(paragraph, breakType, out before, out after);
            }
        }
        breakType = "page"; before = null; after = null;
        return false;
    }

    private static bool TrySplitNativeParagraphAtVisibleBreak(WordParagraph paragraph, string breakType, out WordParagraph? before, out WordParagraph? after) {
        before = null;
        after = null;
        if (!paragraph.Node().DescendantElements(WordXml.W, "br").Any(wordBreak => wordBreak.WAttr("type") == breakType)) return false;
        var visibleBreaks = new HashSet<OfficeXmlNode>();
        // Revision markup draws a copy of a deleted or inserted run; split at the break it was copied from.
        var markupRunSources = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
        foreach (WordParagraph run in GetNativeRuns(paragraph, markupRunSources: markupRunSources)) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            foreach (OfficeXmlNode wordBreak in run.ProjectedRunChildNodes()) {
                if (wordBreak.IsW("br") && wordBreak.WAttr("type") == breakType)
                    visibleBreaks.Add(GetNativeMarkupBreakSource(wordBreak, markupRunSources));
            }
        }
        if (visibleBreaks.Count == 0) { before = null; after = null; return false; }
        // Markup draws deleted text, so a fragment holding only deleted text still renders.
        return TrySplitNativeParagraphAtBreak(paragraph, breakType, visibleBreaks, out before, out after, keepDeletedText: markupRunSources.Count > 0);
    }
    private static OfficeXmlNode GetNativeMarkupBreakSource(OfficeXmlNode wordBreak, Dictionary<OfficeXmlNode, OfficeXmlNode> markupRunSources) {
        if (!markupRunSources.TryGetValue(wordBreak.Parent, out OfficeXmlNode sourceRun)) return wordBreak;
        // The copy keeps the run's breaks in order, so the break at the same position is the source.
        int index = wordBreak.Parent.WElements("br").TakeWhile(candidate => candidate != wordBreak).Count();
        return sourceRun.WElements("br").ElementAtOrDefault(index) is { Exists: true } source ? source : wordBreak;
    }

    private static bool TrySplitNativeParagraphAtBreak(WordParagraph paragraph, string breakType,
        HashSet<OfficeXmlNode>? visibleBreaks, out WordParagraph? before, out WordParagraph? after, bool keepDeletedText = false) {
        before = null;
        after = null;
        OfficeXmlNode source = paragraph.Node();
        if (source.IsNone) {
            return false;
        }

        OfficeXmlNode beforeParagraph = CreateNativeDetachedBodyElement(paragraph._document, "p");
        OfficeXmlNode afterParagraph = CreateNativeDetachedBodyElement(paragraph._document, "p");
        OfficeXmlNode sourceProperties = source.WChild("pPr");
        if (sourceProperties.Exists) {
            beforeParagraph.Append(sourceProperties.Clone());
            afterParagraph.Append(sourceProperties.Clone());
        }

        bool sawBreak = false;
        foreach (OfficeXmlNode child in source.Elements()) {
            if (child.IsW("pPr")) {
                continue;
            }

            if (!sawBreak &&
                TrySplitNativeOpenXmlAtBreak(child, breakType, visibleBreaks, keepDeletedText, out OfficeXmlNode beforeChild, out OfficeXmlNode afterChild)) {
                if (beforeChild.Exists) {
                    beforeParagraph.Append(beforeChild);
                }

                if (afterChild.Exists) {
                    afterParagraph.Append(afterChild);
                }

                sawBreak = true;
                continue;
            }

            if (sawBreak) {
                afterParagraph.Append(CloneNativeNode(child));
            } else {
                beforeParagraph.Append(CloneNativeNode(child));
            }
        }

        if (!sawBreak) {
            return false;
        }

        OfficeXmlNode boundary = source.DescendantElements(WordXml.W, "br").First(wordBreak =>
            wordBreak.WAttr("type") == breakType && (visibleBreaks == null || visibleBreaks.Contains(wordBreak)));
        WordConverterNodes.PreserveFragmentContext(source, beforeParagraph, afterParagraph, boundary);

        if (HasNativeRenderableOpenXmlContent(beforeParagraph, keepDeletedText)) {
            before = WordConverterNodes.ParagraphView(paragraph._document, beforeParagraph, beforeParagraph.Child(WordXml.W, "bookmarkStart"));
        }

        if (HasNativeRenderableOpenXmlContent(afterParagraph, keepDeletedText)) {
            after = WordConverterNodes.ParagraphView(paragraph._document, afterParagraph, afterParagraph.Child(WordXml.W, "bookmarkStart"));
        }

        return true;
    }

    private static bool TrySplitNativeOpenXmlAtBreak(
        OfficeXmlNode element,
        string breakType,
        HashSet<OfficeXmlNode>? visibleBreaks,
        bool keepDeletedText,
        out OfficeXmlNode before,
        out OfficeXmlNode after) {
        before = default;
        after = default;
        if (element.IsW("br") && element.WAttr("type") == breakType &&
            (visibleBreaks == null || visibleBreaks.Contains(element))) {
            return true;
        }

        if (!element.HasChildren()) {
            return false;
        }

        OfficeXmlNode beforeElement = element.CloneShallow();
        OfficeXmlNode afterElement = element.CloneShallow();
        bool sawBreak = false;
        bool containsBreak = false;
        foreach (OfficeXmlNode child in element.Elements()) {
            // Run/control properties apply to both fragments of their container.
            if (child.IsW("rPr") || child.IsW("sdtPr") || child.IsW("sdtEndPr")) {
                beforeElement.Append(child.Clone());
                afterElement.Append(child.Clone());
                continue;
            }
            if (!sawBreak &&
                TrySplitNativeOpenXmlAtBreak(child, breakType, visibleBreaks, keepDeletedText, out OfficeXmlNode beforeChild, out OfficeXmlNode afterChild)) {
                containsBreak = true;
                if (beforeChild.Exists) {
                    beforeElement.Append(beforeChild);
                }

                if (afterChild.Exists) {
                    afterElement.Append(afterChild);
                }

                sawBreak = true;
                continue;
            }

            if (sawBreak) {
                afterElement.Append(CloneNativeNode(child));
            } else {
                beforeElement.Append(CloneNativeNode(child));
            }
        }

        if (!containsBreak) {
            return false;
        }

        // A run that the break cuts starts and ends with the words it draws.
        if (element.IsW("r") && CurrentNativeCopiedNodes.Value is { } copies) {
            bool wordBefore = HasNativeWord(beforeElement), wordAfter = HasNativeWord(afterElement);
            copies.Add(element, beforeElement, holdsStart: wordBefore || !wordAfter, holdsEnd: !wordAfter);
            copies.Add(element, afterElement, holdsStart: wordAfter && !wordBefore, holdsEnd: wordAfter);
        }

        if (HasNativeRenderableOpenXmlContent(beforeElement, keepDeletedText)) {
            before = beforeElement;
        }

        if (HasNativeRenderableOpenXmlContent(afterElement, keepDeletedText)) {
            after = afterElement;
        }

        return true;
    }

    private static bool HasNativeWord(OfficeXmlNode run) =>
        run.Elements().Any(child => child.IsW("sym") || (child.IsW("t") || child.IsW("delText")) && !string.IsNullOrWhiteSpace(child.InnerText));

    private static bool HasNativeRenderableOpenXmlContent(OfficeXmlNode element, bool keepDeletedText, bool countBookmarks = true) {
        foreach (OfficeXmlNode node in element.DescendantElements()) {
            if (node.Is(WordXml.W, "t") || keepDeletedText && node.Is(WordXml.W, "delText")) {
                if (!string.IsNullOrEmpty(node.InnerText)) return true;
            } else if (node.Is(WordXml.W, "tab")) {
                // A tab character, not a tab stop of the paragraph properties.
                if (!node.Parent.IsW("tabs")) return true;
            } else if (countBookmarks && node.Is(WordXml.W, "bookmarkStart") || node.Is(WordXml.W, "drawing") ||
                       node.Is(WordXml.W, "footnoteReference") || node.Is(WordXml.W, "endnoteReference") ||
                       node.Is(WordXml.W, "br") || node.Is(WordXml.M, "oMath") || node.Is(WordXml.V, "shape") ||
                       node.Is(WordXml.W, "noBreakHyphen") || node.Is(WordXml.W, "sym") || node.Is(WordXml.W, "ptab")) {
                return true;
            }
        }

        return false;
    }

    // ---- SDK shims: the members below bridge to files still keyed by SDK elements, and go when those are ported. ----





}
