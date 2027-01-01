using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static bool TryRenderNativeSectionColumns(
        PdfCore.PdfPageBuilder page,
        WordSection section,
        IReadOnlyList<WordElement> elements,
        Dictionary<WordParagraph, (int Level, string Marker)> listMarkers,
        Dictionary<WordParagraph, (int Level, int Index)> listIndices,
        NativeNoteNumbering footnoteNumbersById,
        WordPdfExportOptions? options,
        IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> tableOfContentsEntries,
        IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations,
        NativeDocumentDefaults nativeDefaults,
        NativeFontMap nativeFontMap,
        bool balanceColumns,
        bool preserveSpacingBefore = false,
        double? incomingSpacingAfter = null,
        Action<double?>? captureOutgoingSpacingAfter = null,
        IReadOnlyList<PdfFootnote>? endnotes = null,
        NativeSpacingCollapseFlow? sectionFlow = null) {
        int count = section.ColumnCount ?? 1;
        if (count <= 1) return false;
        double gap = section.ColumnsSpace is OfficeLength spacing && spacing >= OfficeLength.Zero
            ? spacing.ToPoints() : 36D;
        // Word 2013 layout ignores this legacy option without clearing its stored value.
        bool modernEndnotes = endnotes?.Count > 0 && UsesModernNativeWordLayout(section._document);
        balanceColumns |= modernEndnotes;
        bool suppressBalancing = !UsesModernNativeWordLayout(section._document) &&
            section._document.CompatibilitySettings.DoNotBalanceTextColumns;
        var columnOptions = new PdfCore.PdfMultiColumnOptions {
            ColumnCount = count, Gap = global::OfficeIMO.OfficeLength.Points(gap),
            BalanceLastPage = balanceColumns && !suppressBalancing,
            BalanceKeptParagraphLines = !UsesModernNativeWordLayout(section._document),
            HonorKeepWithNextWhenBalancing = UsesModernNativeWordLayout(section._document),
            BalanceTableRowLines = UsesModernNativeWordLayout(section._document),
            FinalColumnSpacingAfter = global::OfficeIMO.OfficeLength.Points(GetNativeColumnSectionMarkHeight(section, elements, balanceColumns, nativeDefaults, nativeFontMap)),
            SeparatorColor = section.HasColumnSeparator ? global::OfficeIMO.OfficeColor.Black : null,
            SeparatorWidth = global::OfficeIMO.OfficeLength.Points(section.HasColumnSeparator ? 0.5D : 0D)
        };
        IReadOnlyList<WordSectionColumn> definitions = section.ColumnDefinitions;
        if (definitions.Count > 0) {
            columnOptions.ColumnDefinitions = definitions.Select(column => new PdfCore.PdfFlowColumn(
                PdfCore.PdfColumnWidth.Fixed(column.Width),
                global::OfficeIMO.OfficeLength.Points(column.SpaceAfter?.ToPoints() ?? 0D))).ToArray();
        }
        global::OfficeIMO.OfficePageSize pageSize = GetNativePageSize(section, options);
        global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options);
        double sectionContentWidth = Math.Max(1D, pageSize.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints());
        double totalGap = definitions.Count > 0
            ? definitions.Take(count - 1).Sum(column => column.SpaceAfter?.ToPoints() ?? 0D)
            : gap * (count - 1);
        double firstColumnWidth = definitions.Count > 0
            ? definitions[0].Width.ToPoints()
            : (sectionContentWidth - totalGap) / count;
        // Word takes a table's percentage of the narrowest column, whichever column the table stands in.
        double narrowestColumnWidth = definitions.Count > 0 ? definitions.Min(column => column.Width.ToPoints()) : firstColumnWidth;
        page.Content(content => content.Columns(column => {
            var collapseFlow = new NativeSpacingCollapseFlow(new NativePdfColumnFlow(page, column, pageSize), nativeDefaults);
            if (preserveSpacingBefore) collapseFlow.PreserveNextSpacingBefore(incomingSpacingAfter);
            INativePdfFlow flow = collapseFlow;
            int rejectedJoinUntil = -1;
            for (int index = 0; index < elements.Count; index++) {
                WordElement element = elements[index];
                if (element is WordFootnote) continue;
                if (TryRenderNativeJoinedParagraphs(flow, elements, ref index, ref rejectedJoinUntil,
                    paragraph => listMarkers.TryGetValue(paragraph, out var joinMarker) ? joinMarker : null,
                    footnoteNumbersById, options, nativeDefaults, nativeFontMap)) continue;
                if (TryRenderNativeList(flow, elements, ref index, listMarkers, listIndices, footnoteNumbersById, nativeDefaults, nativeFontMap, headingDestinations)) continue;
                RenderNativeElement(flow, element, section,
                    paragraph => listMarkers.TryGetValue(paragraph, out var marker) ? marker : null,
                    GetNativeFootnoteNumbersForElement(elements, index, footnoteNumbersById), footnoteNumbersById,
                    options, tableOfContentsEntries, headingDestinations,
                    element is WordTable table && ResolveNativeTablePreferredWidthType(table.PropertiesNode().WChild("tblW")) == "pct" ? narrowestColumnWidth : firstColumnWidth,
                    nativeDefaults, nativeFontMap,
                    nextElement: GetNextNativeRenderableElement(elements, index));
            }
            RenderNativeImplicitTerminalBodyBarParagraph(flow, section, options, nativeDefaults, nativeFontMap);
            captureOutgoingSpacingAfter?.Invoke(GetNativeSectionOutgoingSpacingAfter(section, elements, collapseFlow, nativeDefaults, nativeFontMap));
            // Before Word 2013 layout, the endnotes go on where the text of the columns ends.
            if (endnotes != null && !modernEndnotes)
                RenderNativeFootnotes(flow, endnotes, section, footnoteNumbersById, options, nativeDefaults, nativeFontMap);
        }, columnOptions));
        if (!modernEndnotes || sectionFlow == null) return true;
        // Word 2013 layout levels the text, and then the endnotes below one line over the first column.
        var state = sectionFlow.CaptureState();
        RenderNativeFlowNoteSeparator(sectionFlow, endnotes: true, section, footnoteNumbersById, options,
            nativeDefaults with { NoteSeparatorWidth = firstColumnWidth }, nativeFontMap);
        sectionFlow.RestoreState(state);
        columnOptions.BalanceLastPage = true;
        columnOptions.FinalColumnSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        page.Content(content => content.Columns(column => RenderNativeFootnotes(
            new NativeSpacingCollapseFlow(new NativePdfColumnFlow(page, column, pageSize), nativeDefaults), endnotes!, section,
            footnoteNumbersById, options, nativeDefaults, nativeFontMap, separators: false), columnOptions));
        return true;
    }

    private static double GetNativeColumnSectionMarkHeight(WordSection section, IReadOnlyList<WordElement> elements,
        bool balanceColumns, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
        if (!balanceColumns || !UsesModernNativeWordLayout(section._document) || elements.Count < 2 ||
            elements[elements.Count - 1] is not WordParagraph paragraph ||
            elements[elements.Count - 2] is not WordTable || !IsSectionMarkOnly(paragraph.Node())) return 0D;
        // Modern Word lays out the table's trailing section mark after balancing its row fragments.
        return MeasureNativeEmptyParagraphHeight(paragraph,
            CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap), nativeDefaults, nativeFontMap);
    }

}
