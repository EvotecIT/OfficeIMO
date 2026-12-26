using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    private static void ReportContinuousSectionSettings(RtfDocument document, RtfSection section, RtfSection currentPageSection,
        PdfCore.PdfCreateOptions current, PdfCore.PdfCreateOptions defaults, RtfPdfExportOptions options) {
        PdfCore.PdfCreateOptions requested = defaults.Clone();
        RtfPageSetup setup = document.GetPageSetup(section);
        ApplyPageSetup(document, setup, requested);
        // Do not emit the document-wide skipped-story diagnostic a second time.
        if (options.Includes(RtfPdfContent.HeaderFooters)) {
            ApplyHeaderFooters(document, setup, requested, options, options.GetEffectiveHeaderFooters(document, section));
        }
        var differences = new List<string>();
        if (requested.PageSetup.Size.Width != current.PageSetup.Size.Width || requested.PageSetup.Size.Height != current.PageSetup.Size.Height) differences.Add("PaperSize");
        if (requested.PageSetup.Margins.Left != current.PageSetup.Margins.Left || requested.PageSetup.Margins.Right != current.PageSetup.Margins.Right ||
            requested.PageSetup.Margins.Top != current.PageSetup.Margins.Top || requested.PageSetup.Margins.Bottom != current.PageSetup.Margins.Bottom) differences.Add("Margins");
        if (requested.PageSetup.Header.Format != current.PageSetup.Header.Format || requested.PageSetup.FirstPageHeader.Format != current.PageSetup.FirstPageHeader.Format ||
            requested.PageSetup.EvenPageHeader.Format != current.PageSetup.EvenPageHeader.Format || requested.PageSetup.Header.Show != current.PageSetup.Header.Show ||
            RunningStoriesDiffer(document, currentPageSection, section, options, isFooter: false)) differences.Add("Headers");
        if (requested.PageSetup.Footer.Format != current.PageSetup.Footer.Format || requested.PageSetup.FirstPageFooter.Format != current.PageSetup.FirstPageFooter.Format ||
            requested.PageSetup.EvenPageFooter.Format != current.PageSetup.EvenPageFooter.Format || requested.PageSetup.Footer.Show != current.PageSetup.Footer.Show ||
            RunningStoriesDiffer(document, currentPageSection, section, options, isFooter: true)) differences.Add("Footers");
        if (requested.PageSetup.DifferentFirstPage != current.PageSetup.DifferentFirstPage ||
            requested.PageSetup.DifferentOddAndEvenPages != current.PageSetup.DifferentOddAndEvenPages) differences.Add("StorySelection");
        if (requested.PageNumberStyle != current.PageNumberStyle || section.PageSetup.PageNumberRestart == true ||
            (section.PageSetup.PageNumberStart.HasValue && section.PageSetup.PageNumberRestart != false)) differences.Add("PageNumbering");
        PdfCore.PdfPageBorder? requestedBorder = requested.PageBorder;
        PdfCore.PdfPageBorder? currentBorder = current.PageBorder;
        if (requestedBorder == null ? currentBorder != null : currentBorder == null ||
            !requestedBorder.Color.Equals(currentBorder.Color) || requestedBorder.Width.ToPoints() != currentBorder.Width.ToPoints() ||
            requestedBorder.Inset.ToPoints() != currentBorder.Inset.ToPoints() || requestedBorder.Opacity != currentBorder.Opacity ||
            requestedBorder.DashStyle != currentBorder.DashStyle) differences.Add("PageBorders");
        if (differences.Count == 0) return;
        AddConversionWarning(options, "ContinuousSectionPageSettingsFlattened", "Section/PageSetup",
            "Continuous RTF section page settings retain the current PDF page settings; column layout still applies.",
            RtfConversionAction.Flattened, new Dictionary<string, string> { ["Properties"] = string.Join(",", differences) });
    }

    private static void RenderSectionBlocks(RtfDocument document, RtfSection section, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state,
        PdfCore.PdfCreateOptions pageOptions, int sectionIndex) {
        // A section terminator owns an implicit paragraph even when an
        // authored model has no explicit body blocks. Active body paragraph
        // controls cross section boundaries; the first uses normal parsed
        // defaults. Detached formatting never changes the source collection.
        IEnumerable<IRtfBlock> blocks = section.Blocks.Count == 0
            ? new[] { state.CreateImplicitBodyParagraph(document) }
            : section.Blocks;
        int count = GetColumnCount(section);
        if (count <= 1) {
            RenderBlocks(document, blocks, pdf, options, state, GetBlockAcrossContinuousBreak(document, sectionIndex, -1, state),
                GetBlockAcrossContinuousBreak(document, sectionIndex, 1, state));
            return;
        }
        if (CreateColumns(document, section, count, pageOptions) is not { } columns) {
            AddConversionWarning(options, "SectionColumnsFlattened", "Section/Columns",
                "RTF section columns without usable widths or wider than the page were flattened to ordinary flow.", RtfConversionAction.Flattened);
            RenderBlocks(document, blocks, pdf, options, state);
            return;
        }
        pdf.Columns(_ => {
            state.InColumns = true;
            try {
                RenderBlocks(document, blocks, pdf, options, state);
            } finally {
                state.InColumns = false;
            }
        }, columns);
    }

    private static int GetColumnCount(RtfSection section) => section.ColumnCount ?? Math.Max(1, section.Columns.Count);

    /// <summary>The columns a section is laid out in, or null when it has one or its columns have no usable widths or exceed the page.</summary>
    private static PdfCore.PdfMultiColumnOptions? CreateColumns(RtfDocument document, RtfSection section, int count, PdfCore.PdfCreateOptions pageOptions) {
        if (count <= 1) return null;
        IReadOnlyList<PdfCore.PdfFlowColumn>? definitions = GetColumnDefinitions(section, count);
        // Columns wider than the page area cannot be laid out side by side.
        double pageWidth = pageOptions.PageSetup.Size.Width.ToPoints() - pageOptions.PageSetup.Margins.Left.ToPoints() - pageOptions.PageSetup.Margins.Right.ToPoints();
        double usedWidth = definitions == null ? RtfPdfMapping.TwipsToPoints(section.ColumnSpaceTwips ?? 720) * (count - 1)
            : section.Columns.Take(count).Select((column, index) => column.WidthTwips!.Value + (index + 1 < count ? column.SpaceAfterTwips ?? 0 : 0)).Sum(RtfPdfMapping.TwipsToPoints);
        bool fits = definitions == null ? usedWidth < pageWidth - 1D : usedWidth <= pageWidth + 0.001D;
        if (section.Columns.Count > 0 && definitions == null || !fits || count > 12 || section.ColumnSpaceTwips < 0) return null;
        var columns = new PdfCore.PdfMultiColumnOptions {
            ColumnCount = count,
            Gap = global::OfficeIMO.OfficeLength.Points(RtfPdfMapping.TwipsToPoints(section.ColumnSpaceTwips ?? 720)),
            RightToLeft = (section.Direction ?? document.Settings.Direction) == RtfTextDirection.RightToLeft,
            SeparatorColor = section.ColumnSeparator ? global::OfficeIMO.OfficeColor.FromNormalizedRgb(0, 0, 0) : null,
            SeparatorWidth = global::OfficeIMO.OfficeLength.Points(section.ColumnSeparator ? 0.5 : 0)
        };
        if (definitions != null) columns.ColumnDefinitions = definitions;
        return columns;
    }

    /// <summary>The neighbouring block in the section before or after, when both sections share one flow.</summary>
    private static IRtfBlock? GetBlockAcrossContinuousBreak(RtfDocument document, int sectionIndex, int step, PdfRenderState state) {
        int other = sectionIndex + step;
        if (other < 0 || other >= document.Sections.Count || StartsNewPdfPage(document.Sections[Math.Max(sectionIndex, other)].BreakKind)) return null;
        RtfSection section = document.Sections[other];
        if (GetColumnCount(section) > 1) return null;
        // An empty section shows the empty paragraph that ends it, formatted like the paragraph before it.
        if (section.Blocks.Count == 0) return step < 0 ? state.PreviousBodyParagraph
            : state.CreateImplicitBodyParagraph(document, document.Sections[sectionIndex].Blocks.OfType<RtfParagraph>().LastOrDefault());
        return section.Blocks[step > 0 ? 0 : section.Blocks.Count - 1];
    }

    private static IReadOnlyList<PdfCore.PdfFlowColumn>? GetColumnDefinitions(RtfSection section, int count) {
        if (section.Columns.Count < count || count > 12 ||
            section.Columns.Take(count).Any(static column => column.WidthTwips is not > 0 || column.SpaceAfterTwips < 0)) return null;
        return section.Columns.Take(count).Select((column, index) => new PdfCore.PdfFlowColumn(
            PdfCore.PdfColumnWidth.Fixed(column.Width!.Value),
            index + 1 < count ? column.SpaceAfter ?? OfficeLength.Zero : OfficeLength.Zero)).ToArray();
    }
}
