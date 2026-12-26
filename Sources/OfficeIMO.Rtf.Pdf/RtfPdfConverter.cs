using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

internal static partial class RtfPdfConverter {
    // Takes the validated snapshot from RtfPdfExportOptions.CreateEffective; its PdfOptions stay as the caller set them,
    // while page setup and fonts are applied to a working copy.
    internal static PdfCore.PdfDocument Convert(RtfDocument document, RtfPdfExportOptions normalized) {
        ArgumentNullException.ThrowIfNull(document);
        document.BindColors();

        RtfTableTraversalGuard.ValidateDocument(document);
        foreach (RtfConversionDiagnostic diagnostic in document.GetStyleConversionDiagnostics().NativeDiagnostics) {
            AddConversionWarning(normalized, diagnostic.Code, diagnostic.SourcePath ?? "Styles", diagnostic.Message, diagnostic.Action);
        }
        PdfCore.PdfCreateOptions pdfOptions = normalized.PdfOptions.Clone();
        // RTF leaves pair kerning disabled unless a run supplies a positive threshold.
        pdfOptions.TextKerning = false;
        if (!pdfOptions.HasExplicitTextWhitespaceConfiguration) {
            pdfOptions.TextWhitespaceMode = PdfCore.PdfTextWhitespaceMode.Preserve;
        }
        pdfOptions.UseContentStreamCompressionByDefault();
        pdfOptions.ReportDiagnosticsTo(normalized.Report, "OfficeIMO.Rtf.Pdf");
        IReadOnlyDictionary<int, PdfFontBinding> fontSlots = ConfigureDocumentFonts(
            document,
            pdfOptions,
            normalized);
        if (pdfOptions.ResourcePolicy.AllowSystemFontEmbedding) {
            pdfOptions.ApplyDefaultFontEmbedding(standardMetrics: true);
        } else {
            pdfOptions.EmbedDefaultFonts = false;
        }
        ApplyPageSetup(document, document.PageSetup, pdfOptions);
        PdfCore.PdfCreateOptions documentDefaults = pdfOptions.Clone();
        RtfPageSetup firstPageSetup = document.PageSetup;
        if (document.Sections.Count > 0) {
            firstPageSetup = document.GetPageSetup(document.Sections[0]);
            ApplyPageSetup(document, firstPageSetup, pdfOptions);
        }

        ApplyHeaderFooters(document, firstPageSetup, pdfOptions, normalized,
            document.Sections.Count == 0 ? document.HeaderFooters : normalized.GetEffectiveHeaderFooters(document, document.Sections[0]));

        PdfCore.PdfDocument pdf = PdfCore.PdfDocument.CreateForImportedLayout(pdfOptions);
        ApplyMetadata(document, pdf, normalized);
        PdfRenderState state = new PdfRenderState(document, fontSlots, pdf.Options);
        ApplyHeaderFooterContent(document, firstPageSetup, pdf, pdf.Options, normalized, state,
            document.Sections.Count == 0 ? document.HeaderFooters : normalized.GetEffectiveHeaderFooters(document, document.Sections[0]),
            build => pdf.Header(build), build => pdf.Footer(build));

        RenderDocumentBlocks(document, pdf, normalized, state, documentDefaults);

        RenderNotes(document, pdf, normalized, state);
        return pdf;
    }

    private static void RenderDocumentBlocks(RtfDocument document, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state, PdfCore.PdfCreateOptions pdfOptions) {
        if (document.Sections.Count == 0) {
            RenderBlocks(document, document.Blocks, pdf, options, state);
            return;
        }

        PdfCore.PdfCreateOptions currentPageOptions = pdf.Options.Clone();
        RtfSection currentPageSection = document.Sections[0];
        options.CancellationToken.ThrowIfCancellationRequested();
        bool canContinueRunningStories = SupportsContinuousRunningStoryDocument(document);
        for (int index = 0; index < document.Sections.Count; index++) {
            RtfSection section = document.Sections[index];
            if (index == 0) {
                RenderSectionBlocks(document, section, pdf, options, state, currentPageOptions, index);
                continue;
            }

            if (!StartsNewPdfPage(section.BreakKind)) {
                RenderContinuousSectionBlocks(document, section, index, pdf, options, state, pdfOptions,
                    canContinueRunningStories, ref currentPageSection, ref currentPageOptions);
                continue;
            }

            if (section.BreakKind == RtfSectionBreakKind.Column &&
                ((section.ColumnCount ?? section.Columns.Count) > 1 ||
                 (document.Sections[index - 1].ColumnCount ?? document.Sections[index - 1].Columns.Count) > 1)) {
                AddConversionWarning(options, "ColumnSectionBreakFlattened", "Section/Break",
                    "An RTF column-starting section starts a new PDF page because continuation within the preceding column flow is not supported.",
                    RtfConversionAction.Flattened);
            }

            pdf.Page(page => {
                ApplyPageSetup(document, section, page, pdfOptions);
                ApplySectionHeaderFooters(document, section, page, pdf, options, state);
                currentPageOptions = page.Options.Clone();
                currentPageSection = section;
                PdfCore.PdfCreateOptions previousFontOptions = state.FontOptions;
                state.FontOptions = page.Options;
                try {
                    RenderSectionBlocks(document, section, pdf, options, state, page.Options, index);
                    while (index + 1 < document.Sections.Count && !StartsNewPdfPage(document.Sections[index + 1].BreakKind)) {
                        index++;
                        RenderContinuousSectionBlocks(document, document.Sections[index], index, pdf, options, state, pdfOptions,
                            canContinueRunningStories, ref currentPageSection, ref currentPageOptions);
                    }
                } finally {
                    state.FontOptions = previousFontOptions;
                }
            });
        }
    }

    private static void RenderBlocks(RtfDocument document, IEnumerable<IRtfBlock> blocks, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state,
        IRtfBlock? above = null, IRtfBlock? below = null) {
        IReadOnlyList<IRtfBlock> list = blocks as IReadOnlyList<IRtfBlock> ?? blocks.ToArray();
        IRtfBlock? previous = above;
        for (int index = 0; index < list.Count; index++) {
            int framed = RenderFrame(document, list, index, pdf, state.FontOptions, options, state, runningStory: false, out bool inFlow);
            if (framed > 0) {
                index += framed - 1;
                if (inFlow) previous = null;
                continue;
            }
            RenderBlock(document, list[index], pdf, options, state, previous, GetNextInFlow(document, list, index, state, runningStory: false, below));
            // Text above a floating frame and below it are neighbours: the frame takes no room between them.
            previous = list[index];
        }
    }

    private static bool StartsNewPdfPage(RtfSectionBreakKind breakKind) {
        switch (breakKind) {
            case RtfSectionBreakKind.Continuous:
                return false;
            default:
                return true;
        }
    }

    private static void RenderBlock(RtfDocument document, IRtfBlock block, PdfCore.PdfDocument pdf, RtfPdfExportOptions options, PdfRenderState state,
        IRtfBlock? previous = null, IRtfBlock? next = null) {
        options.CancellationToken.ThrowIfCancellationRequested();
        switch (block) {
            case RtfParagraph paragraph:
                state.PreviousBodyParagraph = paragraph;
                RenderParagraph(document, paragraph, pdf, options, state, previous, next);
                break;
            case RtfTable table when options.Includes(RtfPdfContent.Tables):
                RenderTable(document, table, pdf, options, state);
                break;
            case RtfTable:
                AddConversionWarning(
                    options,
                    "TableSkipped",
                    "Table",
                    "An RTF table was skipped because IncludeTables is false.");
                break;
            case RtfImage image:
                RenderImage(image, pdf, options);
                break;
            case RtfObject rtfObject:
                AddConversionWarning(options, "ObjectFlattened", "Object", "RTF object was flattened to its visible text result.", RtfConversionAction.Flattened);
                RenderPlainTextBlock(rtfObject.ToPlainText(), pdf);
                break;
            case RtfShape shape:
                AddConversionWarning(options, "ShapeFlattened", "Shape", "RTF shape was flattened to its visible text result.", RtfConversionAction.Flattened);
                RenderPlainTextBlock(shape.ToPlainText(), pdf);
                break;
        }
    }

    private static void AddConversionWarning(RtfPdfExportOptions options, string code, string source, string message, IReadOnlyDictionary<string, string>? details = null) {
        AddConversionWarning(options, code, source, message, RtfConversionAction.Omitted, details);
    }

    private static void AddConversionWarning(RtfPdfExportOptions options, string code, string source, string message, RtfConversionAction action, IReadOnlyDictionary<string, string>? details = null) {
        var warningDetails = new Dictionary<string, string>();
        if (details != null) {
            foreach (KeyValuePair<string, string> detail in details) {
                warningDetails[detail.Key] = detail.Value;
            }
        }
        warningDetails["RtfAction"] = action.ToString();
        options.Report.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Rtf.Pdf",
            code,
            source,
            message,
            details: warningDetails));
    }

    private static void RenderPlainTextBlock(string text, PdfCore.PdfDocument pdf) {
        if (!string.IsNullOrEmpty(text)) {
            pdf.Paragraph(paragraph => paragraph.AddText(text));
        }
    }
}
