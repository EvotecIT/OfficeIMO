using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;
using OfficeIMO.Pdf;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {

    internal static PdfCore.PdfCreateOptions CreatePdfOptions(PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions options) {
        PdfCore.PdfCreateOptions pdfOptions = options.PdfOptions.Clone();
        pdfOptions.UseContentStreamCompressionByDefault();
        pdfOptions.ReportDiagnosticsTo(options.Report, "OfficeIMO.PowerPoint.Pdf");

        // Every layout scales by the slide's aspect ratio.
        if (presentation.SlideSize.Width.ToEmus() <= 0 || presentation.SlideSize.Height.ToEmus() <= 0) {
            throw new InvalidDataException("The presentation has no usable slide size.");
        }
        // Notes and handout pages lay out within the page, so an explicit PdfOptions page size applies to them; validation
        // has already refused a page size for slide pages and any margins.
        if (!options.PdfOptions.HasExplicitPageSize) {
            pdfOptions.PageSetup.Size = options.PageLayout switch {
                PowerPointPdfPageLayout.NotesPages => new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(612D), OfficeIMO.OfficeLength.Points(792D)),
                PowerPointPdfPageLayout.Handouts => new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(792D), OfficeIMO.OfficeLength.Points(612D)),
                _ => new global::OfficeIMO.OfficePageSize(presentation.SlideSize.Width, presentation.SlideSize.Height)
            };
        }
        pdfOptions.PageSetup.Margins(global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(0)));
        bool preserveConfiguredFontSlots = options.HasExplicitPdfFontConfiguration;
        if (!string.IsNullOrWhiteSpace(options.PdfOptions.FontFamily) &&
            TryApplyPdfFontFamily(options.PdfOptions.FontFamily, pdfOptions, options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding)) {
            preserveConfiguredFontSlots = true;
        }

        HashSet<PdfCore.PdfStandardFont> registeredFontSlots = RegisterPresentationFonts(pdfOptions, presentation, options, preserveConfiguredFontSlots);
        ApplyTextFallbacks(pdfOptions, options, preserveConfiguredFontSlots, registeredFontSlots, presentation);
        // Standard slots still without a font file take the theme fallback font, embedded, before slide text is measured.
        if (options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding) pdfOptions.ApplyDefaultFontEmbedding(standardMetrics: true);
        else pdfOptions.EmbedDefaultFonts = false;
        return pdfOptions;
    }

    private static void ApplyTextFallbacks(
        PdfCore.PdfCreateOptions pdfOptions,
        PowerPointPdfExportOptions options,
        bool preserveConfiguredFontSlots,
        IEnumerable<PdfCore.PdfStandardFont> reservedFontSlots,
        PptCore.PowerPointDocument presentation) {
        if (!options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding ||
            options.PdfOptions.TextFallbacks == PdfCore.PdfTextFallbackFeatures.None) {
            return;
        }

        PdfCore.PdfTextFallbackFeatures fallbackFeatures = options.PdfOptions.TextFallbacks;
        if (!PresentationRequiresConservativeTextFallbacks(presentation, options)) {
            fallbackFeatures = PdfCore.PdfTextDiagnostics.ResolveRequiredFallbackFeatures(
                fallbackFeatures,
                EnumeratePresentationFallbackText(presentation, options));
        }
        if (fallbackFeatures == PdfCore.PdfTextFallbackFeatures.None) {
            return;
        }

        if (preserveConfiguredFontSlots || pdfOptions.HasEmbeddedStandardFontFamily(pdfOptions.DefaultFont)) {
            fallbackFeatures &= ~PdfCore.PdfTextFallbackFeatures.DocumentFont;
        }

        pdfOptions.UseTextFallbacks(
            fallbackFeatures,
            reservedFontSlots,
            options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding,
            preserveConfiguredFontSlots,
            scriptText: EnumeratePresentationFallbackText(presentation, options));
    }

    private static bool PresentationRequiresConservativeTextFallbacks(
        PptCore.PowerPointDocument presentation,
        PowerPointPdfExportOptions options) {
        foreach (PptCore.PowerPointSlide slide in presentation.Slides) {
            if (!options.IncludesSlide(slide)) {
                continue;
            }

            if (ContainsPresentationConservativeFallbackShape(
                    slide.GetInheritedShapesForExport(), options, groupDepth: 0) ||
                ContainsPresentationConservativeFallbackShape(
                    slide.ShapesForExport, options, groupDepth: 0)) {
                return true;
            }
        }

        return false;
    }

    private static bool ContainsPresentationConservativeFallbackShape(
        IReadOnlyList<PptCore.PowerPointShape> shapes,
        PowerPointPdfExportOptions options,
        int groupDepth) {
        foreach (PptCore.PowerPointShape shape in shapes) {
            if (shape.Hidden && !options.Includes(PowerPointPdfContent.HiddenShapes)) {
                continue;
            }

            if ((options.Includes(PowerPointPdfContent.Charts) && shape is PptCore.PowerPointChart) ||
                (options.Includes(PowerPointPdfContent.SmartArt) && shape is PptCore.PowerPointSmartArt)) {
                return true;
            }

            if (shape is PptCore.PowerPointGroupShape groupShape &&
                groupShape.OwnerSlide != null &&
                options.AllowsGroupDepth(groupDepth) &&
                ContainsPresentationConservativeFallbackShape(
                    groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true),
                    options,
                    groupDepth + 1)) {
                return true;
            }
        }

        return false;
    }

    private static IEnumerable<string?> EnumeratePresentationFallbackText(
        PptCore.PowerPointDocument presentation,
        PowerPointPdfExportOptions options) {
        foreach (PptCore.PowerPointSlide slide in presentation.Slides) {
            if (!options.IncludesSlide(slide)) {
                continue;
            }

            foreach (PptCore.PowerPointShape shape in slide.GetInheritedShapesForExport()) {
                yield return shape.XmlElement.InnerText;
                foreach (OfficeXmlNode bullet in shape.XmlElement.ContentDescendants(DrawingNamespace, "buChar")) {
                    yield return bullet.Attribute("char");
                }
                foreach (string symbols in EnumerateSymbolText(shape.XmlElement)) {
                    yield return symbols;
                }
            }

            foreach (PptCore.PowerPointShape shape in slide.ShapesForExport) {
                yield return shape.XmlElement.InnerText;
                foreach (OfficeXmlNode bullet in shape.XmlElement.ContentDescendants(DrawingNamespace, "buChar")) {
                    yield return bullet.Attribute("char");
                }
                foreach (string symbols in EnumerateSymbolText(shape.XmlElement)) {
                    yield return symbols;
                }
            }

            if (options.Includes(PowerPointPdfContent.SpeakerNotes) && slide.Notes.TryGetText(out string notes)) {
                yield return notes;
            }
        }
    }

    // Without the Symbol or Wingdings font, the characters its codes stand for need a font.
    private static IEnumerable<string> EnumerateSymbolText(OfficeXmlNode shape) {
        foreach (OfficeXmlNode run in shape.ContentDescendants(DrawingNamespace, "r")) {
            OfficeXmlNode properties = run.Child(DrawingNamespace, "rPr");
            string? family = properties.Child(DrawingNamespace, "latin").Attribute("typeface") ??
                properties.Child(DrawingNamespace, "sym").Attribute("typeface");
            if (PdfCore.PdfCharacterFallback.TryMapSymbolCodes(family, run.Child(DrawingNamespace, "t").InnerText, out string? symbols)) {
                yield return symbols!;
            }
        }
    }

    private static bool TryApplyPdfFontFamily(string? familyName, PdfCore.PdfCreateOptions pdfOptions, bool embedSystemFont, bool requireEmbeddedFont = false) {
        return pdfOptions.TryUseOfficeFontFamily(familyName, embedSystemFont, requireEmbeddedFont);
    }

    private static HashSet<PdfCore.PdfStandardFont> RegisterPresentationFonts(PdfCore.PdfCreateOptions pdfOptions, PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions options, bool preserveConfiguredFontSlots) {
        var registeredFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        HashSet<PdfCore.PdfStandardFont> registeredFontSlots = pdfOptions.CreateRegisteredFontFamilySlots(preserveConfiguredFontSlots);
        double pageWidth = presentation.SlideSize.Width.ToPoints();
        double pageHeight = presentation.SlideSize.Height.ToPoints();
        IReadOnlyList<PptCore.PowerPointSlide> slides = presentation.Slides;
        for (int slideIndex = 0; slideIndex < slides.Count; slideIndex++) {
            PptCore.PowerPointSlide slide = slides[slideIndex];
            if (!options.IncludesSlide(slide)) {
                continue;
            }

            int slideNumber = slideIndex + 1;
            IReadOnlyList<PptCore.PowerPointShape> inheritedShapes = slide.GetInheritedShapesForExport();
            bool usesThemeFont =
                ContainsPresentationThemeFontUsage(inheritedShapes, options, groupDepth: 0) ||
                ContainsPresentationThemeFontUsage(slide.ShapesForExport, options, groupDepth: 0);

            RegisterPresentationShapesFonts(inheritedShapes, slideNumber, pageWidth, pageHeight, pdfOptions, registeredFamilies, registeredFontSlots, options, groupDepth: 0);
            RegisterPresentationShapesFonts(slide.ShapesForExport, slideNumber, pageWidth, pageHeight, pdfOptions, registeredFamilies, registeredFontSlots, options, groupDepth: 0);
            if (usesThemeFont) {
                RegisterPresentationFontCandidate(
                    PptCore.PowerPointTextDefaults.ResolveBodyLatinFont(slide),
                    pdfOptions,
                    registeredFamilies,
                    registeredFontSlots,
                    options,
                    slideNumber,
                    reportSubstitution: !preserveConfiguredFontSlots);
            }
        }

        return registeredFontSlots;
    }

    private static bool ContainsPresentationThemeFontUsage(
        IReadOnlyList<PptCore.PowerPointShape> shapes,
        PowerPointPdfExportOptions options,
        int groupDepth) {
        if (!string.IsNullOrWhiteSpace(options.PdfOptions.FontFamily)) {
            return false;
        }

        foreach (PptCore.PowerPointShape shape in shapes) {
            if (shape.Hidden && !options.Includes(PowerPointPdfContent.HiddenShapes)) {
                continue;
            }
            if (options.Includes(PowerPointPdfContent.TextBoxes) &&
                shape is PptCore.PowerPointTextBox textBox &&
                TextBoxUsesPresentationThemeFont(textBox)) {
                    return true;
            }
            if (options.Includes(PowerPointPdfContent.Tables) &&
                shape is PptCore.PowerPointTable table &&
                TableUsesPresentationThemeFont(table)) {
                    return true;
            }
            if (shape is PptCore.PowerPointGroupShape groupShape &&
                groupShape.OwnerSlide != null &&
                options.AllowsGroupDepth(groupDepth) &&
                ContainsPresentationThemeFontUsage(
                    groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true),
                    options,
                    groupDepth + 1)) {
                return true;
            }
        }

        return false;
    }

    private static bool TextBoxUsesPresentationThemeFont(PptCore.PowerPointTextBox textBox) {
        if (string.IsNullOrWhiteSpace(textBox.Text) ||
            !string.IsNullOrWhiteSpace(textBox.FontFamily)) {
            return false;
        }

        foreach (PptCore.PowerPointParagraph paragraph in textBox.Paragraphs) {
            if (!string.IsNullOrEmpty(paragraph.BulletCharacter) || paragraph.IsNumbered) {
                return true;
            }

            IReadOnlyList<PptCore.PowerPointTextRun> runs = paragraph.Runs;
            if (runs.Count == 0 && !string.IsNullOrWhiteSpace(paragraph.Text)) {
                return true;
            }

            foreach (PptCore.PowerPointTextRun run in runs) {
                if (!string.IsNullOrEmpty(run.Text) && string.IsNullOrWhiteSpace(run.FontFamily)) {
                    return true;
                }
            }

            foreach (OfficeXmlNode field in paragraph.Element.Children(DrawingNamespace, "fld")) {
                if (!string.IsNullOrWhiteSpace(field.ChildText(DrawingNamespace, "t") ?? field.InnerText)) {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool TableUsesPresentationThemeFont(PptCore.PowerPointTable table) {
        foreach ((_, _, PptCore.PowerPointTableCell cell) in table.EnumerateStoredCells()) {
            if (cell.IsMergedCell ||
                string.IsNullOrWhiteSpace(cell.Text) ||
                !string.IsNullOrWhiteSpace(cell.FontFamily)) {
                continue;
            }

            OfficeXmlNode textBody = cell.Element.Child(DrawingNamespace, "txBody");
            if (textBody.IsNone) {
                return true;
            }

            bool hasTextRun = false;
            foreach (OfficeXmlNode paragraph in textBody.Children(DrawingNamespace, "p")) {
                foreach (OfficeXmlNode run in paragraph.Children(DrawingNamespace, "r")) {
                    if (!string.IsNullOrWhiteSpace(run.InnerText)) {
                        hasTextRun = true;
                        if (string.IsNullOrWhiteSpace(ReadRunFontName(run.Child(DrawingNamespace, "rPr")))) {
                            return true;
                        }
                    }
                }

                foreach (OfficeXmlNode field in paragraph.Children(DrawingNamespace, "fld")) {
                    if (!string.IsNullOrWhiteSpace(field.ChildText(DrawingNamespace, "t") ?? field.InnerText)) {
                        return true;
                    }
                }
            }

            if (!hasTextRun) {
                return true;
            }
        }

        return false;
    }

    private static void RegisterPresentationShapesFonts(IReadOnlyList<PptCore.PowerPointShape> shapes, int slideNumber, double pageWidth, double pageHeight, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, PowerPointPdfExportOptions options, int groupDepth) {
        foreach (PptCore.PowerPointShape shape in shapes) {
            RegisterPresentationShapeFonts(shape, slideNumber, pageWidth, pageHeight, pdfOptions, registeredFamilies, registeredFontSlots, options, groupDepth);
        }
    }

    private static void RegisterPresentationShapeFonts(PptCore.PowerPointShape shape, int slideNumber, double pageWidth, double pageHeight, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, PowerPointPdfExportOptions options, int groupDepth) {
        if (shape.Hidden && !options.Includes(PowerPointPdfContent.HiddenShapes)) {
            return;
        }

        // Group children use local coordinates. Conservatively discover their fonts before
        // mapping and rotation; raw child bounds cannot establish page visibility.
        if (!TryGetShapeBox(shape, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds: false, out _, out _, out _, out _, applyPageCulling: groupDepth == 0)) {
            return;
        }

        if (shape is PptCore.PowerPointTextBox textBox) {
            if (options.Includes(PowerPointPdfContent.TextBoxes)) {
                RegisterPresentationTextBoxFonts(textBox, slideNumber, pdfOptions, registeredFamilies, registeredFontSlots, options);
            }
            return;
        }

        if (shape is PptCore.PowerPointTable table) {
            if (options.Includes(PowerPointPdfContent.Tables)) {
                RegisterPresentationTableFonts(table, slideNumber, pdfOptions, registeredFamilies, registeredFontSlots, options);
            }
            return;
        }

        if (options.Includes(PowerPointPdfContent.SmartArt) && shape is PptCore.PowerPointSmartArt smartArt &&
            smartArt.TryCreateCachedDrawing(out PptCore.PowerPointGroupShape cached, out _)) {
            // Cached SmartArt is rendered as ordinary text shapes. Discover the same
            // families before the PDF measurer is created, including theme defaults.
            RegisterPresentationShapesFonts(cached.OwnerSlide!.GetGroupChildren(cached, shown: true), slideNumber,
                pageWidth, pageHeight, pdfOptions, registeredFamilies, registeredFontSlots, options, groupDepth + 1);
            RegisterPresentationFontCandidate(PptCore.PowerPointTextDefaults.ResolveBodyLatinFont(cached.OwnerSlide),
                pdfOptions, registeredFamilies, registeredFontSlots, options, slideNumber);
            return;
        }

        if (shape is PptCore.PowerPointGroupShape groupShape && groupShape.OwnerSlide != null) {
            if (options.AllowsGroupDepth(groupDepth)) {
                RegisterPresentationShapesFonts(groupShape.OwnerSlide.GetGroupChildren(groupShape, shown: true), slideNumber, pageWidth, pageHeight, pdfOptions, registeredFamilies, registeredFontSlots, options, groupDepth + 1);
            }
        }
    }

    private static void RegisterPresentationTextBoxFonts(PptCore.PowerPointTextBox textBox, int slideNumber, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, PowerPointPdfExportOptions options) {
        foreach (PptCore.PowerPointParagraph paragraph in textBox.Paragraphs) {
            var paragraphStyle = PptCore.PowerPointEffectiveRunStyleResolver.ResolveParagraph(
                paragraph, PptCore.PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox),
                PptCore.PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox));
            RegisterPresentationFontCandidate(paragraphStyle.FontName, pdfOptions, registeredFamilies, registeredFontSlots, options, slideNumber);
            foreach (PptCore.PowerPointParagraphInline inline in paragraph.ShownInlineNodes) {
                if (inline.IsEquation) {
                    RegisterPresentationFontCandidate(PptCore.PowerPointEffectiveRunStyleResolver.ResolveEquation(paragraph,
                        PptCore.PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox),
                        PptCore.PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox)).FontName,
                        pdfOptions, registeredFamilies, registeredFontSlots, options, slideNumber);
                    continue;
                }
                if (inline.Run is not { } run || string.IsNullOrEmpty(inline.Text)) continue;
                // Measurement and painting resolve inherited and script-specific faces,
                // including fields. Register those same families before creating the PDF measurer.
                foreach (PptCore.PowerPointEffectiveTextSegment segment in PptCore.PowerPointEffectiveRunStyleResolver.ResolveSegments(
                    run, paragraph, PptCore.PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox),
                    PptCore.PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox))) {
                    RegisterPresentationFontCandidate(segment.Style.FontName ?? textBox.FontFamily
                        ?? PptCore.PowerPointTextDefaults.ResolveBodyLatinFont(textBox.OwnerSlide),
                        pdfOptions, registeredFamilies, registeredFontSlots, options, slideNumber);
                }
            }
        }
    }

    private static void RegisterPresentationTableFonts(PptCore.PowerPointTable table, int slideNumber, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, PowerPointPdfExportOptions options) {
        EnsureTableExportSize(table);
        foreach (var anchor in table.EnumerateAnchorCells()) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PptCore.PowerPointTableCell cell = anchor.Cell;
            RegisterPresentationFontCandidate(PptCore.PowerPointEffectiveRunStyleResolver.ResolveThemeFontReference(
                cell.FontFamily, cell.SlidePartRef.IsNone ? cell.OwnerPartRef : cell.SlidePartRef), pdfOptions, registeredFamilies, registeredFontSlots, options, slideNumber);
            IReadOnlyList<OfficeXmlNode> defaults = options.PdfOptions?.HasExplicitDefaultTableStyle == true
                ? Array.Empty<OfficeXmlNode>() : CreateTableTextDefaults(table, anchor.Row, anchor.Column);
            RegisterPresentationTableCellRunFonts(cell, slideNumber, pdfOptions, registeredFamilies, registeredFontSlots, options, defaults);
        }
    }

    private static void RegisterPresentationTableCellRunFonts(PptCore.PowerPointTableCell cell, int slideNumber, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, PowerPointPdfExportOptions options, IReadOnlyList<OfficeXmlNode> tableDefaults) {
        OfficeXmlNode textBody = cell.Element.Child(DrawingNamespace, "txBody");
        if (textBody.IsNone) {
            return;
        }

        foreach (OfficeXmlNode paragraph in textBody.Children(DrawingNamespace, "p")) {
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (!PptCore.PowerPointEquationText.IsEquation(child)
                    && (child.NamespaceId != DrawingNamespace || child.LocalName is not ("r" or "fld"))) continue;
                IReadOnlyList<OfficeXmlNode> sources =
                    ResolveTableTextPropertySources(cell, paragraph, child.Child(DrawingNamespace, "rPr"), tableDefaults);
                RegisterPresentationFontCandidate(
                    ReadRunFontName(cell, sources) ?? cell.FontFamily,
                    pdfOptions,
                    registeredFamilies,
                    registeredFontSlots,
                    options,
                    slideNumber);
            }
        }
    }

    private static void RegisterPresentationFontCandidate(
        string? familyName,
        PdfCore.PdfCreateOptions pdfOptions,
        HashSet<string> registeredFamilies,
        HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
        PowerPointPdfExportOptions options,
        int slideNumber,
        bool reportSubstitution = true) {
        if (PdfCore.PdfCreateOptions.TryAddOfficeFontFamilyKey(familyName, registeredFamilies, normalizeKey: null, out string trimmedFamilyName)) {
            if (pdfOptions.HasRenderingProfileFamilyPlanner(trimmedFamilyName)) {
                return;
            }

            if (pdfOptions.TryResolveFontFamilySubstitution(
                    trimmedFamilyName,
                    out PdfCore.PdfFontFamilySubstitution? substitution) &&
                substitution != null) {
                options.Report.Add(pdfOptions.CreateFontFamilySubstitutionWarning(
                    "OfficeIMO.PowerPoint.Pdf",
                    "font-family-substitution",
                    "Slide " + slideNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    trimmedFamilyName,
                    fallbackSlot: null,
                    resolvedFontFamily: substitution.TargetFontFamily,
                    additionalDetails: new Dictionary<string, string> {
                        ["slideNumber"] = slideNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    }));
                return;
            }

            if (pdfOptions.HasNamedFontFamily(trimmedFamilyName)) {
                return;
            }

            bool embedSystemFont = options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding &&
                options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding;
            if (embedSystemFont && pdfOptions.TryRegisterNamedOfficeFontFamily(trimmedFamilyName, out _)) {
                return;
            }

            bool mapped = pdfOptions.TryRegisterMappedOfficeFontFamily(
                trimmedFamilyName,
                registeredFontSlots,
                embedSystemFont,
                out PdfCore.PdfStandardFont fallback);
            bool representedExactly =
                mapped &&
                (pdfOptions.EmbeddedFontFamilySlotMatches(fallback, trimmedFamilyName) ||
                 (!pdfOptions.HasEmbeddedStandardFontFamily(fallback) &&
                  PdfCore.PdfStandardFontMapper.IsStandardPdfFamilyEquivalent(trimmedFamilyName, fallback)));
            if (reportSubstitution && !representedExactly) {
                PdfCore.PdfStandardFont reportedFallback = mapped
                    ? fallback
                    : PdfCore.PdfStandardFont.Helvetica;
                options.Report.Add(pdfOptions.CreateFontFamilySubstitutionWarning(
                    "OfficeIMO.PowerPoint.Pdf",
                    "font-family-substitution",
                    "Slide " + slideNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    trimmedFamilyName,
                    reportedFallback,
                    pdfOptions.GetEmbeddedFontFamilyName(reportedFallback),
                    new Dictionary<string, string> {
                        ["slideNumber"] = slideNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    },
                    sourceFontEmbeddingAllowed: embedSystemFont));
            }
        }
    }
}
