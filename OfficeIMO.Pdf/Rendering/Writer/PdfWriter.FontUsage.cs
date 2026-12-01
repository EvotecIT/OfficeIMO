namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    internal static System.Collections.Generic.IReadOnlyList<PdfStandardFont> CollectGeneratedStandardFonts(IEnumerable<IPdfBlock> blocks, PdfCreateOptions options) {
        return CollectGeneratedComplianceEvidence(document: null, blocks, options).StandardFonts;
    }

    internal static PdfGeneratedDocumentComplianceEvidence CollectGeneratedComplianceEvidence(PdfDocument? document, IEnumerable<IPdfBlock> blocks, PdfCreateOptions options) {
        Guard.NotNull(blocks, nameof(blocks));
        Guard.NotNull(options, nameof(options));

        using System.IDisposable? generatedSectionLayout = document?.BeginGeneratedSectionLayout();
        using LayoutResult layout = LayoutBlocks(blocks, options);
        return CollectGeneratedComplianceEvidence(layout, options);
    }

    private static PdfGeneratedDocumentComplianceEvidence CollectGeneratedComplianceEvidence(LayoutResult layout, PdfCreateOptions options) {
        Guard.NotNull(layout, nameof(layout));
        Guard.NotNull(options, nameof(options));

        var fonts = new System.Collections.Generic.HashSet<PdfStandardFont>();
        var fontUsages = new System.Collections.Generic.List<PdfGeneratedFontComplianceEvidence>();
        var images = new System.Collections.Generic.List<PdfGeneratedImageAccessibilityEvidence>();
        var drawings = new System.Collections.Generic.List<PdfGeneratedDrawingAccessibilityEvidence>();
        var forms = new System.Collections.Generic.List<PdfGeneratedFormAccessibilityEvidence>();
        int pagesWithPrintProductionBoxes = 0;
        int annotationCount = 0;
        int externalReferenceCount = 0;
        int optionalContentLayerCount = 0;
        System.Collections.Generic.IReadOnlyList<PageNumberInfo> pageNumberInfos = BuildPageNumberInfos(layout.Pages);

        for (int pageIndex = 0; pageIndex < layout.Pages.Count; pageIndex++) {
            LayoutResult.Page page = layout.Pages[pageIndex];
            PdfCreateOptions pageOptions = page.Options ?? options;
            if (pageOptions.PrintProductionPageBoxesSnapshot != null) {
                pageOptions.PrintProductionPageBoxesSnapshot.Resolve(pageOptions.PageWidth.ToPoints(), pageOptions.PageHeight.ToPoints());
                pagesWithPrintProductionBoxes++;
            }
            annotationCount += page.Annotations.Count + page.TextAnnotations.Count + page.FormFields.Sum(GetFormFieldWidgetCount);
            if (!options.FlattenVisualAnnotations) {
                annotationCount += page.FreeTextAnnotations.Count + page.HighlightAnnotations.Count;
            }
            externalReferenceCount += page.Annotations.Count(annotation => !string.IsNullOrWhiteSpace(annotation.Uri));
            optionalContentLayerCount += page.Layers.Distinct().Count();
            PdfStandardFont normalFont = ChooseNormal(pageOptions.DefaultFont);

            // Scan the stored content bytes directly for the four standard-font resource names; compliance
            // only needs to detect usage, so no bytes -> string decode is required (content is ASCII).
            byte[] layoutFontScanContent = layout.ReadContentBytes(page.Content);
            AddLayoutStandardFontUsage(layoutFontScanContent, "F1", normalFont);
            AddLayoutStandardFontUsage(layoutFontScanContent, "F2", ChooseBold(normalFont));
            AddLayoutStandardFontUsage(layoutFontScanContent, "F3", ChooseItalic(normalFont));
            AddLayoutStandardFontUsage(layoutFontScanContent, "F4", ChooseBoldItalic(normalFont));

            foreach (PdfStandardFont usedFont in page.UsedFonts) {
                fonts.Add(usedFont);
                AddGeneratedFontUsage(fontUsages, usedFont, pageOptions);
            }

            foreach (PdfNamedFontFace usedFont in page.UsedNamedFonts) {
                AddGeneratedFontUsage(fontUsages, usedFont, pageOptions);
            }

            int variantPageNumber = pageNumberInfos[pageIndex].VariantPageNumber;
            PdfTextWatermark? textWatermark = pageOptions.GetTextWatermarkForPage(variantPageNumber, pageNumberInfos[pageIndex].PageNumber);
            if (textWatermark != null && textWatermark.Opacity > 0D) {
                PdfStandardFont watermarkFont = GetTextWatermarkFont(textWatermark);
                fonts.Add(watermarkFont);
                AddGeneratedFontUsage(fontUsages, watermarkFont, pageOptions);
            }

            variantPageNumber = pageOptions.GetHeaderFooterVariantPageNumber(variantPageNumber, pageNumberInfos[pageIndex].PageNumber);
            if (pageOptions.HasHeaderTextContentForPage(variantPageNumber)) {
                if (TryResolvePageTextNamedFont(pageOptions, pageOptions.HeaderFontFamily, pageOptions.HeaderFont, out PdfNamedFontFace headerNamedFont)) {
                    AddGeneratedFontUsage(fontUsages, headerNamedFont, pageOptions);
                } else {
                    fonts.Add(pageOptions.HeaderFont);
                    AddGeneratedFontUsage(fontUsages, pageOptions.HeaderFont, pageOptions);
                }
            }

            if (pageOptions.HasFooterTextContentForPage(variantPageNumber)) {
                if (TryResolvePageTextNamedFont(pageOptions, pageOptions.FooterFontFamily, pageOptions.FooterFont, out PdfNamedFontFace footerNamedFont)) {
                    AddGeneratedFontUsage(fontUsages, footerNamedFont, pageOptions);
                } else {
                    fonts.Add(pageOptions.FooterFont);
                    AddGeneratedFontUsage(fontUsages, pageOptions.FooterFont, pageOptions);
                }
            }

            if (page.FormFields.Count > 0) {
                fonts.Add(PdfStandardFont.Helvetica);
                AddGeneratedFontUsage(fontUsages, PdfStandardFont.Helvetica, pageOptions);
                AddGeneratedFontUsage(fontUsages, PdfStandardFont.Helvetica, options);
                foreach (FormFieldAnnotation formField in page.FormFields) {
                    forms.Add(new PdfGeneratedFormAccessibilityEvidence(
                        formField.Name,
                        GetFormFieldWidgetCount(formField),
                        !string.IsNullOrWhiteSpace(formField.Style.AlternateName)));
                }
            }

            foreach (PageImage image in page.Images) {
                images.Add(new PdfGeneratedImageAccessibilityEvidence(!string.IsNullOrWhiteSpace(image.AlternativeText), image.IsDecorativeArtifact));
            }

            drawings.AddRange(page.Drawings);

            foreach (PdfHeaderFooterImage image in pageOptions.GetHeaderImagesForPage(variantPageNumber)) {
                bool hasAlternativeText = !string.IsNullOrWhiteSpace(image.AlternativeText);
                images.Add(new PdfGeneratedImageAccessibilityEvidence(hasAlternativeText, isDecorativeArtifact: !hasAlternativeText));
            }

            foreach (PdfHeaderFooterImage image in pageOptions.GetFooterImagesForPage(variantPageNumber)) {
                bool hasAlternativeText = !string.IsNullOrWhiteSpace(image.AlternativeText);
                images.Add(new PdfGeneratedImageAccessibilityEvidence(hasAlternativeText, isDecorativeArtifact: !hasAlternativeText));
            }

            PdfPageBackgroundImage? pageBackgroundImage = pageOptions.PageBackgroundImageSnapshot;
            if (pageBackgroundImage != null && pageBackgroundImage.Opacity > 0D) {
                images.Add(new PdfGeneratedImageAccessibilityEvidence(hasAlternativeText: false, isDecorativeArtifact: true));
            }

            PdfImageWatermark? imageWatermark = pageOptions.GetImageWatermarkForPage(pageNumberInfos[pageIndex].VariantPageNumber, pageNumberInfos[pageIndex].PageNumber);
            if (imageWatermark != null && imageWatermark.Opacity > 0D) {
                images.Add(new PdfGeneratedImageAccessibilityEvidence(hasAlternativeText: false, isDecorativeArtifact: true));
            }

            void AddLayoutStandardFontUsage(byte[] pageContent, string resourceName, PdfStandardFont font) {
                if (!UsesLayoutFontResource(layout, page, pageContent, resourceName)) {
                    return;
                }

                fonts.Add(font);
                AddGeneratedFontUsage(fontUsages, font, pageOptions);
            }
        }

        PdfStandardFont[] fontSnapshot = fonts
            .OrderBy(font => (int)font)
            .ToArray();
        return new PdfGeneratedDocumentComplianceEvidence(
            fontSnapshot,
            fontUsages.ToArray(),
            images.ToArray(),
            drawings.ToArray(),
            forms.ToArray(),
            layout.Pages.Count,
            pagesWithPrintProductionBoxes,
            annotationCount,
            externalReferenceCount,
            optionalContentLayerCount) {
            FormulasMissingAlternativeText = layout.Pages.SelectMany(page => page.StructElements)
                .Count(element => element.StructureType == "Formula" && string.IsNullOrWhiteSpace(element.AlternativeText)),
            EffectiveFileVersion = RequireStructureAssociatedFileVersion(layout, options),
            StructureAssociatedFiles = layout.Pages.SelectMany(page => page.StructElements)
                .SelectMany(element => element.AssociatedFiles).ToArray(),
            UnmappedGlyphs = CollectUnmappedGlyphs(fontUsages)
        };
    }

    // Layout has recorded every painted glyph by now, so this sees exactly what ToUnicode will be built from.
    private static (string FontName, System.Collections.Generic.IReadOnlyList<int> GlyphIds)[] CollectUnmappedGlyphs(
        System.Collections.Generic.IEnumerable<PdfGeneratedFontComplianceEvidence> fontUsages) {
        var unmapped = new System.Collections.Generic.List<(string FontName, System.Collections.Generic.IReadOnlyList<int> GlyphIds)>();
        var seen = new System.Collections.Generic.HashSet<object>(ReferenceEqualityComparer.Instance);
        foreach (PdfGeneratedFontComplianceEvidence usage in fontUsages) {
            PdfTrueTypeFontProgram? trueType = null;
            PdfOpenTypeCffFontProgram? cff = null;
            try {
                if (usage.NamedFont is PdfNamedFontFace face) {
                    if (!usage.Options.TryGetNamedFontProgramForGeneration(face, out trueType))
                        usage.Options.TryGetNamedOpenTypeCffFontProgramForGeneration(face, out cff);
                } else if (usage.StandardFont is PdfStandardFont font) {
                    if (!usage.Options.TryGetEmbeddedStandardFontProgramForGeneration(font, out _, out trueType))
                        usage.Options.TryGetEmbeddedStandardOpenTypeCffFontProgramForGeneration(font, out _, out cff);
                }
            } catch (Exception exception) when (PdfFontDiagnostics.IsFontProgramException(exception)) {
                // An unreadable font is reported by the embedded-font requirements; it has no glyph usage to check.
                continue;
            }
            object? program = (object?)trueType ?? cff;
            if (program == null || !seen.Add(program)) continue;
            System.Collections.Generic.IReadOnlyList<int> glyphIds = trueType?.GetUnmappedUsedGlyphIds() ?? cff!.GetUnmappedUsedGlyphIds();
            if (glyphIds.Count > 0) unmapped.Add((trueType?.FontName ?? cff!.FontName, glyphIds));
        }
        return unmapped.ToArray();
    }

    private static bool UsesLayoutFontResource(LayoutResult layout, LayoutResult.Page page, byte[] pageContent, string resourceName) {
        string qualifiedName = "/" + resourceName;
        if (UsesPdfResource(pageContent, qualifiedName)) {
            return true;
        }

        foreach (PageEffectGroup effect in page.EffectGroups) {
            if (UsesPdfResource(layout.ReadContentBytes(effect.Content), qualifiedName)) {
                return true;
            }
        }

        return false;
    }

    private static void AddGeneratedFontUsage(System.Collections.Generic.List<PdfGeneratedFontComplianceEvidence> usages, PdfStandardFont font, PdfCreateOptions options) {
        for (int i = 0; i < usages.Count; i++) {
            PdfGeneratedFontComplianceEvidence usage = usages[i];
            if (usage.StandardFont == font && !usage.NamedFont.HasValue && object.ReferenceEquals(usage.Options, options)) {
                return;
            }
        }

        usages.Add(new PdfGeneratedFontComplianceEvidence(font, options));
    }

    private static void AddGeneratedFontUsage(System.Collections.Generic.List<PdfGeneratedFontComplianceEvidence> usages, PdfNamedFontFace font, PdfCreateOptions options) {
        for (int i = 0; i < usages.Count; i++) {
            PdfGeneratedFontComplianceEvidence usage = usages[i];
            if (usage.NamedFont == font && !usage.StandardFont.HasValue && object.ReferenceEquals(usage.Options, options)) {
                return;
            }
        }

        usages.Add(new PdfGeneratedFontComplianceEvidence(font, options));
    }

    private static int GetFormFieldWidgetCount(FormFieldAnnotation formField) {
        if (formField.Kind == FormFieldAnnotationKind.RadioButtonGroup) {
            return formField.Options.Count;
        }

        return 1;
    }
}
