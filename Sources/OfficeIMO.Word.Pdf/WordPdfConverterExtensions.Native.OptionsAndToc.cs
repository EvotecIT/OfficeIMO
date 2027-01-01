using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static PdfCore.PdfCreateOptions CreateNativeOptions(
            WordDocument document,
            WordPdfExportOptions? options,
            NativeFontMap nativeFontMap,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            WordSection? firstSection = document.Sections.FirstOrDefault();
            PdfCore.PdfCreateOptions pdfOptions = options?.PdfOptions.Clone() ?? PdfCore.PdfCreateOptions.CreateConversionSnapshot(null);
            pdfOptions.UseFontUnitTextLayout = true;
            pdfOptions.BreaksBetweenIdeographs = UsesNativeEastAsianLayout(document);
            pdfOptions.KeepLastUnstableAnchoredPictureLayout = true;
            pdfOptions.LineSpaceMayRunIntoFootnotes = !UsesModernNativeWordLayout(document);
            pdfOptions.UsesWord2010PictureLayout = !UsesModernNativeWordLayout(document);
            pdfOptions.DefersOversizedFootnotes = true;
            // Up to Word 2010 a header or footer takes at most half of the page. Later layouts cut it to less, but only when both together take most of the page.
            pdfOptions.MaximumRunningContentShare = UsesModernNativeWordLayout(document) ? 0.4D : 0.5D;
            pdfOptions.CutsRunningContentForBody = UsesModernNativeWordLayout(document);
            pdfOptions.KeepsLinesOfDeferredFootnotes = !UsesModernNativeWordLayout(document);
            if (UsesNativeWordPerfectJustification(document))
                pdfOptions.WordJustificationOverflowEms = NativeWordPerfectJustificationOverflowEms;
            pdfOptions.PageNumberTexts = CurrentNativeStyleReferences?.PageNumbers ?? Array.Empty<PdfCore.PdfPageNumberText>();
            pdfOptions.PageMarkNavigation = CurrentNativeStyleReferences?.Navigation;
            pdfOptions.RulesEndingSpaces = ReadNativeOnOff(document.SettingsNode().WChild("compat").WChild("ulTrailSpace")) == true;
            // With font fallbacks turned off the caller asked for strict output, so uncovered text still fails.
            pdfOptions.ReportsMissingFontFeatures = false;
            pdfOptions.SubstituteUncoveredText = pdfOptions.TextFallbacks != PdfCore.PdfTextFallbackFeatures.None;
            ConfigureNativeReviewMarkupOverlay(pdfOptions);
            if (options?.IncludeLayoutPageLabels == true) {
                pdfOptions.IncludePageLabels = true;
                pdfOptions.IncludeLayoutPageNumberLabels = true;
            }
            // Flat running content follows the same source defaults as styled runs.
            // Retain the configured shaper so explicit ligatures use its Latin feature path.
            pdfOptions.DefaultTextFeatureSettings = default(NativeTextSpacing).ResolveFeatureSettings(pdfOptions.DefaultFontSize.ToPoints());
            if (!pdfOptions.HasExplicitTextWhitespaceConfiguration) {
                pdfOptions.TextWhitespaceMode = PdfCore.PdfTextWhitespaceMode.Preserve;
            }
            pdfOptions.UseContentStreamCompressionByDefault();
            if (options != null) {
                pdfOptions.ReportDiagnosticsTo(options.Report, "OfficeIMO.Word.Pdf");
            }

            NativeDocumentDefaults defaults = GetNativeDocumentDefaults(document);
            bool hasConfiguredPdfOptions =
                options?.HasExplicitPdfFontConfiguration == true;
            bool hasConfiguredDefaultFontSize =
                options?.HasExplicitPdfDefaultFontSizeConfiguration == true;
            if (!hasConfiguredDefaultFontSize) {
                pdfOptions.DefaultFontSize = global::OfficeIMO.OfficeLength.Points(defaults.FontSize);
            }
            if ((string.IsNullOrWhiteSpace(pdfOptions.Language) ||
                 string.Equals(pdfOptions.Language, "und", StringComparison.OrdinalIgnoreCase)) &&
                !string.IsNullOrWhiteSpace(defaults.Language)) {
                pdfOptions.Language = defaults.Language;
            }

            pdfOptions.PageSetup.Size = firstSection == null ? global::OfficeIMO.OfficePageSizes.Letter : GetNativePageSize(firstSection, options);
            pdfOptions.TextPlacement = ResolveNativeTextPlacement(options, document);
            pdfOptions.PageSetup.Margins(firstSection == null
                ? global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72))
                : GetNativeMargins(firstSection, options, GetNativeHeaderFooterMarginExpansion(firstSection, options, listMarkers)));
            pdfOptions.PageSetup.MirrorMargins = firstSection != null && ShouldMirrorNativeMargins(firstSection, options);
            bool allowSystemFontEmbedding = pdfOptions.ResourcePolicy.AllowSystemFontEmbedding;
            bool allowDocumentFontEmbedding = allowSystemFontEmbedding &&
                                              pdfOptions.ResourcePolicy.AllowDocumentFontEmbedding;
            // Embedded families are registered before the default font is chosen, so an embedded default family wins over
            // a substitute while caller-registered and installed families keep precedence.
            if (allowDocumentFontEmbedding) RegisterNativeDocumentEmbeddedFonts(document, pdfOptions, nativeFontMap);
            // Fonts or fallbacks the caller chose keep covering the characters the document's fonts lack.
            nativeFontMap.UsesInstalledFonts = !hasConfiguredPdfOptions && pdfOptions.EmbeddedFontFallbacks == null;
            bool appliedNativeDefaultFont = false;
            if (!hasConfiguredPdfOptions || !string.IsNullOrWhiteSpace(pdfOptions.FontFamily)) {
                appliedNativeDefaultFont = ApplyNativeDefaultFont(
                    document,
                    defaults,
                    options,
                    pdfOptions,
                    allowSystemFontEmbedding,
                    allowDocumentFontEmbedding,
                    nativeFontMap);
            }
            bool hasResolvedDocumentDefaultSubstitution =
                string.IsNullOrWhiteSpace(pdfOptions.FontFamily) &&
                EnumerateNativeFontFamilies(defaults.FontFamily, defaults.FontFamilies).Any(family =>
                    pdfOptions.TryResolveFontFamilySubstitution(OfficeFontFamilyParser.Quote(family), out PdfCore.PdfFontFamilySubstitution? substitution) &&
                    substitution != null);
            // Fallback candidates select no body font, so with no caller body font a registered
            // document default family stays on the run-resolution path, as it does without them.
            bool hasRegisteredDocumentDefaultFamily =
                string.IsNullOrWhiteSpace(pdfOptions.FontFamily) &&
                !pdfOptions.HasExplicitDefaultFont &&
                !pdfOptions.HasEmbeddedStandardFontFamily(pdfOptions.DefaultFont) &&
                EnumerateNativeFontFamilies(defaults.FontFamily, defaults.FontFamilies).Any(family =>
                    nativeFontMap.TryGetNamedFontFamily(family, out _) || nativeFontMap.TryGetFontSlot(family, out _) ||
                    pdfOptions.TryResolveNamedOfficeFontFamily(OfficeFontFamilyParser.Quote(family), out _) ||
                    pdfOptions.TryResolveEmbeddedFontFamilySlot(family, out _) ||
                    TryRegisterNativeDeclaredFontCandidate(family, pdfOptions, allowDocumentFontEmbedding, nativeFontMap));
            if (hasConfiguredPdfOptions &&
                !appliedNativeDefaultFont &&
                !hasResolvedDocumentDefaultSubstitution &&
                !hasRegisteredDocumentDefaultFamily) {
                nativeFontMap.PreferPdfDefaultForDocumentDefaultFont();
            }

            bool preserveConfiguredFontSlots = appliedNativeDefaultFont || hasConfiguredPdfOptions;
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots = RegisterNativeDocumentFonts(document, pdfOptions, preserveConfiguredFontSlots, allowDocumentFontEmbedding, nativeFontMap);
            ApplyNativeTextFallbacks(document, options, pdfOptions, registeredFontSlots, allowSystemFontEmbedding, listMarkers, nativeFontMap.SymbolText);
            pdfOptions.BackgroundColor = document.Background?.Color;
            pdfOptions.CreateOutlineFromHeadings = true;
            ApplyNativeBiDiViewerPreferences(document, pdfOptions);
            // Standard slots still without a font file take the theme fallback font, embedded, before any text is measured.
            if (allowSystemFontEmbedding) pdfOptions.ApplyDefaultFontEmbedding(standardMetrics: true);
            else pdfOptions.EmbedDefaultFonts = false;
            PrepareNativeMathFont(document, pdfOptions, nativeFontMap, options?.CancellationToken ?? default);
            pdfOptions.UseHorizontalHeaderLineMetrics = !UsesNativeWindowsEdition(options);
            nativeFontMap.AttachResolvedOptions(pdfOptions);
            return pdfOptions;
        }

        private static void ApplyNativeBiDiViewerPreferences(WordDocument document, PdfCore.PdfCreateOptions pdfOptions) {
            if (!HasNativeBiDiParagraph(document)) {
                return;
            }

            pdfOptions.ConfigureViewerPreferences(viewerPreferences => {
                if (!viewerPreferences.Direction.HasValue) {
                    viewerPreferences.Direction = PdfCore.PdfViewerDirection.RightToLeft;
                }
            });
        }

        private static bool HasNativeBiDiParagraph(WordDocument document) {
            foreach (WordSection section in document.Sections) {
                if (section.Elements.Any(HasNativeBiDiParagraph) ||
                    HasNativeBiDiParagraph(section.ResolveDefaultHeader()) ||
                    HasNativeBiDiParagraph(section.ResolveFirstHeader()) ||
                    HasNativeBiDiParagraph(section.ResolveEvenHeader()) ||
                    HasNativeBiDiParagraph(section.ResolveDefaultFooter()) ||
                    HasNativeBiDiParagraph(section.ResolveFirstFooter()) ||
                    HasNativeBiDiParagraph(section.ResolveEvenFooter())) {
                    return true;
                }
            }

            return false;
        }

        private static bool HasNativeBiDiParagraph(WordHeaderFooter? headerFooter) =>
            headerFooter?.Elements.Any(HasNativeBiDiParagraph) == true;

        private static bool HasNativeBiDiParagraph(WordElement element) {
            if (element is WordParagraph paragraph) {
                return IsNativeBiDiParagraph(paragraph);
            }

            if (element is WordTable table) {
                foreach (WordTableRow row in table.Rows) {
                    foreach (WordTableCell cell in row.Cells) {
                        foreach (WordElement cellElement in cell.Elements) {
                            if (HasNativeBiDiParagraph(cellElement)) {
                                return true;
                            }
                        }
                    }
                }
            }

            return false;
        }

        private static bool ApplyNativeDefaultFont(
            WordDocument document,
            NativeDocumentDefaults defaults,
            WordPdfExportOptions? options,
            PdfCore.PdfCreateOptions pdfOptions,
            bool allowSystemFontEmbedding,
            bool allowDocumentFontEmbedding,
            NativeFontMap nativeFontMap) {
            string? optionFontFamily = pdfOptions.FontFamily;
            if (!string.IsNullOrWhiteSpace(optionFontFamily) &&
                TryApplyNativeDefaultFontCandidate(optionFontFamily, pdfOptions, embedSystemFont: allowSystemFontEmbedding,
                    replaceBodyResources: true)) {
                RegisterAppliedNativeDefaultFont(optionFontFamily!, pdfOptions, nativeFontMap, allowSystemFontEmbedding);
                return true;
            }
            if (!string.IsNullOrWhiteSpace(optionFontFamily) && options?.HasExplicitPdfFontConfiguration == true) {
                return false;
            }

            foreach (string? family in EnumerateNativeFontFamilies(defaults.FontFamily, defaults.FontFamilies).Concat(new[] {
                document.Settings.FontFamily,
                document.Settings.FontFamilyHighAnsi,
                document.Settings.FontFamilyEastAsia,
                document.Settings.FontFamilyComplexScript
            })) {
                // Keep an available named source family on the run-resolution path.
                // Mapping it to a standard slot would suppress inherited named text.
                if (!string.IsNullOrWhiteSpace(family) &&
                    (pdfOptions.TryResolveNamedOfficeFontFamily(OfficeFontFamilyParser.Quote(family!), out _) ||
                     pdfOptions.TryResolveEmbeddedFontFamilySlot(family!, out _))) {
                    return false;
                }
                if (!string.IsNullOrWhiteSpace(family) && TryRegisterNativeDeclaredFontCandidate(
                        family!, pdfOptions, allowDocumentFontEmbedding, nativeFontMap)) {
                    return false;
                }
                if (!string.IsNullOrWhiteSpace(family) &&
                    TryApplyNativeDefaultFontCandidate(OfficeFontFamilyParser.Quote(family!), pdfOptions, embedSystemFont: allowDocumentFontEmbedding)) {
                    RegisterAppliedNativeDefaultFont(family!, pdfOptions, nativeFontMap, allowDocumentFontEmbedding);
                    return true;
                }
            }

            return false;
        }

        private static void RegisterAppliedNativeDefaultFont(string familyName, PdfCore.PdfCreateOptions pdfOptions, NativeFontMap nativeFontMap, bool sourceFontEmbeddingAllowed) {
            nativeFontMap.Register(familyName, pdfOptions.DefaultFont);
            nativeFontMap.PreferPdfDefaultForDocumentDefaultFont();

            bool representedExactly =
                EmbeddedFontSlotMatchesFamily(pdfOptions, pdfOptions.DefaultFont, familyName) ||
                (!pdfOptions.HasEmbeddedStandardFontFamily(pdfOptions.DefaultFont) &&
                 PdfCore.PdfStandardFontMapper.IsStandardPdfFamilyEquivalent(familyName, pdfOptions.DefaultFont));
            if (!representedExactly) {
                nativeFontMap.ReportFontSubstitution(
                    pdfOptions,
                    familyName,
                    pdfOptions.DefaultFont,
                    GetEmbeddedFontFamilyName(pdfOptions, pdfOptions.DefaultFont),
                    sourceFontEmbeddingAllowed);
            }
        }

        private static void ApplyNativeTextFallbacks(
            WordDocument document,
            WordPdfExportOptions? options,
            PdfCore.PdfCreateOptions pdfOptions,
            HashSet<PdfCore.PdfStandardFont> reservedFontSlots,
            bool allowSystemFontEmbedding,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            IReadOnlyCollection<string> symbolText) {
            if (options == null ||
                !allowSystemFontEmbedding ||
                pdfOptions.TextFallbacks == PdfCore.PdfTextFallbackFeatures.None) {
                return;
            }

            PdfCore.PdfTextFallbackFeatures fallbackFeatures = pdfOptions.TextFallbacks;
            if (document.Charts.Count == 0 && document.SmartArts.Count == 0) {
                fallbackFeatures = PdfCore.PdfTextDiagnostics.ResolveRequiredFallbackFeatures(
                    fallbackFeatures,
                    EnumerateNativeDocumentFallbackText(document, listMarkers).Concat(symbolText));
            }
            if (fallbackFeatures == PdfCore.PdfTextFallbackFeatures.None) {
                return;
            }

            bool preserveCallerFontSlots =
                options.HasExplicitPdfFontConfiguration ||
                !string.IsNullOrWhiteSpace(pdfOptions.FontFamily);
            if (preserveCallerFontSlots) {
                fallbackFeatures &= ~PdfCore.PdfTextFallbackFeatures.DocumentFont;
            }

            if (fallbackFeatures != PdfCore.PdfTextFallbackFeatures.None) {
                pdfOptions.UseTextFallbacks(
                    fallbackFeatures,
                    reservedFontSlots,
                    allowSystemFontEmbedding,
                    preserveCallerFontSlots,
                    requiredText: string.Join("\n", EnumerateNativeDocumentFallbackText(document, listMarkers).Concat(symbolText)));
                foreach (PdfCore.PdfStandardFont slot in pdfOptions.EmbeddedFontFallbacks?.FontSlots ?? Array.Empty<PdfCore.PdfStandardFont>()) {
                    PdfCore.PdfCreateOptions.AddRegisteredFontFamilySlot(reservedFontSlots, slot);
                }
            }
        }

        private static IEnumerable<string?> EnumerateNativeDocumentFallbackText(
            WordDocument document,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            yield return document.DocumentNode().InnerText;
            OfficeXmlNode footnotes = document.FootnotesNode();
            yield return footnotes.IsNone ? null : footnotes.InnerText;
            OfficeXmlNode endnotes = document.EndnotesNode();
            yield return endnotes.IsNone ? null : endnotes.InnerText;

            foreach ((int Level, string Marker) marker in listMarkers.Values) {
                yield return marker.Marker;
            }

            foreach (WordSection section in document.Sections) {
                foreach (WordHeaderFooter? headerFooter in new WordHeaderFooter?[] {
                             section.ResolveDefaultHeader(),
                             section.ResolveFirstHeader(),
                             section.ResolveEvenHeader(),
                             section.ResolveDefaultFooter(),
                             section.ResolveFirstFooter(),
                             section.ResolveEvenFooter()
                         }) {
                    NativeHeaderFooterText? text = GetNativeHeaderFooterText(headerFooter, listMarkers);
                    yield return text?.Left;
                    yield return text?.Center;
                    yield return text?.Right;
                }

                foreach (WordWatermark watermark in section.Watermarks) {
                    yield return watermark.Text;
                }
                yield return ResolveNativeHeaderWatermark(section.ResolveDefaultHeader())?.Text;
                yield return ResolveNativeHeaderWatermark(section.ResolveFirstHeader())?.Text;
                yield return ResolveNativeHeaderWatermark(section.ResolveEvenHeader())?.Text;
            }

            yield return GetNativeGeneratedInlineText(document);
        }

        private static bool TryApplyNativeDefaultFontCandidate(string? familyName, PdfCore.PdfCreateOptions pdfOptions, bool embedSystemFont,
            bool requireEmbeddedFont = false, bool replaceBodyResources = false) {
            if (string.IsNullOrWhiteSpace(familyName)) {
                return false;
            }

            return pdfOptions.TryUseInheritedOfficeFontFamily(familyName, embedSystemFont, requireEmbeddedFont, replaceBodyResources);
        }

        private static HashSet<PdfCore.PdfStandardFont> RegisterNativeDocumentFonts(WordDocument document, PdfCore.PdfCreateOptions pdfOptions, bool preserveConfiguredFontSlots, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            var registeredFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots = pdfOptions.CreateRegisteredFontFamilySlots(preserveConfiguredFontSlots);
            if (!nativeFontMap.UsePdfDefaultForDocumentDefaultFont) {
                NativeDocumentDefaults defaults = GetNativeDocumentDefaults(document);
                RegisterNativeFontCandidates(EnumerateNativeFontFamilies(defaults.FontFamily, defaults.FontFamilies),
                    pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }

            foreach (WordSection section in document.Sections) {
                foreach (WordElement element in CollapseNativeParagraphElements(section.Elements)) {
                    RegisterNativeElementFonts(element, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                }

                RegisterNativeHeaderFooterFonts(section.ResolveDefaultHeader(), pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                RegisterNativeHeaderFooterFonts(section.ResolveFirstHeader(), pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                RegisterNativeHeaderFooterFonts(section.ResolveEvenHeader(), pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                RegisterNativeHeaderFooterFonts(section.ResolveDefaultFooter(), pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                RegisterNativeHeaderFooterFonts(section.ResolveFirstFooter(), pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                RegisterNativeHeaderFooterFonts(section.ResolveEvenFooter(), pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);

                foreach (WordWatermark watermark in section.Watermarks.Concat(
                             new[] { section.ResolveDefaultHeader(), section.ResolveFirstHeader(), section.ResolveEvenHeader() }.Select(ResolveNativeHeaderWatermark).OfType<WordWatermark>())) {
                    RegisterNativeFontCandidate(watermark.FontFamily, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                }
            }

            RegisterNativeTextBoxFonts(document, document.BodyNode(), pdfOptions, registeredFamilies, registeredFontSlots,
                allowSystemFontEmbedding, nativeFontMap);
            RegisterNativePageFootnoteFonts(document, pdfOptions, registeredFamilies, registeredFontSlots,
                allowSystemFontEmbedding, nativeFontMap);

            // Comment balloons in the markup pane use the comments' own fonts.
            if (CurrentNativeReviewMarkup is { } reviewMarkup) {
                if (allowSystemFontEmbedding)
                    RegisterNativeAvailableFont(reviewMarkup.BalloonLabelFont, pdfOptions, registeredFamilies, allowSystemFontEmbedding, nativeFontMap);
                var balloonParagraphs = new HashSet<OfficeXmlNode>();
                foreach (WordParagraph paragraph in reviewMarkup.BalloonParagraphs) {
                    if (!balloonParagraphs.Add(paragraph.ParagraphNode)) continue;
                    RegisterNativeElementFonts(paragraph, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                }
            }

            if (nativeFontMap.RightToLeftText.Count > 0)
                nativeFontMap.RegisterRightToLeftSubstitutes(pdfOptions, family => {
                    if (pdfOptions.TryResolveNamedOfficeFontFamily(OfficeFontFamilyParser.Quote(family), out _) ||
                        pdfOptions.TryResolveEmbeddedFontFamilySlot(family, out _) ||
                        nativeFontMap.UsesInstalledFonts && allowSystemFontEmbedding && PdfCore.PdfEmbeddedFontFamily.TryFromSystem(family, out _))
                        RegisterNativeFontCandidate(family, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                });
            return registeredFontSlots;
        }

        private static void RegisterNativeHeaderFooterFonts(WordHeaderFooter? headerFooter, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            if (headerFooter == null) {
                return;
            }

            if (!headerFooter.Node().HasChildren()) {
                RegisterNativeElementFonts(CreateNativeImplicitRunningParagraph(headerFooter), pdfOptions,
                    registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                return;
            }

            foreach (WordElement element in CollapseNativeParagraphElements(headerFooter.Elements)) {
                RegisterNativeElementFonts(element, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }

            RegisterNativeTextBoxFonts(headerFooter.Document, headerFooter.Node(), pdfOptions, registeredFamilies, registeredFontSlots,
                allowSystemFontEmbedding, nativeFontMap);
        }

        /// <summary>Registers the fonts of the text in text boxes and shapes, whose paragraphs are laid out with their own fonts.</summary>
        private static void RegisterNativeTextBoxFonts(WordDocument document, OfficeXmlNode story, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            foreach (OfficeXmlNode source in story.Elements().SelectMany(element => element.ModelDescendants("txbxContent"))
                .SelectMany(textBox => textBox.ModelDescendants("p"))) {
                RegisterNativeParagraphContentFonts(document.ParagraphView(source), NativeTableRunStyleDefaults.Empty,
                    pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }
        }

        private static void RegisterNativeElementFonts(WordElement element, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            if (element is WordParagraph paragraph) {
                RegisterNativeParagraphContentFonts(
                    paragraph,
                    NativeTableRunStyleDefaults.Empty,
                    pdfOptions,
                    registeredFamilies,
                    registeredFontSlots,
                    allowSystemFontEmbedding,
                    nativeFontMap);
            } else if (element is WordTable table) {
                RegisterNativeTableFonts(table, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            } else {
                // Content controls, cover pages and a table of contents drawn as stored use the fonts of what they hold.
                IEnumerable<WordElement> content = element switch {
                    WordCoverPage coverPage => GetNativeStructuredBlockElements(coverPage.Document, coverPage.SdtBlockNode()),
                    WordTableOfContents tableOfContent when ShowsNativeStoredEntries(tableOfContent) =>
                        GetNativeStructuredBlockElements(tableOfContent.Document, tableOfContent.SdtBlockNode()),
                    WordStructuredDocumentTag control => GetNativeStructuredBlockElements(control.Document, control.SdtBlockNode()),
                    _ => Array.Empty<WordElement>()
                };
                foreach (WordElement child in content) {
                    RegisterNativeElementFonts(child, pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                }
            }
        }

        private static void RegisterNativeTableFonts(WordTable table, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            foreach ((WordParagraph paragraph, NativeTableRunStyleDefaults runStyle) in
                EnumerateNativeTableParagraphs(table, GetNativeDocumentDefaults(table.Document), pdfOptions.HasExplicitDefaultTableStyle)) {
                RegisterNativeParagraphContentFonts(paragraph, runStyle, pdfOptions,
                    registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }
        }

        /// <summary>The paragraphs of a table and its nested tables, each with the run formatting its cell takes from the table style.</summary>
        private static IEnumerable<(WordParagraph Paragraph, NativeTableRunStyleDefaults RunStyle)> EnumerateNativeTableParagraphs(
            WordTable table, NativeDocumentDefaults nativeDefaults, bool ignoreFallbackTableStyle) {
            foreach (WordTable currentTable in EnumerateNativeTableTree(table)) {
                NativeTableStyleDefaults tableStyleDefaults = GetNativeTableStyleDefaults(currentTable, nativeDefaults, ignoreFallbackTableStyle);

                TableLayout layout = TableLayoutCache.GetLayout(currentTable);
                int columnCount = GetNativeTableColumnCount(layout);
                int headerCount = GetNativeTableVisualHeaderRowCount(currentTable, layout.Rows.Count,
                    GetNativeTableRepeatedHeaderRowCount(currentTable, layout.Rows.Count));
                int footerStart = currentTable.ConditionalFormattingLastRow == true && layout.Rows.Count > headerCount
                    ? layout.Rows.Count - 1 : layout.Rows.Count;
                for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                    int columnIndex = GetNativeTableRowStartColumn(layout, rowIndex);
                    foreach (WordTableCell cell in layout.Rows[rowIndex]) {
                        if (IsNativeHorizontalMergeContinuation(cell)) continue;
                        int span = GetNativeCellColumnSpan(cell);
                        if (!IsNativeVerticalMergeContinuation(cell)) {
                            NativeTableStyleDefaults cellStyle = GetNativeTableCellStyleDefaults(currentTable,
                                tableStyleDefaults, rowIndex, columnIndex, span, columnCount, headerCount, footerStart);
                            // Cell.Paragraphs holds a view per run; one view per paragraph reads its runs once.
                            foreach (WordParagraph paragraph in GetNativeCellParagraphs(cell)) yield return (paragraph, cellStyle.RunStyle);
                            // The paragraphs above leave out those inside block content controls.
                            foreach (WordParagraph paragraph in EnumerateNativeStructuredContentElements(
                                cell.Elements.OfType<WordStructuredDocumentTag>(), 0).OfType<WordParagraph>())
                                yield return (paragraph, cellStyle.RunStyle);
                        }
                        columnIndex += span;
                    }
                }
            }
        }

        private static void RegisterNativeParagraphContentFonts(
            WordParagraph paragraph,
            NativeTableRunStyleDefaults tableRunStyleDefaults,
            PdfCore.PdfCreateOptions pdfOptions,
            HashSet<string> registeredFamilies,
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
            bool allowSystemFontEmbedding,
            NativeFontMap nativeFontMap) {
            List<WordParagraph> runs = GetNativeRuns(paragraph, includeInlineContentControls: true);
            OfficeXmlNode markFonts = GetNativeEmptyParagraphMarkFonts(paragraph, runs);
            if (markFonts.Exists) {
                RegisterNativeFontCandidates(EnumerateNativeRunFontFamilies(paragraph._document, markFonts),

                    pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }
            if (runs.Count == 0) {
                NativeCharacterStyleDefaults markStyle = GetNativeCharacterStyleDefaults(paragraph._document, paragraph.Node().WChild("pPr").WChild("rPr"));
                RegisterNativeFontCandidates(EnumerateNativeFontFamilies(markStyle.FontFamily, markStyle.FontFamilies),
                    pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                RegisterNativeEffectiveParagraphFont(
                    paragraph,
                    tableRunStyleDefaults,
                    pdfOptions,
                    registeredFamilies,
                    registeredFontSlots,
                    allowSystemFontEmbedding,
                    nativeFontMap);
            } else {
                foreach (WordParagraph run in runs) {
                    RegisterNativeEffectiveParagraphFont(
                        run,
                        tableRunStyleDefaults,
                        pdfOptions,
                        registeredFamilies,
                        registeredFontSlots,
                        allowSystemFontEmbedding,
                        nativeFontMap);
                    // A diagram drawn from its stored drawing has text of its own.
                    foreach (OfficeXmlNode text in run.EffectiveRunContentNodes()
                        .SelectMany(content => GetNativeSmartArtGroup(paragraph, run, content, null).DescendantElements(WordXml.W, "p")))
                        RegisterNativeParagraphContentFonts(paragraph._document.ParagraphView(text), NativeTableRunStyleDefaults.Empty,
                            pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
                }
            }

            // Both authored states belong to the document even though only one
            // has a cached visible run. Filling the PDF selects its other AP.
            foreach (string family in GetNativeCheckBoxAppearanceFontFamilies(paragraph)) {
                RegisterNativeFontCandidate(family, pdfOptions, registeredFamilies,
                    registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }

            WordDocumentTraversal.ListInfo? listInfo = WordDocumentTraversal.GetListInfo(paragraph);
            if (listInfo?.LevelSuffix == WordListLevelSuffix.Space) {
                RegisterNativeFontCandidate("Arial", pdfOptions, registeredFamilies,
                    registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
            }
            if (listInfo.HasValue &&
                !ShouldUseNativeListTextFontForNormalizedMarker(
                    listInfo.Value,
                    NormalizeNativeBulletMarker(listInfo.Value.LevelText ?? string.Empty))) {
                RegisterNativeFontCandidate(
                    listInfo.Value.MarkerFontFamily,
                    pdfOptions,
                    registeredFamilies,
                    registeredFontSlots,
                    allowSystemFontEmbedding,
                    nativeFontMap);
            } else if (listInfo.HasValue) {
                RegisterNativeAvailableFont(listInfo.Value.MarkerFontFamily, pdfOptions,
                    registeredFamilies, allowSystemFontEmbedding, nativeFontMap);
            }
        }

        // A marker drawn in the text font still takes its line height from the numbering
        // level's font. Only that font's metrics are needed. A balloon label font is likewise optional. Each is used when it is registered
        // as itself, in a named family or its own font slot, or installed; never through a
        // substitution or a newly assigned slot.
        private static void RegisterNativeAvailableFont(string? familyName, PdfCore.PdfCreateOptions pdfOptions,
            HashSet<string> registeredFamilies, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            if (string.IsNullOrWhiteSpace(familyName) || nativeFontMap.TryGetNamedFontFamily(familyName, out _) ||
                nativeFontMap.TryGetFontSlot(familyName, out _) ||
                registeredFamilies.Contains(NormalizeNativeFontFamily(familyName!))) return;
            string literalFamily = OfficeFontFamilyParser.Quote(familyName!.Trim());
            if (pdfOptions.TryResolveFontFamilySubstitution(literalFamily, out PdfCore.PdfFontFamilySubstitution? substitution) &&
                substitution != null) return;
            if (pdfOptions.TryResolveEmbeddedFontFamilySlot(familyName.Trim(), out PdfCore.PdfStandardFont slot)) {
                nativeFontMap.Register(familyName.Trim(), slot);
                return;
            }
            if (pdfOptions.TryResolveNamedOfficeFontFamily(literalFamily, out string? registered) && registered != null ||
                allowSystemFontEmbedding && pdfOptions.TryRegisterNamedOfficeFontFamily(literalFamily, out registered) && registered != null)
                nativeFontMap.RegisterNamed(familyName.Trim(), registered);
        }

        private static void RegisterNativeEffectiveParagraphFont(
            WordParagraph paragraph,
            NativeTableRunStyleDefaults tableRunStyleDefaults,
            PdfCore.PdfCreateOptions pdfOptions,
            HashSet<string> registeredFamilies,
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
            bool allowSystemFontEmbedding,
            NativeFontMap nativeFontMap) {
            NativeCharacterStyleDefaults characterStyleDefaults =
                GetNativeCharacterStyleDefaults(paragraph._document, GetNativeRunProperties(paragraph));
            NativeParagraphStyleDefaults paragraphStyleDefaults = GetNativeParagraphStyleDefaults(paragraph);
            RegisterNativeFontCandidates(
                EnumerateNativeParagraphOwnFontFamilies(paragraph).Concat(EnumerateNativeStyleFontFamilies(
                    characterStyleDefaults, paragraphStyleDefaults, tableRunStyleDefaults, default, includeDocument: false)),
                pdfOptions,
                registeredFamilies,
                registeredFontSlots,
                allowSystemFontEmbedding,
                nativeFontMap);
            NativeRunFontFamilies families = ResolveNativeEffectiveFontFamilies(paragraph, characterStyleDefaults,
                paragraphStyleDefaults, tableRunStyleDefaults, GetNativeDocumentDefaults(paragraph._document));
            string text = paragraph.Text;
            if (PdfCore.PdfCharacterFallback.TryMapSymbolCodes(GetNativeSymbolFontFamilies(paragraph, families).HighAnsi, text, out string? symbols))
                nativeFontMap.SymbolText.UnionWith(OfficeTextElements.Enumerate(symbols!));
            foreach (OfficeXmlNode content in paragraph.EffectiveRunContentNodes())
                if (content.Attribute(OfficeXmlNamespaces.None, NativeProjectedSymbolFontAttribute) is string symbolFont &&
                    PdfCore.PdfSymbolicFontEncoding.ForFamily(symbolFont) != null)
                    RegisterNativeAvailableFont(symbolFont, pdfOptions, registeredFamilies, allowSystemFontEmbedding, nativeFontMap);
            if (HasNativeNonAsciiText(text))
                RegisterNativeScriptFonts(paragraph, families,
                    pdfOptions, registeredFamilies, registeredFontSlots, allowSystemFontEmbedding, nativeFontMap);
        }

        private static void RegisterNativeFontCandidate(string? familyName, PdfCore.PdfCreateOptions pdfOptions, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredFontSlots, bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            if (!PdfCore.PdfCreateOptions.TryAddOfficeFontFamilyKey(familyName, registeredFamilies, NormalizeNativeFontFamily, out string trimmedFamilyName)) {
                return;
            }

            string literalFamily = OfficeFontFamilyParser.Quote(trimmedFamilyName);
            if (pdfOptions.HasRenderingProfileFamilyPlanner(literalFamily)) {
                nativeFontMap.RegisterNamed(trimmedFamilyName, trimmedFamilyName);
                return;
            }

            if (pdfOptions.TryResolveFontFamilySubstitution(
                    literalFamily,
                    out PdfCore.PdfFontFamilySubstitution? substitution) &&
                substitution != null) {
                nativeFontMap.RegisterNamed(trimmedFamilyName, substitution.TargetFontFamily);
                nativeFontMap.ReportFontSubstitution(
                    pdfOptions,
                    trimmedFamilyName,
                    fallbackSlot: null,
                    substitution.TargetFontFamily,
                    sourceFontFamilyRequest: literalFamily);
                return;
            }

            if (pdfOptions.TryResolveNamedOfficeFontFamily(
                    literalFamily,
                    out string? registeredNamedFamily) &&
                registeredNamedFamily != null) {
                nativeFontMap.RegisterNamed(trimmedFamilyName, registeredNamedFamily);
                return;
            }

            if (pdfOptions.TryResolveEmbeddedFontFamilySlot(trimmedFamilyName, out PdfCore.PdfStandardFont embeddedSlot)) {
                registeredFontSlots.Add(embeddedSlot);
                nativeFontMap.Register(trimmedFamilyName, embeddedSlot);
                return;
            }

            if (TryRegisterNativeDeclaredFontCandidate(trimmedFamilyName, pdfOptions, allowSystemFontEmbedding, nativeFontMap)) {
                if (nativeFontMap.TryGetFontSlot(trimmedFamilyName, out PdfCore.PdfStandardFont declaredSlot)) {
                    registeredFontSlots.Add(declaredSlot);
                }
                return;
            }

            if (allowSystemFontEmbedding &&
                pdfOptions.TryRegisterNamedOfficeFontFamily(literalFamily, out string? registeredFamilyName) &&
                registeredFamilyName != null) {
                nativeFontMap.RegisterNamed(trimmedFamilyName, registeredFamilyName);
                return;
            }

            if (allowSystemFontEmbedding &&
                PdfCore.PdfStandardFontMapper.TryMapFontFamily(literalFamily, out PdfCore.PdfStandardFont mappedFont) &&
                registeredFontSlots.Contains(PdfCore.PdfStandardFontMapper.GetFontFamily(mappedFont)) &&
                !EmbeddedFontSlotMatchesFamily(pdfOptions, mappedFont, trimmedFamilyName) &&
                PdfCore.PdfEmbeddedFontFamily.TryFromSystem(trimmedFamilyName, out PdfCore.PdfEmbeddedFontFamily? distinctEmbeddedFamily) &&
                distinctEmbeddedFamily != null) {
                if (PdfCore.PdfCreateOptions.TrySelectAvailableFontFamilySlot(trimmedFamilyName, registeredFontSlots, out PdfCore.PdfStandardFont distinctFontSlot)) {
                    registeredFontSlots.Add(distinctFontSlot);
                    pdfOptions.RegisterFontFamily(distinctFontSlot, distinctEmbeddedFamily);
                    nativeFontMap.Register(trimmedFamilyName, distinctFontSlot);
                    return;
                }

                nativeFontMap.ReportSlotExhaustion(
                    trimmedFamilyName,
                    mappedFont,
                    GetEmbeddedFontFamilyName(pdfOptions, mappedFont));
            }

            if (pdfOptions.TryRegisterMappedOfficeFontFamily(literalFamily, registeredFontSlots, allowSystemFontEmbedding, out PdfCore.PdfStandardFont fontFamily)) {
                nativeFontMap.Register(trimmedFamilyName, fontFamily);
                bool representedExactly =
                    EmbeddedFontSlotMatchesFamily(pdfOptions, fontFamily, trimmedFamilyName) ||
                    (!pdfOptions.HasEmbeddedStandardFontFamily(fontFamily) &&
                     PdfCore.PdfStandardFontMapper.IsStandardPdfFamilyEquivalent(literalFamily, fontFamily));
                if (!representedExactly) {
                    nativeFontMap.ReportFontSubstitution(
                        pdfOptions,
                        trimmedFamilyName,
                        fontFamily,
                        GetEmbeddedFontFamilyName(pdfOptions, fontFamily),
                        sourceFontEmbeddingAllowed: allowSystemFontEmbedding);
                }
                return;
            }

            if (allowSystemFontEmbedding &&
                PdfCore.PdfCreateOptions.TrySelectAvailableFontFamilySlot(trimmedFamilyName, registeredFontSlots, out PdfCore.PdfStandardFont fontSlot) &&
                PdfCore.PdfEmbeddedFontFamily.TryFromSystem(trimmedFamilyName, out PdfCore.PdfEmbeddedFontFamily? embeddedFamily) &&
                embeddedFamily != null) {
                registeredFontSlots.Add(fontSlot);
                pdfOptions.RegisterFontFamily(fontSlot, embeddedFamily);
                nativeFontMap.Register(trimmedFamilyName, fontSlot);
                return;
            }

            PdfCore.PdfStandardFont fallback = PdfCore.PdfStandardFontMapper.TryMapFontFamily(literalFamily, out PdfCore.PdfStandardFont mappedFallback)
                ? mappedFallback
                : PdfCore.PdfStandardFont.Helvetica;
            nativeFontMap.ReportFontSubstitution(
                pdfOptions,
                trimmedFamilyName,
                fallback,
                GetEmbeddedFontFamilyName(pdfOptions, fallback),
                sourceFontEmbeddingAllowed: allowSystemFontEmbedding);
        }

        /// <summary>Tries the literal source, explicit fallback list and declared alternates before implicit substitution.</summary>
        private static bool TryRegisterNativeDeclaredFontCandidate(string sourceFamily, PdfCore.PdfCreateOptions pdfOptions,
            bool allowSystemFontEmbedding, NativeFontMap nativeFontMap) {
            IReadOnlyList<string> alternates = nativeFontMap.GetDeclaredFontAlternates(sourceFamily)
                .Concat(nativeFontMap.GetFontTableSubstitutes(sourceFamily))
                .Concat(nativeFontMap.GetLatinSubstitutes(sourceFamily, pdfOptions)).ToArray();
            // A PostScript name stands for its family, even where the face it names is installed. So does one in a list.
            List<string> names = OfficeFontFamilyParser.Parse(sourceFamily, allowSemicolonSeparators: true);
            IReadOnlyList<string> listedFamilies = names.SelectMany(name => GetNativePostScriptFamily(name) is { } family ? new[] { family, name } : new[] { name }).ToArray();
            string firstCandidate = names.Count == 1 ? listedFamilies[0] : sourceFamily;
            string? replacement = allowSystemFontEmbedding ? GetNativeReplacedFont(sourceFamily) : null;
            if (replacement == null && alternates.Count == 0 && listedFamilies.Count == 1 &&
                string.Equals(listedFamilies[0], sourceFamily, StringComparison.Ordinal)) return false;
            // A registered family may itself contain delimiters. Only consider the legacy
            // list interpretation after the complete literal name has proved unavailable.
            foreach (string candidate in new[] { replacement ?? firstCandidate, firstCandidate }.Concat(listedFamilies).Concat(alternates)
                         .Distinct(StringComparer.OrdinalIgnoreCase)) {
                string quoted = OfficeFontFamilyParser.Quote(candidate);
                // An explicitly listed source candidate retains the existing list diagnostics.
                string selectedSourceFamily = listedFamilies.Contains(candidate, StringComparer.OrdinalIgnoreCase)
                    ? candidate : sourceFamily;
                string? named = null;
                if (pdfOptions.HasRenderingProfileFamilyPlanner(quoted)) named = candidate;
                else if (pdfOptions.TryResolveNamedOfficeFontFamily(quoted, out string? registered)) named = registered;
                else if (pdfOptions.TryResolveEmbeddedFontFamilySlot(candidate, out PdfCore.PdfStandardFont embeddedSlot)) {
                    nativeFontMap.Register(sourceFamily, embeddedSlot);
                    if (!string.Equals(NormalizeNativeFontFamily(selectedSourceFamily), NormalizeNativeFontFamily(candidate),
                            StringComparison.OrdinalIgnoreCase)) {
                        nativeFontMap.ReportFontSubstitution(pdfOptions, sourceFamily, embeddedSlot, candidate,
                            sourceFontEmbeddingAllowed: allowSystemFontEmbedding);
                    }
                    return true;
                } else if (allowSystemFontEmbedding &&
                         PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out PdfCore.PdfEmbeddedFontFamily? installed) &&
                         installed != null && pdfOptions.TryRegisterNamedFontFamily(installed)) named = installed.FamilyName;
                if (named != null) {
                    nativeFontMap.RegisterNamed(sourceFamily, named);
                    if (!string.Equals(NormalizeNativeFontFamily(selectedSourceFamily), NormalizeNativeFontFamily(named),
                            StringComparison.OrdinalIgnoreCase)) {
                        nativeFontMap.ReportFontSubstitution(pdfOptions, sourceFamily, null, named,
                            sourceFontEmbeddingAllowed: allowSystemFontEmbedding);
                    }
                    return true;
                }
                if (PdfCore.PdfStandardFontMapper.TryMapFontFamily(quoted, out PdfCore.PdfStandardFont standard) &&
                    PdfCore.PdfStandardFontMapper.IsStandardPdfFamilyEquivalent(quoted, standard) &&
                    (!pdfOptions.HasEmbeddedStandardFontFamily(standard) || EmbeddedFontSlotMatchesFamily(pdfOptions, standard, candidate))) {
                    nativeFontMap.Register(sourceFamily, standard);
                    if (!string.Equals(NormalizeNativeFontFamily(selectedSourceFamily), NormalizeNativeFontFamily(candidate),
                            StringComparison.OrdinalIgnoreCase)) {
                        nativeFontMap.ReportFontSubstitution(pdfOptions, sourceFamily, standard, candidate,
                            sourceFontEmbeddingAllowed: allowSystemFontEmbedding);
                    }
                    return true;
                }
            }
            return false;
        }

        internal static bool EmbeddedFontSlotMatchesFamily(PdfCore.PdfCreateOptions options, PdfCore.PdfStandardFont slot, string familyName) {
            return options.EmbeddedFontFamilySlotMatches(slot, familyName);
        }

        private static string? GetEmbeddedFontFamilyName(PdfCore.PdfCreateOptions options, PdfCore.PdfStandardFont slot) {
            PdfCore.PdfStandardFont normalizedSlot = PdfCore.PdfStandardFontMapper.GetFontFamily(slot);
            return options.GetEmbeddedFontFamilyName(normalizedSlot);
        }

    }
}
