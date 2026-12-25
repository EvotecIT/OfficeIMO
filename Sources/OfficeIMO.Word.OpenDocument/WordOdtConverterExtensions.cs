using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.OpenXml.Internal;
using System.Xml.Linq;
using System.Globalization;

namespace OfficeIMO.Word.OpenDocument;

/// <summary>Explicit conversions between OfficeIMO Word and native OpenDocument text models.</summary>
public static partial class WordOdtConverterExtensions {
    internal static OdfConversionResult<OdtDocument> ConvertToOdtWithEvidence(this WordDocument source,
        WordOdtExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.Word, () => ConvertToOdtWithEvidenceCore(source, options));

    private static OdfConversionResult<OdtDocument> ConvertToOdtWithEvidenceCore(WordDocument source, WordOdtExportOptions? options) {
        ArgumentNullException.ThrowIfNull(source);
        WordOdtExportOptions effective = WordOdtExportOptions.CreateEffective(options);
        using WordDocument? filled = source.CreateSnapshotWithPropertyFields();
        if (filled != null) source = filled;
        WordDocumentInfo snapshot = source.InspectForConversion();
        OdtDocument target = OdtDocument.Create();
        var report = new OdfConversionReport("DOCX", "ODT");

        int paragraphs = 0, headings = 0, lists = 0, tables = 0, hyperlinks = 0, images = 0, unsupportedImages = 0, bookmarks = 0;
        int nestedListLevels = 0;
        var notes = new NoteMappingStats(source);
        var imageValidationBudget = new OdfImageValidationBudget();
        IReadOnlyList<WordParagraphInfo> sourceParagraphs = EnumerateParagraphs(snapshot).ToList();
        IReadOnlyList<WordParagraphInfo> convertedHeaderFooterParagraphs = effective.IncludeHeadersAndFooters && snapshot.Sections.Count > 0
            ? EnumerateMappedHeaderFooterParagraphs(snapshot.Sections[0]).ToList()
            : Array.Empty<WordParagraphInfo>();
        IEnumerable<WordParagraphInfo> convertedParagraphs = sourceParagraphs.Concat(convertedHeaderFooterParagraphs);
        int paragraphFormatting = convertedParagraphs.Count(HasUnsupportedParagraphFormatting);
        int runFormatting = convertedParagraphs.SelectMany(paragraph => paragraph.Runs).Count(HasUnsupportedRunFormatting);
        int fieldResultFormatting = convertedParagraphs.SelectMany(paragraph => paragraph.InlineFields)
            .Count(field => field.HasFormattedResult && field.ResultText.Length > 0);
        List<WordTableInfo> convertedTables = snapshot.Sections.SelectMany(section => section.Elements).OfType<WordTableInfo>().ToList();
        if (effective.IncludeHeadersAndFooters && snapshot.Sections.Count > 0)
            convertedTables.AddRange(EnumerateMappedHeaderFooters(snapshot.Sections[0]).SelectMany(part => part?.Tables ?? Array.Empty<WordTableInfo>()));
        int tableFormatting = convertedTables.SelectMany(table => EnumerateNestedTables(table).Prepend(table)).Count(HasUnsupportedTableFormatting);
        int imageLayout = convertedParagraphs.SelectMany(paragraph => paragraph.Runs)
            .SelectMany(run => run.PositionedImages).Count(positioned =>
                !string.IsNullOrWhiteSpace(positioned.Image.AltText) || !string.IsNullOrWhiteSpace(positioned.Image.AltTextTitle) ||
                (!positioned.Image.IsInline && !string.IsNullOrWhiteSpace(positioned.Image.WrapText)));
        if (snapshot.Sections.Count > 0) ApplyWordPageLayout(snapshot.Sections[0], target.PageLayout);
        for (int sectionIndex = 0; sectionIndex < snapshot.Sections.Count; sectionIndex++) {
            WordSectionInfo section = snapshot.Sections[sectionIndex];
            notes.CurrentSectionIndex = sectionIndex;
            var openLists = new OdtNestedLists(target, report);
            foreach (WordBlockInfo block in section.Elements.OrderBy(item => item.Order)) {
                if (block is WordParagraphInfo paragraph) {
                    if (paragraph.IsListItem) {
                        OdtParagraph listParagraph = openLists.AddItem(paragraph, ref lists, ref nestedListLevels).Paragraphs[0];
                        CopyParagraph(paragraph, listParagraph, effective, imageValidationBudget, ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
                        paragraphs++;
                        continue;
                    }

                    openLists.Close();
                    int headingLevel = GetHeadingLevel(paragraph);
                    OdtParagraph converted = headingLevel > 0 ? target.AddHeading(string.Empty, headingLevel) : target.AddParagraph();
                    CopyParagraph(paragraph, converted, effective, imageValidationBudget, ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
                    if (headingLevel > 0) headings++; else paragraphs++;
                } else if (block is WordTableInfo table) {
                    openLists.Close();
                    ConvertTable(table, target, effective, imageValidationBudget, ref hyperlinks, ref images, ref unsupportedImages,
                        ref bookmarks, notes);
                    tables++;
                }
            }
        }

        int headerFooterBlocks = snapshot.Sections.Sum(CountHeaderFooterBlocks);
        if (effective.IncludeHeadersAndFooters && snapshot.Sections.Count > 0) {
            notes.CurrentSectionIndex = 0;
            WordSectionInfo first = snapshot.Sections[0];
            CopyHeaderFooter(first.DefaultHeader, target.PageLayout.Header, target, effective, imageValidationBudget, ref hyperlinks, ref images,
                ref unsupportedImages, ref bookmarks, notes);
            CopyHeaderFooter(first.DefaultFooter, target.PageLayout.Footer, target, effective, imageValidationBudget, ref hyperlinks, ref images,
                ref unsupportedImages, ref bookmarks, notes);
            if (first.DifferentFirstPage) {
                CopyHeaderFooter(first.FirstHeader, target.PageLayout.EnsureFirstHeader(), target, effective, imageValidationBudget,
                    ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
                CopyHeaderFooter(first.FirstFooter, target.PageLayout.EnsureFirstFooter(), target, effective, imageValidationBudget,
                    ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
            }
            if (first.DocumentOddEvenSettingEnabled) {
                CopyHeaderFooter(first.EvenHeader, target.PageLayout.EnsureLeftHeader(), target, effective, imageValidationBudget,
                    ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
                CopyHeaderFooter(first.EvenFooter, target.PageLayout.EnsureLeftFooter(), target, effective, imageValidationBudget,
                    ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
            }
            AddCount(report, "header-footer-tables", EnumerateMappedHeaderFooters(first).Sum(part => part?.Tables.Count ?? 0));
            int laterDefaultBlocks = snapshot.Sections.Skip(1).Sum(section =>
                (section.HasExplicitDefaultHeader ? Math.Max(1, section.DefaultHeader?.Elements.Count ?? 0) : 0) +
                (section.HasExplicitDefaultFooter ? Math.Max(1, section.DefaultFooter?.Elements.Count ?? 0) : 0));
            if (laterDefaultBlocks > 0) report.Add("section-headers-footers", OdfConversionMappingStatus.Skipped, laterDefaultBlocks,
                "Default header and footer content from later Word sections is omitted because ODT conversion emits one page layout.");
            int laterAlternate = snapshot.Sections.Skip(1).Sum(section =>
                (section.HasExplicitFirstHeader ? 1 : 0) + (section.HasExplicitFirstFooter ? 1 : 0) +
                (section.HasExplicitEvenHeader ? 1 : 0) + (section.HasExplicitEvenFooter ? 1 : 0) +
                (section.DifferentFirstPage && !section.HasExplicitFirstHeader && !section.HasExplicitFirstFooter ? 1 : 0));
            int inactiveAlternate = (first.DifferentFirstPage ? 0 : (first.HasExplicitFirstHeader ? 1 : 0) + (first.HasExplicitFirstFooter ? 1 : 0)) +
                (first.DocumentOddEvenSettingEnabled ? 0 : (first.HasExplicitEvenHeader ? 1 : 0) + (first.HasExplicitEvenFooter ? 1 : 0));
            if (laterAlternate + inactiveAlternate > 0) report.Add("alternate-headers-footers", OdfConversionMappingStatus.Unsupported,
                laterAlternate + inactiveAlternate, "Alternate header and footer parts or active first-page behavior outside the first-section mapping are omitted.");
        } else if (headerFooterBlocks > 0) {
            report.Add("headers-footers", OdfConversionMappingStatus.Skipped, headerFooterBlocks,
                "Header and footer content was omitted because IncludeHeadersAndFooters is disabled.");
        }

        int unsupportedPageNumberStarts = snapshot.Sections.Select((section, index) => (section, index))
            .Count(item => item.section.PageNumberStart is int start && (item.index > 0 || start != 1));
        if (unsupportedPageNumberStarts > 0) report.Add("page-numbering", OdfConversionMappingStatus.Unsupported,
            unsupportedPageNumberStarts, "Word section page-number restarts are not preserved by the one-layout ODT conversion.");

        AddCount(report, "paragraphs", paragraphs);
        AddCount(report, "headings", headings);
        AddCount(report, "lists", lists);
        AddCount(report, "tables", tables);
        AddCount(report, "nested-tables", convertedTables.Sum(table => EnumerateNestedTables(table).Count()));
        AddCount(report, "hyperlinks", hyperlinks);
        AddCount(report, "images", images);
        if (unsupportedImages > 0) report.Add("images", OdfConversionMappingStatus.Unsupported, unsupportedImages,
            "Word image parts using formats unsupported by OpenDocument were skipped.");
        AddCount(report, "bookmarks", bookmarks);
        int mappedFields = CountOdtFields(target);
        AddCount(report, "fields", mappedFields);
        int unmappedFields = Math.Max(0, source.InspectFields().Count - mappedFields);
        if (unmappedFields > 0) report.Add("fields", OdfConversionMappingStatus.Unsupported,
            unmappedFields, "Unsupported Word fields are flattened to visible cached text where available.");
        if (fieldResultFormatting > 0) report.Add("field-result-formatting", OdfConversionMappingStatus.Unsupported,
            fieldResultFormatting, "Direct formatting on cached Word field results is not retained when those results become ODT text.");
        if (snapshot.Sections.Count > 0) report.Add("page-layout", OdfConversionMappingStatus.Converted, 1);
        if (snapshot.Sections.Count > 1) report.Add("sections", OdfConversionMappingStatus.Approximated, snapshot.Sections.Count,
            "Section content is retained in order, but section-specific layout is collapsed to one ODT page layout.");
        if (paragraphFormatting > 0) report.Add("paragraph-formatting", OdfConversionMappingStatus.Approximated, paragraphFormatting,
            "Patterned shading, line spacing, borders, tab stops, bidirectional layout, and pagination controls outside the shared subset are flattened or omitted.");
        if (runFormatting > 0) report.Add("run-formatting", OdfConversionMappingStatus.Approximated, runFormatting,
            "Words-only or heavy underline variants and overlapping highlight/shading details are simplified because ODF has no exact equivalent.");
        if (tableFormatting > 0) report.Add("table-formatting", OdfConversionMappingStatus.Approximated, tableFormatting,
            "Table text and merges are retained; widths, borders, shading, styles, and repeated-header behavior are not fully mapped.");
        if (imageLayout > 0) report.Add("image-layout", OdfConversionMappingStatus.Approximated, imageLayout,
            "Image descriptions, titles, and advanced wrapping are not represented by the current ODT adapter.");
        int columnBreaks = convertedParagraphs.SelectMany(paragraph => paragraph.Runs)
            .Sum(run => run.NonTextBreaks?.Values.Count(kind => kind == WordBreakType.Column) ?? 0);
        if (columnBreaks > 0) report.Add("column-breaks", OdfConversionMappingStatus.Approximated, columnBreaks,
            "Word column breaks are retained as line breaks because the ODT paragraph projection does not preserve column flow.");
        CountWordNoteSettingsLoss(source, notes);
        AddNoteMappings(report, notes);
        if (nestedListLevels > 0) report.Add("list-levels", OdfConversionMappingStatus.Approximated, nestedListLevels,
            "Word list items that skip a level are nested one level below the item before them, and items deeper than ten levels stay at the tenth.");
        AddUnmappedWordFindings(source.InspectFeatures(), report, images, hyperlinks, bookmarks, CountEquations(convertedParagraphs), notes);
        return new OdfConversionResult<OdtDocument>(target, report).ApplyPolicy(effective.LossPolicy);
    }

    internal static OdfConversionResult<WordDocument> ConvertToWordWithEvidence(this OdtDocument source,
        OdtWordExportOptions? options = null, bool forRendering = false) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.OpenDocument, () => ConvertToWordWithEvidenceCore(source, options, forRendering));

    private static OdfConversionResult<WordDocument> ConvertToWordWithEvidenceCore(OdtDocument source, OdtWordExportOptions? options, bool forRendering) {
        ArgumentNullException.ThrowIfNull(source);
        OdtWordExportOptions effective = OdtWordExportOptions.CreateEffective(options);
        ValidateOdtTableExpansion(source, effective);
        WordDocument target = WordDocument.Create();
        var report = new OdfConversionReport("ODT", "DOCX");
        var notes = new NoteMappingStats {
            Images = new NoteMappingStats.ImageCopyBudget {
                Limit = effective.MaxTotalImageBytes
            },
            HasOdtDefaultNoteBodyFormatting = HasOdtDefaultNoteBodyFormatting(source),
            HasOdtDefaultNoteReferenceFormatting = HasOdtDefaultNoteReferenceFormatting(source)
        };
        var context = new OdtImportContext(source, effective, OdfTextCultureResolver.Resolve(source.Properties.Language), report, notes) { ForRendering = forRendering };
        int approximatedTextDecorations = CountNonSolidTextDecorations(source, effective);
        int unsupportedWritingModes = CountUnsupportedWritingModes(source, effective);
        OdtPageLayout sourcePageLayout = source.PageLayout;
        OdtHeaderFooter[] sourceHeaderFooters = EnumerateOdtHeaderFooters(sourcePageLayout).ToArray();
        int sourceImages = EnumerateStoryParagraphs(source, source.TextBody).Sum(paragraph => paragraph.Images.Count) +
            sourceHeaderFooters.Where(part => part.IsDisplayed && effective.IncludeHeadersAndFooters)
                .Sum(part => EnumerateStoryParagraphs(source, part.Element).Sum(paragraph => paragraph.Images.Count));
        OdtListConversionState.ReportUnsupportedItems(source, report);
        CopyBlocks(source.TextBody, OdtWordTarget.For(target), context);

        int unsupportedPageMeasurements = ApplyOdtPageLayout(sourcePageLayout, target.Sections[0]);
        context.UnsupportedMeasurements += unsupportedPageMeasurements;
        report.Add("page-layout", unsupportedPageMeasurements == 0
            ? OdfConversionMappingStatus.Converted
            : OdfConversionMappingStatus.Approximated, 1,
            unsupportedPageMeasurements == 0 ? null : "Relative or unreadable page measurements were replaced by defaults while absolute layout values were retained.");

        int displayedHeaderFooterBlocks = sourceHeaderFooters.Where(part => part.IsDisplayed).Sum(part => source.EnumerateStoryBlocks(part.Element).Count());
        int hiddenHeaderFooterBlocks = sourceHeaderFooters.Where(part => !part.IsDisplayed)
            .Sum(part => part.Paragraphs.Count + part.NonParagraphBlockCount);
        bool hasAlternateHeaderFooter = sourcePageLayout.FirstHeader != null || sourcePageLayout.FirstFooter != null ||
            sourcePageLayout.LeftHeader != null || sourcePageLayout.LeftFooter != null;
        int skippedFallbackImages = 0;
        if (effective.IncludeHeadersAndFooters && (displayedHeaderFooterBlocks > 0 || hiddenHeaderFooterBlocks > 0 || hasAlternateHeaderFooter)) {
            WordSection firstSection = target.Sections[0];
            // Create the default stories before the first-page and even-page variants.
            _ = firstSection.PageSetup.Header;
            if (sourcePageLayout.FirstHeader != null || sourcePageLayout.FirstFooter != null) {
                firstSection.PageSetup.DifferentFirstPage = true;
            }
            if (sourcePageLayout.LeftHeader != null || sourcePageLayout.LeftFooter != null) {
                firstSection.PageSetup.DifferentOddAndEvenPages = true;
            }
            foreach ((OdtHeaderFooter? story, OfficeHeaderFooterKind kind, bool isHeader) in
                EnumerateOdtHeaderFooterVariants(sourcePageLayout)) {
                OdtHeaderFooter? effectiveStory = story ?? ResolveOdtHeaderFooterFallback(sourcePageLayout, kind, isHeader);
                if (effectiveStory == null) continue;
                WordHeaderFooter destination = isHeader
                    ? firstSection.PageSetup.GetOrCreateHeader(kind)
                    : firstSection.PageSetup.GetOrCreateFooter(kind);
                if (!effectiveStory.IsDisplayed) continue;
                if (story == null) {
                    skippedFallbackImages += CopyOdtHeaderFooterFallback(effectiveStory, destination, context);
                } else {
                    CopyBlocks(effectiveStory.Element, OdtWordTarget.For(destination), context);
                }
            }
            AddCount(report, "headers-footers", displayedHeaderFooterBlocks);
            if (hiddenHeaderFooterBlocks > 0) report.Add("hidden-header-footer-content", OdfConversionMappingStatus.Skipped,
                hiddenHeaderFooterBlocks, "Header and footer content marked style:display='false' is omitted from the Word story.");
        } else if (!effective.IncludeHeadersAndFooters && (displayedHeaderFooterBlocks > 0 || hiddenHeaderFooterBlocks > 0 || hasAlternateHeaderFooter)) {
            report.Add("headers-footers", OdfConversionMappingStatus.Skipped,
                Math.Max(1, displayedHeaderFooterBlocks + hiddenHeaderFooterBlocks),
                "Header and footer content was omitted because IncludeHeadersAndFooters is disabled.");
        }

        AddCount(report, "paragraphs", context.Paragraphs);
        AddCount(report, "headings", context.Headings);
        if (context.ApproximatedHeadingLevels > 0) report.Add("heading-levels", OdfConversionMappingStatus.Approximated,
            context.ApproximatedHeadingLevels, "ODF outline level 10 was mapped to Word Heading9.");
        AddCount(report, "lists", context.Lists);
        AddCount(report, "tables", context.Tables);
        AddCount(report, "hyperlinks", context.Hyperlinks);
        AddCount(report, "images", context.Images);
        AddCount(report, "bookmarks", context.Bookmarks);
        AddCount(report, "fields", context.MappedFields);
        if (context.UnsupportedFields > 0) report.Add("fields", OdfConversionMappingStatus.Unsupported, context.UnsupportedFields,
            "ODT fields with format, adjustment, fixed-value, or other unsupported properties retain only displayed text.");
        CountOdtNoteConfigurationLoss(source, notes);
        AddNoteMappings(report, notes);
        if (context.ApproximatedRuns > 0) report.Add("inline-formatting", OdfConversionMappingStatus.Approximated, context.ApproximatedRuns,
            "Inline elements outside the typed ODT text, span, hyperlink, image, and bookmark syntax were flattened to text.");
        if (approximatedTextDecorations > 0) report.Add("text-decorations", OdfConversionMappingStatus.Approximated,
            approximatedTextDecorations, "Patterned ODF line-through and non-wave patterned double underline variants are simplified to Word's nearest native decoration.");
        if (context.ApproximatedFontFamilyLists > 0) report.Add("font-family-fallbacks", OdfConversionMappingStatus.Approximated,
            context.ApproximatedFontFamilyLists, "Word run properties retain the first ODF font family but cannot retain the authored fallback list.");
        if (context.UnsupportedFontFamilies > 0) report.Add("font-families", OdfConversionMappingStatus.Unsupported,
            context.UnsupportedFontFamilies,
            "Malformed ODF font-family syntax was omitted instead of being emitted as an invalid Word typeface name.");
        if (unsupportedWritingModes > 0) report.Add("writing-mode", OdfConversionMappingStatus.Unsupported,
            unsupportedWritingModes, "Vertical and page-relative ODF writing modes are not represented by the current Word paragraph surface.");
        if (context.ApproximatedBookmarkRanges > 0) report.Add("bookmark-ranges", OdfConversionMappingStatus.Approximated,
            context.ApproximatedBookmarkRanges, "ODT bookmark ranges were retained as collapsed Word bookmark targets at their start position.");
        int skippedImages = Math.Max(0, sourceImages - context.Images - context.ReplacedImages) + skippedFallbackImages;
        if (skippedImages > 0) report.Add("images", OdfConversionMappingStatus.Skipped, skippedImages,
            "Images were omitted because IncludeImages is disabled, the source bytes were unavailable, or MaxTotalImageBytes was reached.");
        if (context.UnsupportedMeasurements > 0) report.Add("relative-measurements", OdfConversionMappingStatus.Unsupported,
            context.UnsupportedMeasurements,
            "Relative or unsupported ODF lengths could not be projected to fixed Word point measurements and were omitted.");
        AddImportedContentMappings(context, sourceHeaderFooters);
        AddUnmappedOdfFindings(source, source.InspectFeatures(), context, pageLayouts: 1);
        int omittedLabels = WordDocumentTraversal.LimitConvertedListMarkers(target);
        if (omittedLabels > 0) report.Add("list-numbering", OdfConversionMappingStatus.Approximated, omittedLabels,
            "The remaining list items retain their text without numbering because the document reached the Word marker limit.");
        target = Normalize(target);
        return new OdfConversionResult<WordDocument>(target, report).ApplyPolicy(effective.LossPolicy);
    }

    private static void CopyParagraph(OdtParagraph source, WordParagraph target, OdtImportContext context,
        bool allowNotes = true) {
        OdtInlineLeaf[] leaves = FlattenOdtInlineNodes(source.InlineNodes).ToArray();
        OfficeTextCase?[] transforms = leaves.Select(leaf =>
            leaf.Span?.TextCase ?? leaf.StyleLink?.TextCase ?? source.TextCase).ToArray();
        string[] displayTexts = leaves.Select(leaf => ReadInlineText(leaf.Node, context)).ToArray();
        SeparateShapeText(leaves, displayTexts);
        KeepSpacesAroundObjects(leaves, displayTexts);
        for (int start = 0; start < transforms.Length;) {
            OfficeTextCase? transform = transforms[start];
            int end = start + 1;
            while (end < transforms.Length && transforms[end] == transform) end++;
            OfficeTextCase? textCase = transform switch {
                OfficeTextCase.Capitalize => OfficeTextCase.Capitalize,
                OfficeTextCase.Lowercase => OfficeTextCase.Lowercase,
                _ => null
            };
            if (textCase.HasValue) {
                IReadOnlyList<string> transformed = OfficeTextCaseTransformer.ApplySegments(
                    displayTexts.Skip(start).Take(end - start).ToArray(),
                    textCase.Value,
                    context.TextCaseCulture);
                for (int index = start; index < end; index++) {
                    displayTexts[index] = transformed[index - start];
                }
            }
            start = end;
        }
        bool hidden = source.HidesText || IsInHiddenSection(source.Element) || HasHiddenParagraphField(source.Element);
        bool hiddenContent = hidden;
        var comments = new List<XElement>();
        var convertedLinks = new HashSet<OdtHyperlink>();
        for (int nodeIndex = 0; nodeIndex < leaves.Length; nodeIndex++) {
            OdtInlineLeaf leaf = leaves[nodeIndex];
            OdtInlineNode node = leaf.Node;
            string displayText = displayTexts[nodeIndex];
            bool hiddenLeaf = hidden || leaf.Span?.HidesText == true || leaf.StyleLink?.HidesText == true || IsHiddenText(node.Element);
            OfficeXmlNode previous = hiddenLeaf ? target.Node().Children().Last() : default;
            if (node.Element != null) CollectComments(node.Element, comments);
            switch (node.Kind) {
                case OdtInlineNodeKind.Other when CopyOdtElement(node.Element!, target, context):
                    break;
                case OdtInlineNodeKind.Text:
                case OdtInlineNodeKind.Span:
                case OdtInlineNodeKind.Hyperlink:
                case OdtInlineNodeKind.Other:
                    WordParagraph? output = null;
                    OdtHyperlink? link = leaf.TargetLink;
                    XElement? ruby = node.Element?.Name == OdfNamespaces.Text + "ruby" ? node.Element : null;
                    if (ruby != null && (link != null || context.ForRendering)) {
                        string reading = ReadRubyText(ruby);
                        if (reading.Length > 0) displayText += " (" + reading + ")";
                        ruby = null;
                    }
                    if (link != null) {
                        if (OdfUriReference.TryDecodeFragment(link.Href, out string fragment)) {
                            output = target.AddBookmarkLink(displayText, fragment, new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                        } else if (!link.Href.StartsWith("#", StringComparison.Ordinal)
                            && Uri.TryCreate(link.Href, UriKind.RelativeOrAbsolute, out Uri? uri)) {
                            output = target.AddHyperlink(displayText, uri, new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                        }
                        if (output != null && convertedLinks.Add(link)) {
                            context.Hyperlinks++;
                            if (IsExternalOdfHref(link.Href)) context.ExternalHyperlinks++;
                        }
                        if (output == null) context.ApproximatedRuns++;
                    }
                    output ??= target.AddText(displayText);
                    if (leaf.Span != null) {
                        context.UnsupportedMeasurements += ApplyOdtSpanFormatting(leaf.Span, source, output,
                            ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                    } else if (leaf.StyleLink != null) {
                        context.UnsupportedMeasurements += ApplyOdtHyperlinkFormatting(leaf.StyleLink, source, output,
                            ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                    } else {
                        context.UnsupportedMeasurements += ApplyOdtParagraphTextFormatting(source, output,
                            ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                    }
                    if (ruby != null) AddRubyText(output, ruby);
                    else if (node.Kind == OdtInlineNodeKind.Other) context.ApproximatedRuns++;
                    break;
                case OdtInlineNodeKind.Image when CopyOdtEquation(node.Image!.Element, target, context):
                    context.ReplacedImages++;
                    break;
                case OdtInlineNodeKind.Image:
                    if (leaf.TargetLink != null) context.ApproximatedRuns++;
                    CopyOdtImage(node.Image!, target, context);
                    string imageText = ReadShownText(node.Image!.Element.Element(OdfNamespaces.Draw + "image")!, context);
                    if (imageText.Length > 0) {
                        target.AddText("\n" + imageText);
                        context.ApproximatedRuns++;
                    }
                    break;
                case OdtInlineNodeKind.Bookmark:
                    if (!string.IsNullOrWhiteSpace(node.Name)) {
                        target.AddBookmark(node.Name!);
                        context.Bookmarks++;
                    }
                    break;
                case OdtInlineNodeKind.BookmarkStart:
                    if (!string.IsNullOrWhiteSpace(node.Name)) {
                        target.AddBookmark(node.Name!);
                        context.Bookmarks++;
                        context.ApproximatedBookmarkRanges++;
                    }
                    break;
                case OdtInlineNodeKind.BookmarkEnd:
                    break;
                case OdtInlineNodeKind.Field:
                    OdtField field = node.Field!;
                    if (leaf.TargetLink == null && TryMapOdtField(field, out WordFieldType fieldType)) {
                        target.AddField(fieldType);
                        WordField wordField = target.Field!;
                        wordField.Text = displayText;
                        if (field.IsFixed) {
                            wordField.LockField = true;
                            wordField.UpdateField = false;
                        }
                        if (wordField.GetSimpleFieldResultRun() is WordParagraph result) {
                            if (leaf.Span != null) {
                                context.UnsupportedMeasurements += ApplyOdtSpanFormatting(leaf.Span, source, result,
                                    ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                            } else if (leaf.StyleLink != null) {
                                context.UnsupportedMeasurements += ApplyOdtHyperlinkFormatting(leaf.StyleLink, source, result,
                                    ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                            } else {
                                context.UnsupportedMeasurements += ApplyOdtParagraphTextFormatting(source, result,
                                    ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                            }
                        }
                        context.MappedFields++;
                        context.HandledFieldElements.Add(field.Element);
                        if (leaf.Span != null || leaf.StyleLink != null) context.ApproximatedRuns++;
                        if (transforms[nodeIndex] is OfficeTextCase.Lowercase or OfficeTextCase.Capitalize)
                            context.ApproximatedRuns++;
                    } else {
                        WordParagraph? result = null;
                        OdtHyperlink? fieldLink = leaf.TargetLink;
                        if (fieldLink != null) {
                            if (OdfUriReference.TryDecodeFragment(fieldLink.Href, out string fragment)) {
                                result = target.AddBookmarkLink(displayText, fragment, new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                            } else if (!fieldLink.Href.StartsWith("#", StringComparison.Ordinal)
                                && Uri.TryCreate(fieldLink.Href, UriKind.RelativeOrAbsolute, out Uri? uri)) {
                                result = target.AddHyperlink(displayText, uri, new WordHyperlinkOptions { ApplyStyle = true }).Paragraph;
                            }
                            if (result != null && convertedLinks.Add(fieldLink)) {
                                context.Hyperlinks++;
                                if (IsExternalOdfHref(fieldLink.Href)) context.ExternalHyperlinks++;
                            }
                            if (result == null) context.ApproximatedRuns++;
                        }
                        result ??= target.AddText(displayText);
                        if (leaf.Span != null) {
                            context.UnsupportedMeasurements += ApplyOdtSpanFormatting(leaf.Span, source, result,
                                ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                        } else if (leaf.StyleLink != null) {
                            context.UnsupportedMeasurements += ApplyOdtHyperlinkFormatting(leaf.StyleLink, source, result,
                                ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                        } else {
                            context.UnsupportedMeasurements += ApplyOdtParagraphTextFormatting(source, result,
                                ref context.ApproximatedFontFamilyLists, ref context.UnsupportedFontFamilies);
                        }
                        context.UnsupportedFields++;
                        context.HandledFieldElements.Add(field.Element);
                    }
                    break;
                case OdtInlineNodeKind.Note:
                    if (allowNotes) {
                        if (leaf.Span?.StyleName != null || leaf.StyleLink != null || leaf.TargetLink != null ||
                            HasOdtParagraphNoteReferenceFormatting(source) ||
                            context.Notes.HasOdtDefaultNoteReferenceFormatting)
                            context.Notes.ApproximatedReferenceFormatting++;
                        CopyOdtNote(node.Note!, target, context);
                    }
                    else CountUnsupportedHeaderFooterNote(context.Notes);
                    break;
            }
            if (hiddenLeaf) {
                HideContentAfter(target.Node(), previous, context.ForRendering);
                hiddenContent = true;
            }
        }

        if (allowNotes) foreach (XElement comment in comments) CopyOdtComment(comment, target, context);
        if (hiddenContent) HideEmptyParagraphMark(target, hidden);
        target.PageBreakBefore = source.PageBreakBefore;
        context.UnsupportedMeasurements += ApplyOdtParagraphFormatting(source, target);
    }

    private readonly record struct OdtInlineLeaf(OdtInlineNode Node, OdtSpan? Span,
        OdtHyperlink? StyleLink, OdtHyperlink? TargetLink);

    private static IEnumerable<OdtInlineLeaf> FlattenOdtInlineNodes(
        IReadOnlyList<OdtInlineNode> nodes, OdtSpan? span = null,
        OdtHyperlink? styleLink = null, OdtHyperlink? targetLink = null) {
        foreach (OdtInlineNode node in nodes) {
            if (node.Kind == OdtInlineNodeKind.Span) {
                OdtSpan? styledSpan = node.Span?.StyleName != null ? node.Span : span;
                if (node.Children.Count == 0) yield return new OdtInlineLeaf(node, styledSpan, null, targetLink);
                else foreach (OdtInlineLeaf child in FlattenOdtInlineNodes(node.Children, styledSpan, null, targetLink))
                    yield return child;
            } else if (node.Kind == OdtInlineNodeKind.Hyperlink) {
                if (node.Children.Count == 0) yield return new OdtInlineLeaf(node, null, node.Hyperlink, node.Hyperlink);
                else foreach (OdtInlineLeaf child in FlattenOdtInlineNodes(node.Children, null, node.Hyperlink, node.Hyperlink))
                    yield return child;
            } else {
                yield return new OdtInlineLeaf(node, span, styleLink, targetLink);
            }
        }
    }

    private static void ApplyWordRunFormatting(WordRunInfo source, OdtSpan target) =>
        ApplyWordRunFormatting(source, target.EnsureStyle());

    private static void ApplyWordRunFormatting(WordRunInfo source, OdtHyperlink target) =>
        ApplyWordRunFormatting(source, target.EnsureStyle());

    private static void ApplyWordRunFormatting(WordRunInfo source, OdfStyle target) {
        target.Bold = source.Bold ? true : (bool?)null;
        target.Italic = source.Italic ? true : (bool?)null;
        target.Underline = source.Underline ? true : (bool?)null;
        target.Strikethrough = source.Strikethrough ? true : (bool?)null;
        ApplyWordDecoration(source, target);
        if (source.FontSize.HasValue) target.FontSize = source.FontSize.Value;
        if (!string.IsNullOrWhiteSpace(source.FontFamily)) target.FontFamily = source.FontFamily;
        if (OdfColor.TryParse(source.ResolvedColor?.ToRgbHex(), out OdfColor color)) target.Color = color;
        if (OdfColor.TryParse(source.BackgroundColor?.ToRgbHex(), out OdfColor shading)) target.TextBackgroundColor = shading;
        else if (TryMapWordHighlight(source.Highlight?.ToString(), out OdfColor highlight)) target.TextBackgroundColor = highlight;
    }

    private static bool TryMapWordAlignment(WordParagraphInfo paragraph, out string alignment) {
        alignment = paragraph.JustificationVariant != null ? string.Empty : paragraph.Alignment switch {
            OfficeAlignment.Left => "left",
            OfficeAlignment.Start => "start",
            OfficeAlignment.Center => "center",
            OfficeAlignment.Right => "right",
            OfficeAlignment.End => "end",
            OfficeAlignment.Justify => "justify",
            _ => string.Empty
        };
        return alignment.Length > 0;
    }

    private static void ApplyWordDecoration(WordRunInfo source, OdfStyle target) {
        (target.NativeUnderlineStyle, target.NativeUnderlineType) = MapWordUnderline(source.UnderlineStyle is { } underline ? WordTextFormattingMaps.ToWord(underline) : null);
        target.NativeLineThroughStyle = source.Strikethrough ? OdfTextDecorationStyle.Solid : OdfTextDecorationStyle.None;
        target.NativeLineThroughType = source.StrikethroughStyle == OfficeTextDecorationStyle.Double ? OdfTextDecorationType.Double : source.Strikethrough ? OdfTextDecorationType.Single : OdfTextDecorationType.None;
        target.Baseline = source.Baseline;
        target.TextCase = source.Capitalization == OfficeCapitalization.AllCaps
            ? OfficeTextCase.Uppercase
            : OfficeTextCase.None;
        target.SmallCaps = source.Capitalization == OfficeCapitalization.SmallCaps ? true : (bool?)null;
    }

    private static (OdfTextDecorationStyle? Style, OdfTextDecorationType? Type) MapWordUnderline(WordUnderlineStyle? style) => style switch {
        null or WordUnderlineStyle.None => (OdfTextDecorationStyle.None, OdfTextDecorationType.None),
        WordUnderlineStyle.Double => (OdfTextDecorationStyle.Solid, OdfTextDecorationType.Double),
        WordUnderlineStyle.WavyDouble => (OdfTextDecorationStyle.Wave, OdfTextDecorationType.Double),
        WordUnderlineStyle.Dotted or WordUnderlineStyle.DottedHeavy => (OdfTextDecorationStyle.Dotted, OdfTextDecorationType.Single),
        WordUnderlineStyle.Dash or WordUnderlineStyle.DashedHeavy => (OdfTextDecorationStyle.Dash, OdfTextDecorationType.Single),
        WordUnderlineStyle.DashLong or WordUnderlineStyle.DashLongHeavy => (OdfTextDecorationStyle.LongDash, OdfTextDecorationType.Single),
        WordUnderlineStyle.DotDash or WordUnderlineStyle.DashDotHeavy => (OdfTextDecorationStyle.DotDash, OdfTextDecorationType.Single),
        WordUnderlineStyle.DotDotDash or WordUnderlineStyle.DashDotDotHeavy => (OdfTextDecorationStyle.DotDotDash, OdfTextDecorationType.Single),
        WordUnderlineStyle.Wave or WordUnderlineStyle.WavyHeavy => (OdfTextDecorationStyle.Wave, OdfTextDecorationType.Single),
        _ => (OdfTextDecorationStyle.Solid, OdfTextDecorationType.Single)
    };

    private static bool TryMapWordHighlight(string? value, out OdfColor color) {
        string? hex;
        switch (value?.ToLowerInvariant()) {
            case "black": hex = "#000000"; break;
            case "blue": hex = "#0000FF"; break;
            case "cyan": hex = "#00FFFF"; break;
            case "green": hex = "#00FF00"; break;
            case "magenta": hex = "#FF00FF"; break;
            case "red": hex = "#FF0000"; break;
            case "yellow": hex = "#FFFF00"; break;
            case "white": hex = "#FFFFFF"; break;
            case "darkblue": hex = "#000080"; break;
            case "darkcyan": hex = "#008080"; break;
            case "darkgreen": hex = "#008000"; break;
            case "darkmagenta": hex = "#800080"; break;
            case "darkred": hex = "#800000"; break;
            case "darkyellow": hex = "#808000"; break;
            case "darkgray": hex = "#808080"; break;
            case "lightgray": hex = "#C0C0C0"; break;
            default: color = default; return false;
        }
        color = OdfColor.Parse(hex);
        return true;
    }

    private static bool TryMapOdfHighlight(OdfColor value, out WordHighlightColor highlight) {
        switch (value.ToString().ToUpperInvariant()) {
            case "#000000": highlight = WordHighlightColor.Black; return true;
            case "#0000FF": highlight = WordHighlightColor.Blue; return true;
            case "#00FFFF": highlight = WordHighlightColor.Cyan; return true;
            case "#00FF00": highlight = WordHighlightColor.Green; return true;
            case "#FF00FF": highlight = WordHighlightColor.Magenta; return true;
            case "#FF0000": highlight = WordHighlightColor.Red; return true;
            case "#FFFF00": highlight = WordHighlightColor.Yellow; return true;
            case "#FFFFFF": highlight = WordHighlightColor.White; return true;
            case "#000080": highlight = WordHighlightColor.DarkBlue; return true;
            case "#008080": highlight = WordHighlightColor.DarkCyan; return true;
            case "#008000": highlight = WordHighlightColor.DarkGreen; return true;
            case "#800080": highlight = WordHighlightColor.DarkMagenta; return true;
            case "#800000": highlight = WordHighlightColor.DarkRed; return true;
            case "#808000": highlight = WordHighlightColor.DarkYellow; return true;
            case "#808080": highlight = WordHighlightColor.DarkGray; return true;
            case "#C0C0C0": highlight = WordHighlightColor.LightGray; return true;
            default: highlight = default; return false;
        }
    }

    private static void CopyHeaderFooter(WordHeaderFooterInfo? source, OdtHeaderFooter target, OdtDocument targetDocument,
        WordOdtExportOptions options, OdfImageValidationBudget imageValidationBudget,
        ref int hyperlinks, ref int images, ref int unsupportedImages,
        ref int bookmarks, NoteMappingStats notes) {
        if (source == null) return;
        foreach (WordBlockInfo block in source.Elements) {
            if (block is WordTableInfo table) {
                ConvertTable(table, targetDocument, options, imageValidationBudget, ref hyperlinks, ref images, ref unsupportedImages,
                    ref bookmarks, notes, target.Element);
                continue;
            }
            var paragraph = (WordParagraphInfo)block;
            int headingLevel = GetHeadingLevel(paragraph);
            OdtParagraph converted = headingLevel > 0 ? target.AddHeading(string.Empty, headingLevel) : target.AddParagraph();
            CopyParagraph(paragraph, converted, options, imageValidationBudget, ref hyperlinks, ref images, ref unsupportedImages,
                ref bookmarks, notes);
        }
    }

    private static int GetHeadingLevel(WordParagraphInfo paragraph) {
        // Inspection names built-in styles by their English identifier, also for localized identifiers such as
        // Titre1; a style name can also be the built-in name itself.
        string? builtInId = WordBuiltInStyleNames.IsBuiltInId(paragraph.StyleName) ? paragraph.StyleName
            : WordBuiltInStyleNames.GetId(paragraph.StyleName) ??
              (WordBuiltInStyleNames.IsBuiltInId(paragraph.StyleId) ? paragraph.StyleId : null);
        return WordBuiltInStyleNames.GetHeadingLevel(builtInId);
    }

    private static WordParagraphStyle HeadingStyle(int level) {
        switch (Math.Max(1, Math.Min(9, level))) {
            case 1: return WordParagraphStyle.Heading1;
            case 2: return WordParagraphStyle.Heading2;
            case 3: return WordParagraphStyle.Heading3;
            case 4: return WordParagraphStyle.Heading4;
            case 5: return WordParagraphStyle.Heading5;
            case 6: return WordParagraphStyle.Heading6;
            case 7: return WordParagraphStyle.Heading7;
            case 8: return WordParagraphStyle.Heading8;
            default: return WordParagraphStyle.Heading9;
        }
    }

    private static void AddCount(OdfConversionReport report, string feature, int count) {
        if (count > 0) report.Add(feature, OdfConversionMappingStatus.Converted, count);
    }

    private static IEnumerable<WordParagraphInfo> EnumerateParagraphs(WordDocumentInfo snapshot) {
        foreach (WordSectionInfo section in snapshot.Sections) {
            foreach (WordBlockInfo block in section.Elements) {
                if (block is WordParagraphInfo paragraph) yield return paragraph;
                else if (block is WordTableInfo table) {
                    foreach (WordParagraphInfo nested in EnumerateTableParagraphs(table)) yield return nested;
                }
            }
        }
    }

    private static IEnumerable<WordHeaderFooterInfo?> EnumerateMappedHeaderFooters(WordSectionInfo section) =>
        new[] { section.DefaultHeader, section.DefaultFooter }
            .Concat(section.DifferentFirstPage
                ? new[] { section.FirstHeader, section.FirstFooter }
                : Array.Empty<WordHeaderFooterInfo?>())
            .Concat(section.DocumentOddEvenSettingEnabled
                ? new[] { section.EvenHeader, section.EvenFooter }
                : Array.Empty<WordHeaderFooterInfo?>());

    private static IEnumerable<WordParagraphInfo> EnumerateMappedHeaderFooterParagraphs(WordSectionInfo section) =>
        EnumerateMappedHeaderFooters(section)
            .Where(item => item != null)
            .SelectMany(item => item!.Elements)
            .SelectMany(block => block is WordTableInfo table ? EnumerateTableParagraphs(table) : new[] { (WordParagraphInfo)block });

    private static bool HasUnsupportedParagraphFormatting(WordParagraphInfo paragraph) =>
        (paragraph.Alignment != null && !TryMapWordAlignment(paragraph, out _)) ||
        HasUnsupportedWordLineHeight(paragraph) ||
        (paragraph.ShadingPattern.HasValue && paragraph.ShadingPattern.Value != WordShadingPattern.Nil &&
            paragraph.ShadingPattern.Value != WordShadingPattern.Clear) ||
        paragraph.LeftBorder != null || paragraph.RightBorder != null || paragraph.TopBorder != null || paragraph.BottomBorder != null ||
        paragraph.KeepWithNext || paragraph.KeepLinesTogether || paragraph.AvoidWidowAndOrphan || paragraph.TabStops.Count > 0;

    private static bool HasUnsupportedWordLineHeight(WordParagraphInfo paragraph) {
        if (!paragraph.LineSpacingValue.HasValue && paragraph.LineSpacingRule == null) return false;
        return !TryMapWordLineSpacing(paragraph, out _);
    }

    private static bool HasUnsupportedRunFormatting(WordRunInfo run) =>
        run.UnderlineStyle is OfficeTextDecorationStyle.Words or OfficeTextDecorationStyle.Thick or
            OfficeTextDecorationStyle.DottedHeavy or OfficeTextDecorationStyle.DashedHeavy or
            OfficeTextDecorationStyle.DashedLongHeavy or OfficeTextDecorationStyle.DotDashHeavy or
            OfficeTextDecorationStyle.DotDotDashHeavy or OfficeTextDecorationStyle.WavyHeavy ||
        (run.RunShadingPattern.HasValue && run.RunShadingPattern.Value != WordShadingPattern.Nil &&
            run.RunShadingPattern.Value != WordShadingPattern.Clear) ||
        (!string.IsNullOrWhiteSpace(run.BackgroundColor?.ToRgbHex()) && run.Highlight != null);

    private static bool HasUnsupportedTableFormatting(WordTableInfo table) => table.StyleName != null ||
        table.Description != null || table.RepeatHeaderRow || table.ColumnWidths.Count > 0 ||
        table.Rows.SelectMany(row => row.Cells).Any(cell => cell.FillColor?.ToRgbHex() != null || cell.LeftBorder != null ||
            cell.RightBorder != null || cell.TopBorder != null || cell.BottomBorder != null);

    private static int CountHeaderFooterBlocks(WordSectionInfo section) =>
        CountBlocks(section.DefaultHeader, section.Index == 0 || section.HasExplicitDefaultHeader) +
        CountBlocks(section.DefaultFooter, section.Index == 0 || section.HasExplicitDefaultFooter) +
        CountBlocks(section.FirstHeader, section.Index == 0 || section.HasExplicitFirstHeader) +
        CountBlocks(section.FirstFooter, section.Index == 0 || section.HasExplicitFirstFooter) +
        CountBlocks(section.EvenHeader, section.Index == 0 || section.HasExplicitEvenHeader) +
        CountBlocks(section.EvenFooter, section.Index == 0 || section.HasExplicitEvenFooter);

    private static int CountBlocks(WordHeaderFooterInfo? part, bool authoredHere) =>
        authoredHere ? part?.Elements.Count ?? 0 : 0;

    private static void ApplyWordPageLayout(WordSectionInfo source, OdtPageLayout target) {
        if (source.PageWidth.HasValue) target.Width = source.PageWidth.Value;
        if (source.PageHeight.HasValue) target.Height = source.PageHeight.Value;
        if (source.MarginTop.HasValue) target.MarginTop = source.MarginTop.Value;
        if (source.MarginBottom.HasValue) target.MarginBottom = source.MarginBottom.Value;
        if (source.MarginLeft.HasValue) target.MarginLeft = source.MarginLeft.Value;
        if (source.MarginRight.HasValue) target.MarginRight = source.MarginRight.Value;
    }

    private static int ApplyOdtPageLayout(OdtPageLayout source, WordSection target) {
        int unsupported = source.CountUnreadableLengths();
        if (TryPoints(source.Width, out double width) && width >= 0D) target.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(width * 20D))) / 20D); else unsupported++;
        if (TryPoints(source.Height, out double height) && height >= 0D) target.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(height * 20D))) / 20D); else unsupported++;
        if (TryPoints(source.MarginTop, out double top)) target.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points((checked((int)Math.Round(top * 20D))) / 20D); else unsupported++;
        if (TryPoints(source.MarginBottom, out double bottom)) target.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points((checked((int)Math.Round(bottom * 20D))) / 20D); else unsupported++;
        if (TryPoints(source.MarginLeft, out double left) && left >= 0D) target.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(left * 20D))) / 20D); else unsupported++;
        if (TryPoints(source.MarginRight, out double right) && right >= 0D) target.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(right * 20D))) / 20D); else unsupported++;
        return unsupported;
    }

    private static OfficeLength? ReadImageSize(OdfLength value) =>
        value.TryToPoints(out double points) && points > 0D ? OfficeIMO.OfficeLength.Points(points) : null;

    private static bool TryPoints(OfficeIMO.OfficeLength length, out double points) {
        points = length.ToPoints();
        return Math.Abs(points) <= int.MaxValue / 20D;
    }

    private static void AddUnmappedWordFindings(WordFeatureReport features, OdfConversionReport report,
        int images, int hyperlinks, int bookmarks, int equations, NoteMappingStats notes) {
        var structural = new HashSet<string>(StringComparer.Ordinal) { "Paragraphs", "Tables", "Sections", "Fields" };
        foreach (WordFeatureFinding finding in features.Features.Where(item => item.Count > 0 && !structural.Contains(item.Name))) {
            if (finding.Name == "Equations" && equations > 0) {
                report.Add("equations", OdfConversionMappingStatus.Approximated, equations, "Word equations are written as text on one line.");
            }
            int handled = finding.Name == "Images" ? images : finding.Name == "External hyperlinks" ? hyperlinks :
                finding.Name == "Bookmarks" ? bookmarks : finding.Name == "Equations" ? equations : finding.Name == "Footnotes" ?
                    notes.SeenWordFootnotes + notes.UnreferencedFootnoteDefinitions :
                finding.Name == "Endnotes" ? notes.SeenWordEndnotes + notes.UnreferencedEndnoteDefinitions : 0;
            int remaining = Math.Max(0, finding.Count - handled);
            if (remaining > 0) report.Add("source-" + Slug(finding.Name), OdfConversionMappingStatus.Unsupported, remaining, finding.Note);
        }
    }

    private static int CountEquations(IEnumerable<WordParagraphInfo> paragraphs) => paragraphs.SelectMany(paragraph => paragraph.RunsWithFieldResults)
        .Sum(run => run.EquationCount + CountEquations(run.Footnote?.Paragraphs ?? Array.Empty<WordParagraphInfo>())
            + CountEquations(run.Endnote?.Paragraphs ?? Array.Empty<WordParagraphInfo>()));

    private static void AddUnmappedOdfFindings(OdtDocument source, OdfFeatureReport features, OdtImportContext context, int pageLayouts) {
        OdfConversionReport report = context.Report;
        var handledFieldsByDocument = new Dictionary<System.Xml.Linq.XDocument, List<System.Xml.Linq.XElement>>();
        foreach (System.Xml.Linq.XElement element in context.HandledFieldElements.Select(OdtDocument.SourceOf)) {
            if (element.Document is not System.Xml.Linq.XDocument document) continue;
            if (!handledFieldsByDocument.TryGetValue(document, out List<System.Xml.Linq.XElement>? fields))
                handledFieldsByDocument.Add(document, fields = new List<System.Xml.Linq.XElement>());
            fields.Add(element);
        }
        var handledFieldCountsByPart = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (OdfFeatureDiagnostic diagnostic in features.Diagnostics) {
            report.Add("source-inspection", OdfConversionMappingStatus.Unsupported, 1,
                diagnostic.Code + " in " + diagnostic.PartPath + ": " + diagnostic.Message);
        }
        var remainingByFeature = new Dictionary<string, int>(StringComparer.Ordinal) {
            ["external-links"] = context.ExternalHyperlinks, ["text-bookmarks"] = context.Bookmarks, ["master-pages"] = pageLayouts,
            ["text-notes"] = context.Notes.SeenOdtNotes, ["annotations"] = context.CommentElements.Count, ["embedded-objects"] = context.EquationObjects.Count,
            ["text-tables-of-content"] = context.TablesOfContents
        };
        foreach (OdfFeatureFinding finding in features.Findings) {
            if (finding.Name == "text-fields" && finding.Support == OdfFeatureSupport.Editable) continue;
            int handled = 0;
            if (finding.Name == "text-fields" && finding.Support == OdfFeatureSupport.Inspected &&
                finding.PartPath is string partPath && source.Package.ContainsEntry(partPath)) {
                if (!handledFieldCountsByPart.TryGetValue(partPath, out handled)) {
                    System.Xml.Linq.XDocument part = source.Package.GetXml(partPath);
                    handled = handledFieldsByDocument.TryGetValue(part, out List<System.Xml.Linq.XElement>? fields)
                        ? fields.Count(element => !(OdtField.IsBasicElement(element) &&
                            OdfFeatureInspector.IsEditableOdtField(source.Package.Kind, partPath, element))) : 0;
                    handledFieldCountsByPart.Add(partPath, handled);
                }
            } else if (remainingByFeature.TryGetValue(finding.Name, out int available)) {
                handled = Math.Min(available, finding.Count);
                remainingByFeature[finding.Name] = available - handled;
            }
            int remaining = Math.Max(0, finding.Count - handled);
            if (remaining > 0) report.Add("source-" + finding.Name, OdfConversionMappingStatus.Unsupported, remaining,
                "The source feature is not represented by the DOCX conversion surface.");
        }
    }

    private static string Slug(string value) => new string(value.ToLowerInvariant().Select(character =>
        char.IsLetterOrDigit(character) ? character : '-').ToArray()).Trim('-');

    private static bool IsExternalOdfHref(string href) =>
        !string.IsNullOrWhiteSpace(href) && !href.StartsWith("#", StringComparison.Ordinal)
        && (href.StartsWith("//", StringComparison.Ordinal) || Uri.TryCreate(href, UriKind.Absolute, out _));

    private static WordDocument Normalize(WordDocument document) {
        byte[] bytes;
        try {
            using var stream = new MemoryStream();
            document.Save(stream);
            bytes = stream.ToArray();
        } finally {
            document.Dispose();
        }

        using var detachedSource = new MemoryStream(bytes, writable: false);
        return WordDocument.Load(detachedSource);
    }
}
