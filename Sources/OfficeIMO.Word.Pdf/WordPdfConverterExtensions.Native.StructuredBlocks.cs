using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private const int MaximumNativeStructuredDocumentTagDepth = 128;
        private const int MaximumNativeTableNestingDepth = 128;

        [ThreadStatic]
        private static int _nativeStructuredDocumentTagDepth;

        private static void RenderNativeCoverPage(INativePdfFlow pdf, WordCoverPage coverPage, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyList<NativeTableOfContentsEntry> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            OfficeXmlNode block = coverPage.SdtBlockNode();
            bool renderedCanvas = TryRenderNativeCoverPageCanvas(pdf, coverPage.Document, block, activeSection, options);
            RenderNativeStructuredBlockContent(pdf, coverPage.Document, block, activeSection, getMarker, footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth, skipCanvasOnlyVmlParagraphs: renderedCanvas, nativeDefaults, nativeFontMap);

            if (HasNativeStructuredBlockContentAfter(block)) {
                pdf.PageBreak();
            }
        }

        private static void RenderNativeStructuredDocumentTag(INativePdfFlow pdf, WordStructuredDocumentTag structuredDocumentTag, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyList<NativeTableOfContentsEntry> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            if (_nativeStructuredDocumentTagDepth >= MaximumNativeStructuredDocumentTagDepth) {
                throw new InvalidDataException(
                    $"Structured document tag nesting exceeds the supported limit of {MaximumNativeStructuredDocumentTagDepth} levels.");
            }

            _nativeStructuredDocumentTagDepth++;
            try {
                RenderNativeStructuredBlockContent(pdf, structuredDocumentTag.Document, structuredDocumentTag.SdtBlockNode(), activeSection, getMarker, footnoteNumbersById, options, tableOfContentsEntries, headingDestinations, contentWidth, skipCanvasOnlyVmlParagraphs: false, nativeDefaults, nativeFontMap);
            } finally {
                _nativeStructuredDocumentTagDepth--;
            }
        }

        private static void RenderNativeStructuredBlockContent(INativePdfFlow pdf, WordDocument document, OfficeXmlNode sdtBlock, WordSection activeSection, Func<WordParagraph, (int Level, string Marker)?> getMarker, NativeNoteNumbering footnoteNumbersById, WordPdfExportOptions? options, IReadOnlyList<NativeTableOfContentsEntry> tableOfContentsEntries, IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations, double? contentWidth, bool skipCanvasOnlyVmlParagraphs, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            if (TryGetNativeStructuredBlockPropertyValue(document, sdtBlock, out string? propertyValue)) {
                pdf.Paragraph(builder => builder.AddText(propertyValue!));
                return;
            }

            IReadOnlyList<WordElement> elements = CollapseNativeParagraphElements(GetNativeStructuredBlockElements(document, sdtBlock, skipCanvasOnlyVmlParagraphs));
            int rejectedJoinUntil = -1;
            for (int i = 0; i < elements.Count; i++) {
                WordElement element = elements[i];
                if (element is WordFootnote) {
                    continue;
                }

                if (TryRenderNativeParagraphFrame(pdf, elements, ref i, getMarker, footnoteNumbersById, options, contentWidth,
                    nativeDefaults, nativeFontMap, headingDestinations)) continue;

                if (TryRenderNativeJoinedParagraphs(pdf, elements, ref i, ref rejectedJoinUntil, getMarker,
                    footnoteNumbersById, options, nativeDefaults, nativeFontMap)) continue;

                RenderNativeElement(
                    pdf,
                    element,
                    activeSection,
                    getMarker,
                    GetNativeStructuredBlockFootnoteNumbersForElement(elements, i, footnoteNumbersById),
                    footnoteNumbersById,
                    options,
                    tableOfContentsEntries,
                    headingDestinations,
                    contentWidth,
                    nativeDefaults,
                    nativeFontMap,
                    nextElement: GetNextNativeRenderableElement(elements, i));
            }
        }

        private static IReadOnlyList<WordElement> GetNativeStructuredBlockElements(WordDocument document, OfficeXmlNode sdtBlock, bool skipCanvasOnlyVmlParagraphs = false) =>
            WordConverterNodes.GetBlockContentElements(document, sdtBlock,
                skipCanvasOnlyVmlParagraphs ? static paragraph => !IsNativeCanvasOnlyVmlParagraph(paragraph) : null);

        private static IEnumerable<WordTable> EnumerateNativeTableTree(WordTable root) {
            var pending = new Stack<(WordTable Table, int Depth)>();
            pending.Push((root, 0));
            while (pending.Count > 0) {
                (WordTable table, int depth) = pending.Pop();
                EnsureNativeTableDepth(depth);
                yield return table;

                IReadOnlyList<WordTableRow> rows = table.Rows;
                for (int rowIndex = rows.Count - 1; rowIndex >= 0; rowIndex--) {
                    IReadOnlyList<WordTableCell> cells = rows[rowIndex].Cells;
                    for (int cellIndex = cells.Count - 1; cellIndex >= 0; cellIndex--) {
                        List<WordTable> nestedTables = EnumerateNativeTableCellElements(cells[cellIndex])
                            .OfType<WordTable>()
                            .ToList();
                        for (int nestedIndex = nestedTables.Count - 1; nestedIndex >= 0; nestedIndex--) {
                            pending.Push((nestedTables[nestedIndex], depth + 1));
                        }
                    }
                }
            }
        }

        private static void EnsureNativeTableDepth(int depth) {
            if (depth >= MaximumNativeTableNestingDepth) {
                throw new InvalidDataException(
                    $"Table nesting exceeds the supported limit of {MaximumNativeTableNestingDepth} levels.");
            }
        }

        private static IReadOnlyList<int> GetNativeStructuredBlockFootnoteNumbersForElement(IReadOnlyList<WordElement> elements, int index, NativeNoteNumbering footnoteNumbersById) {
            var seenKeys = new HashSet<NativeNoteKey>();
            var numbers = GetNativeFootnoteNumbersForElement(elements, index, footnoteNumbersById, seenKeys).ToList();
            var leadingKeys = new List<NativeNoteKey>();
            int previousIndex = index - 1;
            while (previousIndex >= 0 && (elements[previousIndex] is WordFootnote || elements[previousIndex] is WordEndnote)) {
                NativeNoteKey? key = GetNativeNoteKey(elements[previousIndex]);
                if (key.HasValue) leadingKeys.Add(key.Value);

                previousIndex--;
            }

            if (previousIndex < 0) {
                foreach (NativeNoteKey key in leadingKeys) {
                    if (footnoteNumbersById.TryGetValue(key, out int number) && seenKeys.Add(key)) numbers.Add(number);
                }
            }

            return numbers;
        }

        private static bool IsNativeCanvasOnlyVmlParagraph(OfficeXmlNode paragraph) {
            if (!HasNativeVmlCoverDrawing(paragraph)) {
                return false;
            }

            foreach (OfficeXmlNode text in paragraph.DescendantElements(WordXml.W, "t")) {
                if (string.IsNullOrWhiteSpace(text.InnerText)) {
                    continue;
                }

                bool insideTextBox = text.Ancestors().Any(ancestor =>
                    ancestor.NamespaceUri == "urn:schemas-microsoft-com:vml" ||
                    ancestor.LocalName == "txbxContent");
                if (!insideTextBox) {
                    return false;
                }
            }

            return true;
        }

        private static bool TryGetNativeStructuredBlockPropertyValue(WordDocument document, OfficeXmlNode sdtBlock, out string? value) {
            value = null;
            OfficeXmlNode properties = sdtBlock.WChild("sdtPr");
            if (properties.IsNone) {
                return false;
            }

            if (!IsNativePropertyBoundStructuredBlock(properties)) {
                return false;
            }

            value = GetNativeBuiltInPropertyValue(document, properties);
            // Content that already shows the property's value keeps its own paragraphs and formatting.
            return !string.IsNullOrWhiteSpace(value) && !HasSameNativeText(value!, string.Concat(
                sdtBlock.WChild("sdtContent").DescendantElements(WordXml.W, "t").Select(text => text.InnerText)));
        }

        private static bool HasSameNativeText(string left, string right) =>
            left.Where(character => !char.IsWhiteSpace(character)).SequenceEqual(right.Where(character => !char.IsWhiteSpace(character)));

        private static bool IsNativePropertyBoundStructuredBlock(OfficeXmlNode properties) {
            OfficeXmlNode binding = properties.WChild("dataBinding");
            if (binding.Exists && !string.IsNullOrWhiteSpace(binding.WAttr("xpath"))) {
                return true;
            }

            return properties.WChild("showingPlcHdr").Exists;
        }

        private static bool HasNativeStructuredBlockContentAfter(OfficeXmlNode sdtBlock) {
            if (sdtBlock.IsNone) {
                return false;
            }

            for (OfficeXmlNode next = sdtBlock.NextSibling; !next.IsNone; next = next.NextSibling) {
                if (next.IsW("sectPr")) {
                    continue;
                }

                if (next.IsW("p")) {
                    if (IsNativePageBreakSeparator(next)) {
                        return false;
                    }

                    if (IsNativeEmptyParagraph(next)) {
                        continue;
                    }
                }

                return true;
            }

            return false;
        }

        private static bool IsNativeEmptyParagraph(OfficeXmlNode paragraph) {
            if (paragraph.HasDescendant(WordXml.W, "drawing") ||
                paragraph.DescendantElements().Any(element => element.LocalName == "pict" || element.NamespaceUri == "urn:schemas-microsoft-com:vml")) {
                return false;
            }

            return !paragraph.DescendantElements(WordXml.W, "t").Any(text => !string.IsNullOrWhiteSpace(text.InnerText));
        }

        private static bool IsNativePageBreakSeparator(OfficeXmlNode paragraph) =>
            paragraph.WChild("pPr").WChild("pageBreakBefore").OnOff() == true ||
            paragraph.DescendantElements(WordXml.W, "br").Any(breakElement => breakElement.WAttr("type") == "page");

        private static string? GetNativeBuiltInPropertyValue(WordDocument document, OfficeXmlNode properties) {
            if (properties.IsNone) {
                return null;
            }

            string? alias = properties.WChild("alias").WVal();
            string? xPath = properties.WChild("dataBinding").WAttr("xpath");
            return GetNativeBuiltInPropertyValue(document, alias, xPath);
        }

        private static string? GetNativeBuiltInPropertyValue(WordDocument document, string? alias, string? xPath) {
            string key = (alias ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(key) && !string.IsNullOrWhiteSpace(xPath)) {
                key = xPath!;
            }

            if (key.IndexOf("Company", StringComparison.OrdinalIgnoreCase) >= 0) {
                return EmptyToNull(document.ApplicationProperties?.Company);
            }

            if (key.Equals("Title", StringComparison.OrdinalIgnoreCase) ||
                key.IndexOf("Title[", StringComparison.OrdinalIgnoreCase) >= 0) {
                return EmptyToNull(document.Properties?.Title);
            }

            if (key.Equals("Subtitle", StringComparison.OrdinalIgnoreCase) ||
                key.Equals("Subject", StringComparison.OrdinalIgnoreCase)) {
                return EmptyToNull(document.Properties?.Subject);
            }

            if (key.Equals("Author", StringComparison.OrdinalIgnoreCase) ||
                key.Equals("Creator", StringComparison.OrdinalIgnoreCase)) {
                return EmptyToNull(document.Properties?.Author);
            }

            if (key.Equals("Date", StringComparison.OrdinalIgnoreCase)) {
                DateTimeOffset? date = document.Properties?.Created ??
                                 document.Properties?.Modified;
                return date?.ToLocalTime().ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            }

            return null;
        }

        private static string? EmptyToNull(string? value) =>
            string.IsNullOrWhiteSpace(value) ? null : value;

        private static string ResolveNativeBuiltInPropertyPlaceholders(WordDocument document, string text) {
            if (string.IsNullOrEmpty(text)) {
                return text;
            }

            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[company name]", "Company", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Company name]", "Company", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Company Name]", "Company", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document title]", "Title", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document Title]", "Title", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document subtitle]", "Subtitle", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Document Subtitle]", "Subtitle", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Author]", "Author", null);
            text = ReplaceNativeBuiltInPropertyPlaceholder(document, text, "[Date]", "Date", null);
            return text;
        }

        private static string ReplaceNativeBuiltInPropertyPlaceholder(WordDocument document, string text, string placeholder, string alias, string? xPath) {
            if (text.IndexOf(placeholder, StringComparison.Ordinal) < 0) {
                return text;
            }

            string? value = GetNativeBuiltInPropertyValue(document, alias, xPath);
            return string.IsNullOrWhiteSpace(value)
                ? text
                : text.Replace(placeholder, value);
        }

        private static void ApplyNativeSectionWatermark(PdfCore.PdfPageBuilder page, WordSection section, WordPdfExportOptions? options) {
            if (HasNativeHeaderSpecificWatermarks(section)) {
                WordWatermark? defaultWatermark = ResolveNativeHeaderWatermark(section.ResolveDefaultHeader());
                bool defaultApplied = ApplyNativeWatermark(page.Watermark, defaultWatermark, options, "default header watermark");
                if (section.PageSetup.DifferentFirstPage) {
                    WordWatermark? firstWatermark = ResolveNativeHeaderWatermark(section.ResolveFirstHeader());
                    bool firstApplied = ApplyNativeWatermark(page.FirstPageWatermark, firstWatermark, options, "first header watermark");
                    SuppressMissingFirstPageWatermark(page, defaultApplied, firstApplied);
                }

                if (section.DocumentOddEvenSettingEnabled) {
                    WordWatermark? evenWatermark = ResolveNativeHeaderWatermark(section.ResolveEvenHeader());
                    bool evenApplied = ApplyNativeWatermark(page.EvenPagesWatermark, evenWatermark, options, "even header watermark");
                    SuppressMissingEvenPagesWatermark(page, defaultApplied, evenApplied);
                }

                return;
            }

            WordWatermark? watermark = ResolveNativeHeaderWatermark(section.ResolveDefaultHeader());
            _ = ApplyNativeWatermark(page.Watermark, watermark, options, "default header watermark");
        }

        private static bool ApplyNativeWatermark(
            Func<PdfCore.PdfWatermarkOptions?, PdfCore.PdfPageBuilder> apply,
            WordWatermark? watermark,
            WordPdfExportOptions? options,
            string source) {
            if (watermark == null) {
                return false;
            }

            PdfCore.PdfWatermarkOptions? pdfWatermark = CreateNativeImageWatermark(watermark, options, source)
                ?? CreateNativeTextWatermark(watermark);
            apply(pdfWatermark);
            return pdfWatermark != null;
        }

        private static void SuppressMissingFirstPageWatermark(PdfCore.PdfPageBuilder page, bool defaultWatermark, bool firstWatermark) {
            if (defaultWatermark && !firstWatermark) {
                page.SuppressFirstPageWatermark();
            }
        }

        private static void SuppressMissingEvenPagesWatermark(PdfCore.PdfPageBuilder page, bool defaultWatermark, bool evenWatermark) {
            if (defaultWatermark && !evenWatermark) {
                page.SuppressEvenPagesWatermark();
            }
        }

        private static PdfCore.PdfWatermarkOptions? CreateNativeTextWatermark(WordWatermark? watermark) {
            if (watermark == null) {
                return null;
            }

            if (string.IsNullOrWhiteSpace(watermark.Text)) {
                return null;
            }

            var pdfWatermark = new PdfCore.PdfWatermarkOptions {
                Text = watermark.Text,
                Font = PdfCore.PdfStandardFont.HelveticaBold,
                FontSize = global::OfficeIMO.OfficeLength.Points(54D),
                Color = global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184),
                Opacity = 0.12D,
                Rotation = 35D
            };
            if (watermark.RotationDegrees is double rotation) {
                pdfWatermark.Rotation = -rotation;
            }

            global::OfficeIMO.OfficeColor? color = ParseNativeWatermarkColor(watermark.ColorValue);
            if (color.HasValue) {
                pdfWatermark.Color = color.Value;
            }

            double? opacity = watermark.Opacity;
            if (opacity.HasValue) {
                pdfWatermark.Opacity = opacity.Value;
            }

            double? fontSize = ResolveNativeWatermarkFontSize(watermark);
            if (fontSize.HasValue) {
                pdfWatermark.FontSize = global::OfficeIMO.OfficeLength.Points(fontSize.Value);
            }

            if (TryResolveNativeMappedFont(watermark.FontFamily, nativeFontMap: null, out PdfCore.PdfStandardFont mappedFont)) {
                pdfWatermark.Font = mappedFont switch {
                    PdfCore.PdfStandardFont.TimesRoman or PdfCore.PdfStandardFont.TimesItalic or PdfCore.PdfStandardFont.TimesBold or PdfCore.PdfStandardFont.TimesBoldItalic => PdfCore.PdfStandardFont.TimesBold,
                    PdfCore.PdfStandardFont.Courier or PdfCore.PdfStandardFont.CourierOblique or PdfCore.PdfStandardFont.CourierBold or PdfCore.PdfStandardFont.CourierBoldOblique => PdfCore.PdfStandardFont.CourierBold,
                    _ => PdfCore.PdfStandardFont.HelveticaBold
                };
            }

            return pdfWatermark;
        }

        private static PdfCore.PdfWatermarkOptions? CreateNativeImageWatermark(WordWatermark? watermark, WordPdfExportOptions? options, string source) {
            if (watermark == null || !watermark.HasImage) {
                return null;
            }

            if (!watermark.TryGetImageBytes(out byte[] bytes, out string? unsupportedReason, options?.CancellationToken ?? default)) {
                if (options != null) {
                    AddNativeExportWarning(
                        options,
                        "native-watermark-image-unsupported",
                        source,
                        "Word image watermark was not exported because the image part could not be read. " + unsupportedReason);
                }

                return null;
            }

            if (!TryPrepareNativePdfImageBytes(bytes, out byte[] preparedBytes, out unsupportedReason, options?.CancellationToken ?? default)) {
                if (options != null) {
                    AddNativeExportWarning(
                        options,
                        "native-watermark-image-unsupported",
                        source,
                        "Word image watermark was not exported because the shared PDF raster pipeline could not prepare it. " + unsupportedReason);
                }

                return null;
            }

            double width = watermark.Width?.ToPoints() is double widthPoints && widthPoints > 0D ? widthPoints : 144D;
            double height = watermark.Height?.ToPoints() is double heightPoints && heightPoints > 0D ? heightPoints : 144D;
            var pdfWatermark = new PdfCore.PdfWatermarkOptions {
                ImageBytes = preparedBytes,
                Width = global::OfficeIMO.OfficeLength.Points(width),
                Height = global::OfficeIMO.OfficeLength.Points(height),
                Opacity = 0.16D,
                Rotation = 0D
            };
            if (watermark.RotationDegrees is double rotation) {
                pdfWatermark.Rotation = -rotation;
            }

            double? opacity = watermark.Opacity;
            if (opacity.HasValue) {
                pdfWatermark.Opacity = opacity.Value;
            }

            return pdfWatermark;
        }

        private static bool HasNativeHeaderSpecificWatermarks(WordSection section) {
            if (!section.PageSetup.DifferentFirstPage && !section.DocumentOddEvenSettingEnabled) {
                return false;
            }

            return HasNativeWatermark(section.ResolveDefaultHeader()) ||
                   HasNativeWatermark(section.ResolveFirstHeader()) ||
                   HasNativeWatermark(section.ResolveEvenHeader());
        }

        private static bool HasNativeWatermark(WordHeaderFooter? headerFooter) =>
            ResolveNativeHeaderWatermark(headerFooter) != null;

        // Word also writes a text watermark as a plain header paragraph without its
        // building-block wrapper; it still paints behind the page like the wrapped form.
        private static WordWatermark? ResolveNativeHeaderWatermark(WordHeaderFooter? headerFooter) {
            if (headerFooter == null) return null;
            WordDocument document = headerFooter.Document;
            WordWatermark? watermark = headerFooter.Watermarks.FirstOrDefault(mark => IsNativeRenderableWatermark(document, mark));
            if (watermark != null) return watermark;
            foreach (OfficeXmlNode block in headerFooter.StoryRoot.SelectedChildren()) {
                WordWatermark? paragraphWatermark = WordWatermark.FromParagraph(document, block);
                if (paragraphWatermark != null && IsNativeRenderableWatermark(document, paragraphWatermark)) return paragraphWatermark;
            }
            return null;
        }

        /// <summary>A header's watermark picture, which <see cref="ApplyNativeSectionWatermark"/> draws behind the page.</summary>
        private static bool IsNativeHeaderWatermarkPicture(OfficeXmlNode picture) =>
            picture.IsW("pict") && WordWatermark.IsWatermarkPicture(picture) && picture.Ancestor(WordXml.W, "hdr").Exists;

        // A shape Word doesn't paint, through VML visibility or a hidden run around it, isn't a watermark either.
        private static bool IsNativeRenderableWatermark(WordDocument document, WordWatermark mark) =>
            !mark.IsShapeHidden && !IsNativeHiddenRunContent(document, mark.PictureNode) &&
            (!string.IsNullOrWhiteSpace(mark.Text) || mark.HasImage);

        private static double? ResolveNativeWatermarkFontSize(WordWatermark watermark) {
            double? fontSize = watermark.NativeFontSizePoints;
            if (fontSize.HasValue && fontSize.Value > 2D) {
                return fontSize.Value;
            }

            double? width = watermark.Width?.ToPoints();
            double? height = watermark.Height?.ToPoints();
            string text = watermark.Text ?? string.Empty;
            if (!width.HasValue || !height.HasValue || width.Value <= 0D || height.Value <= 0D || text.Length == 0) {
                return fontSize;
            }

            double widthBound = width.Value / Math.Max(1D, text.Length * 0.58D);
            double heightBound = height.Value * 0.72D;
            double derived = Math.Min(widthBound, heightBound);
            return derived > 2D ? derived : fontSize;
        }

        private static global::OfficeIMO.OfficeColor? ParseNativeWatermarkColor(string? color) {
            global::OfficeIMO.OfficeColor? parsed = ParseNativeColor(color);
            if (parsed != null || string.IsNullOrWhiteSpace(color)) {
                return parsed;
            }

            string value = color!.Trim();
            if (value.Equals("silver", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(192, 192, 192);
            if (value.Equals("gray", StringComparison.OrdinalIgnoreCase) || value.Equals("grey", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D);
            if (value.Equals("black", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.Black;
            if (value.Equals("white", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.White;
            if (value.Equals("red", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0);
            if (value.Equals("green", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(0, 128, 0);
            if (value.Equals("blue", StringComparison.OrdinalIgnoreCase)) return global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255);

            return null;
        }
    }
}
