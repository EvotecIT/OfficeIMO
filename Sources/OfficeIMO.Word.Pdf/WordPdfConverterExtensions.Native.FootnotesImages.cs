using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static List<PdfFootnote> CollectNativeFootnotes(IReadOnlyList<WordElement> elements, NativeNoteNumbering footnoteNumbersById,
            List<PdfFootnote> documentEndnotes) {
            var footnotes = new List<PdfFootnote>();
            foreach (WordElement element in elements) {
                CollectNativeFootnotes(element, footnotes, footnoteNumbersById, structuredDocumentTagDepth: 0, tableDepth: 0);
            }

            if (!footnoteNumbersById.EndnotesAtDocumentEnd) return footnotes;
            var sectionNotes = new List<PdfFootnote>(footnotes.Count);
            foreach (PdfFootnote note in footnotes) {
                if (note.IsEndnote) documentEndnotes.Add(note);
                else sectionNotes.Add(note);
            }
            return sectionNotes;
        }

        private static void CollectNativeFootnotes(
            WordElement element,
            List<PdfFootnote> footnotes,
            NativeNoteNumbering footnoteNumbersById,
            int structuredDocumentTagDepth,
            int tableDepth) {
            switch (element) {
                case WordFootnote footNote:
                    AddNativeFootnote(footNote, footnotes, footnoteNumbersById);
                    break;
                case WordEndnote endNote:
                    AddNativeEndnote(endNote, footnotes, footnoteNumbersById);
                    break;
                case WordParagraph paragraph:
                    // Read actual reference children: a single Word run can carry several
                    // notes, or a note between text siblings, and SDTs retain this order.
                    foreach (OfficeXmlNode reference in EnumerateNativeVisibleNoteReferences(paragraph)) {
                        if (reference.IsW("footnoteReference") && WordXml.ParseInt64(reference.WAttr("id")) is long footId)
                            AddNativeFootnote(paragraph._document, footId, footnotes, footnoteNumbersById);
                        else if (reference.IsW("endnoteReference") && WordXml.ParseInt64(reference.WAttr("id")) is long endId)
                            AddNativeEndnote(paragraph._document, endId, footnotes, footnoteNumbersById);
                    }

                    break;
                case WordTable table:
                    EnsureNativeTableDepth(tableDepth);
                    foreach (WordTableRow row in table.Rows) {
                        foreach (WordTableCell cell in row.Cells) {
                            foreach (WordElement cellElement in cell.Elements) {
                                CollectNativeFootnotes(
                                    cellElement,
                                    footnotes,
                                    footnoteNumbersById,
                                    structuredDocumentTagDepth,
                                    tableDepth + 1);
                            }
                        }
                    }

                    break;
                case WordCoverPage coverPage:
                    EnsureNativeStructuredDocumentTagDepth(structuredDocumentTagDepth);
                    foreach (WordElement coverElement in GetNativeStructuredBlockElements(coverPage.Document, coverPage.SdtBlockNode())) {
                        CollectNativeFootnotes(coverElement, footnotes, footnoteNumbersById, structuredDocumentTagDepth + 1, tableDepth);
                    }

                    break;
                case WordStructuredDocumentTag structuredDocumentTag:
                    EnsureNativeStructuredDocumentTagDepth(structuredDocumentTagDepth);
                    if (TryGetNativeReplacingPropertyValue(structuredDocumentTag.Document, structuredDocumentTag.SdtBlockNode(), out _)) break;
                    foreach (WordElement structuredElement in GetNativeStructuredBlockElements(structuredDocumentTag.Document, structuredDocumentTag.SdtBlockNode())) {
                        CollectNativeFootnotes(structuredElement, footnotes, footnoteNumbersById, structuredDocumentTagDepth + 1, tableDepth);
                    }

                    break;
            }
        }

        private static void EnsureNativeStructuredDocumentTagDepth(int depth) {
            if (depth >= MaximumNativeStructuredDocumentTagDepth) {
                throw new InvalidDataException(
                    $"Structured document tag nesting exceeds the supported limit of {MaximumNativeStructuredDocumentTagDepth} levels.");
            }
        }

        private static void AddNativeFootnote(WordFootnote footNote, List<PdfFootnote> footnotes, NativeNoteNumbering footnoteNumbersById) {
            long? referenceId = footNote.ReferenceId;
            if (!referenceId.HasValue) {
                return;
            }

            AddNativeFootnote(footNote.Paragraphs?.FirstOrDefault()?._document, referenceId.Value, footnotes, footnoteNumbersById);
        }

        private static void AddNativeFootnote(WordDocument? document, long referenceId,
            List<PdfFootnote> footnotes, NativeNoteNumbering footnoteNumbersById) {
            NativeNoteKey key = GetNativeFootnoteKey(referenceId);
            if (footnoteNumbersById.ContainsKey(key)) return;
            OfficeXmlNode source = document.FindFootnoteNode(referenceId);
            if (source.IsNone) return;
            footnotes.Add(new PdfFootnote {
                Label = footnoteNumbersById.Add(key, endnote: false),
                Text = string.Join(" ", source.ModelDescendants("p").Select(paragraph => paragraph.VisibleText(' '))),
                ReferenceId = referenceId, Source = source
            });
        }

        private static void AddNativeEndnote(WordEndnote endNote, List<PdfFootnote> footnotes, NativeNoteNumbering footnoteNumbersById) {
            long? referenceId = endNote.ReferenceId;
            if (!referenceId.HasValue) {
                return;
            }

            AddNativeEndnote(endNote.Paragraphs?.FirstOrDefault()?._document, referenceId.Value, footnotes, footnoteNumbersById);
        }

        private static void AddNativeEndnote(WordDocument? document, long referenceId,
            List<PdfFootnote> footnotes, NativeNoteNumbering footnoteNumbersById) {
            NativeNoteKey key = GetNativeEndnoteKey(referenceId);
            if (footnoteNumbersById.ContainsKey(key)) return;
            OfficeXmlNode source = document.FindEndnoteNode(referenceId);
            if (source.IsNone) return;
            footnotes.Add(new PdfFootnote {
                Label = footnoteNumbersById.Add(key, endnote: true),
                Text = string.Join(" ", source.ModelDescendants("p").Select(paragraph => paragraph.VisibleText(' '))),
                IsEndnote = true, ReferenceId = referenceId, Source = source
            });
        }

        private static IReadOnlyList<int> GetNativeFootnoteNumbersForElement(IReadOnlyList<WordElement> elements, int index, NativeNoteNumbering footnoteNumbersById, HashSet<NativeNoteKey>? seenKeys = null) {
            var numbers = new List<int>();
            seenKeys ??= new HashSet<NativeNoteKey>();
            for (int i = index + 1; i < elements.Count && (elements[i] is WordFootnote || elements[i] is WordEndnote); i++) {
                NativeNoteKey? key = GetNativeNoteKey(elements[i]);
                if (key.HasValue && footnoteNumbersById.TryGetValue(key.Value, out int number) && seenKeys.Add(key.Value)) {
                    numbers.Add(number);
                }
            }

            return numbers;
        }

        private static List<int> GetNativeParagraphFootnoteNumbers(WordParagraph paragraph, IReadOnlyList<WordParagraph> runs, IReadOnlyList<int> followingFootnoteNumbers, NativeNoteNumbering footnoteNumbersById) {
            var numbers = new List<int>();
            var seenKeys = new HashSet<NativeNoteKey>();
            AddNativeParagraphFootnoteNumber(paragraph, numbers, footnoteNumbersById, seenKeys);
            foreach (WordParagraph run in runs) {
                AddNativeParagraphFootnoteNumber(run, numbers, footnoteNumbersById, seenKeys);
            }

            // Paragraph and traversal wrappers can expose the same reference twice.
            // Tokens retain identity even when displayed labels repeat.
            var unmatched = numbers.GroupBy(number => number).ToDictionary(group => group.Key, group => group.Count());
            foreach (int number in followingFootnoteNumbers) {
                if (unmatched.TryGetValue(number, out int count) && count > 0) unmatched[number] = count - 1;
                else numbers.Add(number);
            }
            return numbers;
        }

        private static void AddNativeParagraphFootnoteNumber(WordParagraph paragraph, List<int> numbers, NativeNoteNumbering footnoteNumbersById, HashSet<NativeNoteKey> seenKeys) {
            if (IsNativeHiddenTextRun(paragraph)) return;
            foreach (OfficeXmlNode child in paragraph.EffectiveRunContentNodes().SelectMany(element => element.DescendantElements().Prepend(element))) {
                // A note reference inside markup the model doesn't read isn't part of the document.
                if (!child.IsModelElement()) continue;
                NativeNoteKey? key = child.IsW("footnoteReference") && WordXml.ParseInt64(child.WAttr("id")) is long footId
                    ? GetNativeFootnoteKey(footId)
                    : child.IsW("endnoteReference") && WordXml.ParseInt64(child.WAttr("id")) is long endId
                        ? GetNativeEndnoteKey(endId) : null;
                if (key.HasValue && footnoteNumbersById.TryGetValue(key.Value, out int number) && seenKeys.Add(key.Value))
                    numbers.Add(number);
            }
        }

        private static NativeNoteKey? GetNativeNoteKey(WordElement element) {
            switch (element) {
                case WordFootnote footNote when footNote.ReferenceId.HasValue:
                    return GetNativeFootnoteKey(footNote.ReferenceId.Value);
                case WordEndnote endNote when endNote.ReferenceId.HasValue:
                    return GetNativeEndnoteKey(endNote.ReferenceId.Value);
                default:
                    return null;
            }
        }

        private static NativeNoteKey GetNativeFootnoteKey(long referenceId) => new(NativeNoteKind.Footnote, referenceId);

        private static NativeNoteKey GetNativeEndnoteKey(long referenceId) => new(NativeNoteKind.Endnote, referenceId);

        private static void RenderNativeFlowNoteSeparator(INativePdfFlow pdf, bool endnotes, WordSection section, NativeNoteNumbering notes,
            WordPdfExportOptions? options, NativeDocumentDefaults defaults, NativeFontMap fonts) {
            OfficeXmlNode separator = endnotes
                ? ResolveNativeEndnoteSeparator(section._document)
                : ResolveNativePageFootnoteStories(section._document).Separator;
            if (CanProjectNativePageNote(separator, section, defaults, fonts, options))
                RenderNativeNoteParagraphs(pdf, separator, section, notes, options, defaults, fonts, label: null);
            else if (options != null) AddNativeExportWarning(options, "native-note-flow-separator-omitted",
                endnotes ? "endnotes" : "footnotes",
                "The section-flow separator story is outside the supported paragraph profile and was omitted.");
        }

        private static void RenderNativeFootnotes(INativePdfFlow pdf, IReadOnlyList<PdfFootnote> footnotes,
            WordSection section, NativeNoteNumbering notes, WordPdfExportOptions? options,
            NativeDocumentDefaults defaults, NativeFontMap fonts, bool separators = true) {
            if (footnotes.Count == 0) {
                return;
            }

            bool? previousKind = null;
            // Each note kind forms one story group, retaining its authored reference order.
            foreach (bool endnoteKind in new[] { false, true }) {
                PdfFootnote[] group = footnotes.Where(note => note.IsEndnote == endnoteKind).ToArray();
                if (endnoteKind && TryRenderNativeContinuedEndnotes(pdf, group, section, notes, options, defaults, fonts)) continue;
                foreach (PdfFootnote footnote in group) {
                    options?.CancellationToken.ThrowIfCancellationRequested();
                    if (separators && previousKind != footnote.IsEndnote)
                        RenderNativeFlowNoteSeparator(pdf, footnote.IsEndnote, section, notes, options, defaults, fonts);
                    previousKind = footnote.IsEndnote;
                    NativeNoteKey key = footnote.IsEndnote ? GetNativeEndnoteKey(footnote.ReferenceId)
                        : GetNativeFootnoteKey(footnote.ReferenceId);
                    pdf.Bookmark(GetNativePageNoteDestination(key));
                    if (footnote.Source.Exists && CanProjectNativePageNote(footnote.Source, section, defaults, fonts, options)) {
                        RenderNativeNoteParagraphs(pdf, footnote.Source, section, notes, options, defaults, fonts, footnote.Label);
                        continue;
                    }
                    if (footnote.Source.Exists && options != null)
                        foreach (OfficeXmlNode paragraph in footnote.Source.ModelDescendants("p")) {
                            RecordNativeFieldResultDiagnostics(WordConverterNodes.ParagraphView(section._document, paragraph), options,
                                footnote.IsEndnote ? "endnote" : "footnote", runningStory: false);
                            RecordNativeParagraphFrameDiagnostics(WordConverterNodes.ParagraphView(section._document, paragraph), options,
                                footnote.IsEndnote ? "endnote" : "footnote");
                            RecordNativeParagraphBarTabDiagnostics(WordConverterNodes.ParagraphView(section._document, paragraph), options,
                                footnote.IsEndnote ? "endnote" : "footnote", omitted: true);
                        }
                    if (footnote.Source.Exists && footnote.IsEndnote && options != null)
                        AddNativeExportWarning(options, "native-endnote-content-approximated", "endnote",
                            "This endnote's content is outside the supported paragraph profile; visible text is retained in section flow.");
                    pdf.Paragraph(builder => {
                        builder.RunDefaults.Baseline = global::OfficeIMO.OfficeTextBaseline.Superscript;
                        builder.AddText(footnote.Label);
                        builder.RunDefaults.Baseline = global::OfficeIMO.OfficeTextBaseline.Normal;
                        if (!string.IsNullOrWhiteSpace(footnote.Text)) {
                            builder.AddText(" ");
                            builder.AddText(NormalizeNativeDirectText(footnote.Text));
                        }
                    });
                }
            }
        }

        private static bool RenderNativeImage(INativePdfFlow pdf, WordImage image, global::OfficeIMO.OfficeAlignment align = global::OfficeIMO.OfficeAlignment.Left, WordPdfExportOptions? options = null, string source = "body image", PdfCore.PdfParagraphStyle? anchorStyle = null, PdfCore.PdfPageCanvas? anchoredCanvas = null, NativeObjectParagraphSpacing? paragraphSpacing = null, WordParagraph? anchorParagraph = null, WordSection? anchorSection = null,
            bool runningStory = false) {
            if (image == null) {
                return false;
            }

            if (!TryPrepareNativeBodyImage(image, options, source, out byte[] preparedBytes)) {
                return false;
            }

            double width = image.Width?.ToPoints() ?? 144D;
            double height = image.Height?.ToPoints() ?? 144D;
            if (anchorStyle != null && TryAddNativeAnchoredImage(pdf, image, preparedBytes, width, height,
                    anchorStyle, anchoredCanvas, anchorParagraph, options, source, anchorSection, runningStory)) return false;
            if (!image.DrawingNode().Child(WordXml.Wp, "anchor").IsNone && options != null &&
                !options.DiagnosedImageWrapElements.Contains(image.DrawingNode()))
                AddNativeExportWarning(options, "native-anchored-image-flowed", source,
                    "The image's wrap, anchor or transform is outside the fixed-placement contract; it was placed in document flow.");
            string? linkUri = GetNativeImageLink(image);
            RenderNativeFlowObject(pdf, paragraphSpacing, flow => flow.Image(preparedBytes, width, height, align,
                CreateNativeImageStyle(image, options, source), linkUri,
                linkUri != null && !string.IsNullOrWhiteSpace(image.AltText) ? image.AltText : null));
            return true;
        }

        // A 1x1 PNG with one fully transparent pixel.
        private static readonly byte[] NativeTransparentPlaceholderImage = {
            0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01,
            0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0B, 0x49, 0x44, 0x41,
            0x54, 0x78, 0x9C, 0x63, 0x60, 0x00, 0x02, 0x00, 0x00, 0x05, 0x00, 0x01, 0x7A, 0x5E, 0xAB, 0x3F, 0x00, 0x00, 0x00, 0x00,
            0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82
        };

        // Probes that leave unavailable-image warnings to the ordinary renderer still report an SVG fallback through svgFallbackReport.
        private static bool TryPrepareNativeBodyImage(WordImage image, WordPdfExportOptions? options, string source, out byte[] bytes,
            string unsupportedCode = "NativeBodyImageUnsupported", System.Threading.CancellationToken cancellationToken = default,
            WordPdfExportOptions? svgFallbackReport = null) {
            if (image.Width?.ToPoints() <= 0D || image.Height?.ToPoints() <= 0D) {
                bytes = System.Array.Empty<byte>();
                if (options != null) AddNativeExportWarning(options, "native-body-image-empty", source, "Word image was not exported because its size is zero.");
                return false;
            }
            try {
                cancellationToken = options?.CancellationToken ?? cancellationToken;
                svgFallbackReport ??= options;
                string? unsupportedReason = null;
                // Candidates list the picture's SVG parts before its raster blip.
                bool svgFailed = false;
                foreach (byte[] candidate in image.GetRenderingImageCandidates(cancellationToken)) {
                    string? svgReason = unsupportedReason;
                    if (TryPrepareNativePdfImageBytes(candidate, out bytes, out unsupportedReason, cancellationToken)) {
                        bytes = ApplyNativePictureEffects(bytes, image.ImageBlipNode, image.VmlShapeNode().Child(WordXml.V, "imagedata"),
                            svgFallbackReport, source, cancellationToken);
                        // A later SVG part that draws keeps the picture vector; only a raster result is a fallback.
                        if (svgFailed && svgFallbackReport != null && !PdfCore.PdfDocument.IsSvgImage(bytes, out _) &&
                            svgFallbackReport.DiagnosedSvgFallbackImages.Add(image.OccurrenceNode()))
                            AddNativeExportWarning(svgFallbackReport, OfficeDiagnosticCodes.SvgImageRasterFallback, source,
                                "Word SVG image could not be drawn as vectors, so its stored raster fallback was exported. " + svgReason);
                        return true;
                    }
                    svgFailed = true;
                }
                bytes = System.Array.Empty<byte>();
                if (unsupportedReason == null || GetNativeInlinePictureFrame(image.DrawingNode()).IsNone && !IsNativeInlineVmlPicture(image.VmlShapeNode())) {
                    if (options != null) AddNativeExportWarning(options, unsupportedCode, source,
                        "Word image was not exported because the shared PDF image pipeline could not prepare it. " + unsupportedReason);
                    return false;
                }
                // Word keeps an inline picture's box whatever it can draw in it, so the header height and line heights
                // stay as authored. A transparent stand-in holds that box. Floating pictures take no room in the flow,
                // so they are left out as before. Probes report through
                // their report target too, because the stand-in means the ordinary renderer never sees the picture.
                if (svgFallbackReport != null && svgFallbackReport.DiagnosedPlaceholderImages.Add(image.OccurrenceNode()))
                    AddNativeExportWarning(svgFallbackReport, unsupportedCode, source,
                        "Word image was not drawn because the shared PDF image pipeline could not prepare it; its space on the page is kept. " + unsupportedReason);
                bytes = (byte[])NativeTransparentPlaceholderImage.Clone();
                return true;
            } catch (Exception ex) when (ex is InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch }) {
                bytes = System.Array.Empty<byte>();
                if (options != null) {
                    AddNativeExportWarning(
                        options,
                        "native-body-image-unavailable",
                        source,
                        "Word image was not exported because the image bytes could not be extracted. " + ex.Message);
                }

                return false;
            }
        }

        private static bool TryPrepareNativePdfImageBytes(
            byte[] bytes,
            out byte[] preparedBytes,
            out string? unsupportedReason,
            System.Threading.CancellationToken cancellationToken = default) =>
            // SVG stays SVG so every PDF placement draws it as vectors; raster formats are normalized as before.
            PdfCore.PdfDocument.TryPrepareImageKeepingSvg(
                bytes,
                cancellationToken,
                out preparedBytes,
                out _,
                out unsupportedReason);

    }
}
