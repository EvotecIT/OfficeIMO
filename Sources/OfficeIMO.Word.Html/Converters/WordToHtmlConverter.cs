using AngleSharp;
using AngleSharp.Dom;
using OfficeIMO.Drawing;
using AngleSharp.Html;
using AngleSharp.Html.Dom;
using AngleSharp.Html.Parser;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    /// <summary>
    /// Converts <see cref="WordDocument"/> instances into HTML markup.
    /// </summary>
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// The output document is only written and serialized, so it leaves out AngleSharp's attribute observer, which
        /// otherwise parses every image source as a URL (the whole base64 payload of an embedded image) as it is set.
        /// </summary>
        private static readonly IConfiguration OutputConfiguration = Configuration.Default.Without<IAttributeObserver>();

        /// <summary>A data URI written straight into its final string, without an intermediate base64 string to concatenate.</summary>
        private static string Base64DataUri(string prefix, byte[] bytes) {
#if NET
            int base64Length = checked((int)((bytes.LongLength + 2L) / 3L * 4L));
            return string.Create(prefix.Length + base64Length, (prefix, bytes), WriteBase64DataUri);
#else
            return prefix + System.Convert.ToBase64String(bytes);
#endif
        }

#if NET
        private static void WriteBase64DataUri(Span<char> destination, (string Prefix, byte[] Bytes) state) {
            state.Prefix.AsSpan().CopyTo(destination);
            System.Convert.TryToBase64Chars(state.Bytes, destination.Slice(state.Prefix.Length), out _);
        }
#endif

        public string Convert(WordDocument document, WordHtmlExportOptions options, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(document);
            options ??= new WordHtmlExportOptions();
            cancellationToken.ThrowIfCancellationRequested();
            lock (document) {
                // A caller can cancel while waiting for the lock; finding the table of contents below can edit the document.
                cancellationToken.ThrowIfCancellationRequested();
                if (options.AltChunkDepth == 0) {
                    options.ChunkBudget = new WordHtmlExportOptions.EmbeddedDocumentBudget {
                        LoadOptions = document._loadState?.EmbeddedDocumentOptions
                    };
                }
                using WordDocument? filled = document.CreateSnapshotWithPropertyFields();
                return ConvertCore(filled ?? document, options, cancellationToken);
            }
        }

        private string ConvertCore(WordDocument document, WordHtmlExportOptions options, CancellationToken cancellationToken) {
            ExportInspection exportInspection = InspectExport(document, options);
            // Finding an imported table of contents can split the paragraph before its field, so it runs
            // before the list markers are resolved. With revisions, the projection finds it after the
            // revision policy runs, so an inserted or deleted table of contents follows that policy.
            if (!exportInspection.HasRevisions) _ = document.TableOfContents;
            Dictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> listMarkers =
                ReportKnownExportLimitations(document, options, exportInspection);
            IReadOnlyList<WordRevisionInfo>? reviewInfo = options.TrackedChangePolicy == WordTrackedChangeExportPolicy.Markup && exportInspection.HasRevisions
                ? document.InspectReview().Revisions.Where(revision => IsSelectedReviewLocation(revision.LocationKind, options)).ToArray()
                : null;
            // The tracked-change policy is applied to a copy, so the document's own story handles stay as they are.
            WordDocument? projection = CreateTrackedChangeProjection(document, options, exportInspection.HasRevisions);
            WordDocument source = projection ?? document;
            try {
                IReadOnlyList<WordFieldInfo>? fieldInfo = options.FieldPolicy == WordFieldExportPolicy.VisibleResultWithReviewMetadata && exportInspection.HasFields
                    ? source.InspectFields().Where(field => IsSelectedFieldLocation(field.LocationKind, options)).ToArray()
                    : null;
                using (WordRunFormatting.BeginConversionScope())
                using (WordComplexFieldRunVisibility.BeginConversionScope())
                    // A tracked-change projection is another document, so its list markers are resolved again.
                    return ConvertPrepared(source, options, reviewInfo, fieldInfo, exportInspection,
                        projection == null ? listMarkers : null, cancellationToken);
            } finally {
                projection?.Dispose();
            }
        }

        private string ConvertPrepared(WordDocument document, WordHtmlExportOptions options,
            IReadOnlyList<WordRevisionInfo>? reviewInfo, IReadOnlyList<WordFieldInfo>? fieldInfo, ExportInspection exportInspection,
            Dictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker>? resolvedListMarkers,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            var htmlDoc = new HtmlParser(new HtmlParserOptions(), BrowsingContext.New(OutputConfiguration))
                .ParseDocument("<!DOCTYPE html><html><head></head><body></body></html>");
            long embeddedImageBytes = options.EmbeddedImageBytes;
            var reportedTableBorderLosses = new HashSet<string>(StringComparer.Ordinal);
            // Each read resolves the styles part again; paragraphs and runs ask for these many times.
            string? documentFontFamily = document.Settings.FontFamily;
            string? documentLanguage = document.Settings.Language;

            long MeasureCurrentHtmlCharacters() {
                using var countingWriter = new CountingHtmlWriter();
                htmlDoc.DocumentElement.ToHtml(countingWriter, HtmlMarkupFormatter.Instance);
                return SaturatingAdd(countingWriter.CharacterCount,
                    options.DocumentOutput.Shell == OfficeHtmlShell.Document ? "<!doctype html>".Length + options.DocumentOutput.NewLine.Length : 0L);
            }

            long MeasureSerializedHtmlCharacters(INode node) {
                using var countingWriter = new CountingHtmlWriter();
                node.ToHtml(countingWriter, HtmlMarkupFormatter.Instance);
                return countingWriter.CharacterCount;
            }

            long GetBase64ImageOutputCharacters(long imageBytes, string mime) {
                long base64Characters = imageBytes > (long.MaxValue / 4L) * 3L
                    ? long.MaxValue
                    : ((imageBytes + 2L) / 3L) * 4L;
                long prefixCharacters = "data:;base64,".Length + mime.Length;
                return SaturatingAdd(prefixCharacters, base64Characters);
            }

            void ReserveImageOutputCharacters(
                long imageOutputCharacters,
                ref long reservedImageOutputCharacters,
                string message,
                string source) {
                if (imageOutputCharacters <= reservedImageOutputCharacters) return;
                ReserveOutputCharacters(
                    htmlDoc,
                    imageOutputCharacters - reservedImageOutputCharacters,
                    message,
                    source);
                reservedImageOutputCharacters = imageOutputCharacters;
            }

            int imageFileCount = 0;
            // Files are numbered in document order, so two images with the same name never collide.
            string WriteImageFile(WordImage image) {
                string name = image.FileName ?? string.Empty;
                string extension = Path.GetExtension(name).TrimStart('.').ToLowerInvariant();
                OfficeImageFormat format = OfficeImageInfo.FromContentType(image.ContentType);
                if (format != OfficeImageFormat.Unknown && format != OfficeImageReader.FromExtension(name)) {
                    extension = OfficeImageInfo.GetDefaultExtension(format).TrimStart('.');
                }
                if (extension.Length == 0 || !extension.All(character => character is >= 'a' and <= 'z' or >= '0' and <= '9')) extension = "png";
                byte[] bytes = ReadEmbeddedImageBytes(image, name);
                ReportPictureInBrowsers(bytes);
                if (IsMetafileImage(image) && TryConvertMetafile(bytes, out byte[] svg)) {
                    bytes = svg;
                    extension = "svg";
                }
                string fileName = options.ImageFileNamePrefix + (++imageFileCount).ToString(CultureInfo.InvariantCulture) + "." + extension;
                global::OfficeIMO.Core.Internal.OfficeConversionAssets.WriteFile(Path.Combine(options.ImageDirectory!, fileName),
                    output => output.Write(bytes, 0, bytes.Length));
                return (options.ImagePathPrefix ?? string.Empty) + Uri.EscapeDataString(fileName);
            }

            void ReportPictureInBrowsers(byte[] picture) {
                if (OfficeImageReader.CreateBrowserPictureDiagnostic(picture, "word:document", cancellationToken) is { } finding) {
                    options.ConversionReport.Add("OfficeIMO.Word.Html", finding.Code, finding.Message, finding.Severity, finding.Location, null, finding.LossKind);
                }
            }

            // A browser cannot show a metafile at all, so a picture drawn in part is still written as SVG and reported.
            bool TryConvertMetafile(byte[] metafile, out byte[] svg) {
                if (!global::OfficeIMO.Drawing.OfficeMetafileSvgConverter.TryConvert(metafile, out svg, out string? omitted, cancellationToken)) {
                    AddExportDiagnostic(options, "word-image-metafile-not-converted",
                        "An EMF or WMF picture could not be converted to SVG, so it is written as a metafile that browsers do not display.",
                        OfficeConversionLossKind.Omission);
                    return false;
                }
                if (omitted != null) ReportMetafileOmission(options, omitted);
                return true;
            }

            byte[] ReadEmbeddedImageBytes(WordImage image, string source, string? base64Mime = null) {
                using Stream input = image.OpenRead();
                long reservedImageOutputCharacters = 0;
                if (input.CanSeek && input.Length > options.MaxEmbeddedImageBytes) {
                    ThrowExportLimitExceeded(options, "word-image-size-limit-exceeded", "A Word image exceeds the configured per-image HTML export limit.", source, input.Length, options.MaxEmbeddedImageBytes);
                }
                if (input.CanSeek && input.Length > options.MaxTotalEmbeddedImageBytes - embeddedImageBytes) {
                    ThrowExportLimitExceeded(options, "word-image-total-size-limit-exceeded", "Embedded Word images exceed the configured aggregate HTML export limit.", source, SaturatingAdd(embeddedImageBytes, input.Length), options.MaxTotalEmbeddedImageBytes);
                }
                if (base64Mime != null && input.CanSeek) {
                    ReserveImageOutputCharacters(
                        GetBase64ImageOutputCharacters(input.Length, base64Mime),
                        ref reservedImageOutputCharacters,
                        "An embedded Word image cannot fit within the configured HTML output-character limit.",
                        source);
                }

                int capacity = input.CanSeek && input.Length <= int.MaxValue ? (int)input.Length : 0;
                using var output = new MemoryStream(capacity);
                byte[] buffer = new byte[81920];
                long imageBytes = 0;
                int read;
                while ((read = input.Read(buffer, 0, buffer.Length)) > 0) {
                    long nextImageBytes = imageBytes + read;
                    if (nextImageBytes > options.MaxEmbeddedImageBytes) {
                        ThrowExportLimitExceeded(options, "word-image-size-limit-exceeded", "A Word image exceeds the configured per-image HTML export limit.", source, nextImageBytes, options.MaxEmbeddedImageBytes);
                    }
                    if (nextImageBytes > options.MaxTotalEmbeddedImageBytes - embeddedImageBytes) {
                        ThrowExportLimitExceeded(options, "word-image-total-size-limit-exceeded", "Embedded Word images exceed the configured aggregate HTML export limit.", source, SaturatingAdd(embeddedImageBytes, nextImageBytes), options.MaxTotalEmbeddedImageBytes);
                    }
                    if (base64Mime != null) {
                        ReserveImageOutputCharacters(
                            GetBase64ImageOutputCharacters(nextImageBytes, base64Mime),
                            ref reservedImageOutputCharacters,
                            "An embedded Word image cannot fit within the configured HTML output-character limit.",
                            source);
                    }
                    output.Write(buffer, 0, read);
                    imageBytes = nextImageBytes;
                }

                embeddedImageBytes += imageBytes;
                if (base64Mime != null) {
                    ReserveImageOutputCharacters(
                        GetBase64ImageOutputCharacters(imageBytes, base64Mime),
                        ref reservedImageOutputCharacters,
                        "An embedded Word image cannot fit within the configured HTML output-character limit.",
                        source);
                }
                // The stream is sized from the part, so its buffer is usually exactly the image and needs no copy.
                return output.Length == output.Capacity ? output.GetBuffer() : output.ToArray();
            }

            long SaturatingAdd(long left, long right) => left > long.MaxValue - right ? long.MaxValue : left + right;

            var head = htmlDoc.Head ?? throw new InvalidOperationException("HTML document missing head element.");
            var body = htmlDoc.Body ?? throw new InvalidOperationException("HTML document missing body element.");

            RegisterOutputConstructionBudget(
                htmlDoc,
                options,
                SaturatingAdd(MeasureCurrentHtmlCharacters(), exportInspection.OutputConstructionCharacters));

            AppendHeadMetadata(document, htmlDoc, head, options, cancellationToken);

            var bodyStyles = new List<string>();
            if (!string.IsNullOrEmpty(options.FontFamily)) bodyStyles.Add($"font-family:{FontFamilyCss(options.FontFamily!)}");
            // A font that most runs repeat directly goes on body once; runs then name only a font that differs.
            // A fragment is written without body, so there every run keeps its own font.
            bool bodyCarriesFont = options.DocumentOutput.Shell == OfficeHtmlShell.Document;
            string? dominantRunFont = bodyCarriesFont && options.IncludeFontStyles && string.IsNullOrEmpty(options.FontFamily)
                ? FindDominantRunFont(document)
                : null;
            string? normalStyleFont = dominantRunFont == null ? null : ResolveStyleFont(document, document.ResolveBuiltInStyleId("Normal"));
            if (dominantRunFont != null) bodyStyles.Add($"font-family:{FontFamilyCss(dominantRunFont)}");
            // The spacing the page's paragraph rule gives a p, and the line spacing and line height its body rule gives,
            // when the page has the rules.
            (int Before, int After)? pageParagraphSpacing = null;
            OfficeLineSpacing? pageLineSpacing = null;
            double? pageLineHeight = null;
            bool inlineSpacing = options.IncludeParagraphSpacingStyles && options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None &&
                (options.DocumentOutput.Shell == OfficeHtmlShell.Fragment || options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.Inline);
            if (options.IncludeParagraphSpacingStyles && !inlineSpacing && options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None) {
                pageParagraphSpacing = DefaultParagraphSpacing(document);
                pageLineSpacing = DefaultLineSpacing(document);
                if (pageLineSpacing.Value.MultipleValue is double pageMultiple && pageMultiple > 0) {
                    double styledLineHeight = WordLineHeight.ToCssLineHeight(pageMultiple,
                        WordLineHeight.GetSingleLineRatio(GetStyledBodyFont(document, options)));
                    pageLineHeight = dominantRunFont == null
                        ? styledLineHeight
                        : WordLineHeight.ToCssLineHeight(pageMultiple, WordLineHeight.GetSingleLineRatio(dominantRunFont));
                    // The stylesheet spaces lines in the default paragraph style's font; a body that carries another
                    // font spaces them in its own.
                    if (pageLineHeight.Value != styledLineHeight) {
                        bodyStyles.Add("line-height:" + pageLineHeight.Value.ToString("0.####", CultureInfo.InvariantCulture));
                    }
                }
            }
            // The page colour (w:background) fills the canvas behind the drawn pages, as Word shows it.
            if (options.IncludeSectionMetadata && document.Settings.BackgroundColor is { } pageColor) bodyStyles.Add("background-color:#" + pageColor.ToRgbHex().ToLowerInvariant());
            if (bodyStyles.Count > 0) {
                SetOutputAttribute(
                    htmlDoc,
                    body,
                    "style",
                    string.Join(";", bodyStyles),
                    "DocumentFontStyle");
            }

            // The section being written, whose text column sizes its tables.
            WordSection? currentSection = null;
            // The width of one column while a section's body flows through its columns, which then sizes
            // its tables and tab stops in place of the page's text column.
            int? currentColumnWidthTwips = null;
            // The tables and text box stories being written, one inside another. A text box story starts its own table
            // nesting, so the stories count toward the table nesting limit too, which bounds the recursion through them.
            int containerDepth = 0;
            int storyDepth = 0;
            // Runs with no font of their own still follow Normal when body now carries another font.
            string? undirectedRunFont = dominantRunFont != null &&
                normalStyleFont != null &&
                !string.Equals(normalStyleFont, dominantRunFont, StringComparison.OrdinalIgnoreCase)
                ? normalStyleFont
                : null;
            var ownStyleFonts = new Dictionary<(string StyleId, string Type), string?>();

            string? OwnStyleFont(string? styleId, string type) {
                if (string.IsNullOrEmpty(styleId)) return null;
                if (!ownStyleFonts.TryGetValue((styleId!, type), out string? font)) {
                    font = ResolveOwnStyleFont(document, styleId, type);
                    ownStyleFonts[(styleId!, type)] = font;
                }
                return font;
            }

            // The font a run's span names, or null when the run renders in the font it inherits from body.
            // A style font counts as inherited only where its class is written; otherwise the run names it.
            string? RunFontCss(IElement parent, WordParagraph para, WordParagraph run, bool wrappedInCode, bool characterClassEmitted) {
                string? direct = run.FontFamily;
                string? bodyFont = !bodyCarriesFont ? null
                    : string.IsNullOrEmpty(options.FontFamily) ? dominantRunFont : options.FontFamily;
                if (bodyFont == null) return direct ?? (string.IsNullOrEmpty(options.FontFamily) ? null : options.FontFamily);

                string? paragraphFont = OwnStyleFont(para.StyleId, "paragraph");
                string? paragraphClass = paragraphFont != null && options.IncludeParagraphClasses
                    ? GetSafeStyleClassName(para.StyleId)
                    : null;
                bool paragraphClassEmitted = false;
                bool inheritsBody = !wrappedInCode;
                for (IElement? ancestor = parent; inheritsBody && ancestor != null; ancestor = ancestor.ParentElement) {
                    switch (ancestor.LocalName) {
                        case "h1": case "h2": case "h3": case "h4": case "h5": case "h6":
                        case "pre": case "code": case "nav":
                            inheritsBody = false;
                            break;
                    }
                    // List items and definition terms carry no paragraph class.
                    if (paragraphClass != null && !paragraphClassEmitted && ancestor.ClassList.Contains(paragraphClass)) {
                        paragraphClassEmitted = true;
                    }
                }
                // A paragraph class that names a font supplies it to runs without one, even when it matches body.
                if (inheritsBody && paragraphClassEmitted &&
                    (direct == null || !string.Equals(paragraphFont, direct, StringComparison.OrdinalIgnoreCase))) {
                    inheritsBody = false;
                }
                string? characterFont = OwnStyleFont(run.CharacterStyleId, "character");
                bool characterClassSuppliesFont = characterClassEmitted && characterFont != null;
                if (inheritsBody && characterClassSuppliesFont) {
                    inheritsBody = false;
                }

                if (direct == null) {
                    // The export-wide font is forced on every run whose context names another font.
                    if (!string.IsNullOrEmpty(options.FontFamily)) return inheritsBody ? null : options.FontFamily;
                    // A character style's font wins over its context's; without its class the run names it.
                    if (!inheritsBody) return wrappedInCode || characterClassSuppliesFont ? null : characterFont;
                    // A style font whose class is not written goes on the run, unless body already carries it.
                    string? styleFont = (characterClassSuppliesFont ? null : characterFont) ?? (paragraphClassEmitted ? null : paragraphFont);
                    if (styleFont == null) return undirectedRunFont;
                    return string.Equals(styleFont, bodyFont, StringComparison.OrdinalIgnoreCase) ? null : styleFont;
                }
                return inheritsBody && string.Equals(direct, bodyFont, StringComparison.OrdinalIgnoreCase) ? null : direct;
            }

            Stack<IElement> listStack = new Stack<IElement>();
            Stack<IElement> itemStack = new Stack<IElement>();
            Stack<int> listNumberStack = new Stack<int>();

            List<(int Number, WordFootnote Note)> footnotes = new();
            List<(int Number, WordEndnote Note)> endnotes = new();
            List<(int Number, WordComment Comment)> comments = new();
            Dictionary<long, int> footnoteMap = new();
            Dictionary<long, int> endnoteMap = new();
            var noteMarks = new NoteMarks(document);
            IReadOnlyList<WordComment> documentComments = options.IncludeComments ? document.Comments : Array.Empty<WordComment>();
            Dictionary<string, WordComment> commentsById = options.IncludeComments
                ? documentComments
                    .Where(comment => !string.IsNullOrEmpty(comment.Id))
                    .ToDictionary(comment => comment.Id!, comment => comment, StringComparer.OrdinalIgnoreCase)
                : new Dictionary<string, WordComment>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, int> commentMap = new(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, WordComment> commentsByParaId = IndexCommentsByParaId(commentsById.Values);
            var listedCommentRoots = new HashSet<WordComment>();
            Dictionary<OfficeXmlNode, string[]>? commentRanges = null;

            HashSet<string> paragraphStyles = new();
            HashSet<string> runStyles = new();
            var listDefinitions = new HtmlListDefinitions();
            var pictureBullets = new HtmlPictureBullets(document, options);
            int formListIndex = 0;
            // The text boxes a paragraph's runs anchored, handed from AppendRuns to AppendParagraph, which places them
            // beside the paragraph element because a paragraph cannot hold a block.
            List<(IElement Box, bool Anchored)>? pendingParagraphTextBoxes = null;

            void CloseLists() {
                while (listStack.Count > 0) {
                    listStack.Pop();
                }
                while (itemStack.Count > 0) {
                    itemStack.Pop();
                }
                while (listNumberStack.Count > 0) {
                    listNumberStack.Pop();
                }
            }


            int imageFilterCount = 0;
            // A drop cap is a framed paragraph of its own in Word; its letters open the paragraph after it.
            WordParagraph? pendingDropCap = null;
            WordParagraph? dropCapOwner = null;
            bool overStylesheet = WritesTextOverStylesheet(options);
            TextLook bodyLook = overStylesheet ? StylesheetLook : StyleTextLook(document, null);
            string? pageAlignment = WritesPageTextRules(options) ? AlignmentCss(DefaultParagraphSources(document)) : null;
            var paragraphLooks = new Dictionary<string, TextLook>(StringComparer.Ordinal);

            TextLook OwnStyleLook(string? styleId) {
                if (!paragraphLooks.TryGetValue(styleId ?? string.Empty, out TextLook look)) paragraphLooks[styleId ?? string.Empty] = look = StyleTextLook(document, styleId);
                return look;
            }

            // Only a table style adds to the look a paragraph style gives.
            TextLook ParagraphLook(WordParagraph para) =>
                para.ParagraphNode.Ancestor(WordXml.W, "tc").Exists ? ParagraphTextLook(para) : OwnStyleLook(para.StyleId);

            // A heading's page rule or a style class already gives the text its paragraph style's look.
            bool CarriesStyle(WordParagraph para, int headingLevel) =>
                headingLevel > 0 || options.IncludeParagraphClasses && !string.IsNullOrEmpty(para.StyleId);

            // What a paragraph's styles change on its text, over what the page already gives it.
            List<string> InheritedTextCss(IElement? parent, WordParagraph para, int headingLevel) {
                TextLook look = ParagraphLook(para);
                TextLook inherited = headingLevel > 0 && overStylesheet && !(options.IncludeParagraphClasses && !string.IsNullOrEmpty(para.StyleId))
                    ? StylesheetLook with { HalfPoints = -1, Bold = !look.Bold }
                    : CarriesStyle(para, headingLevel) ? OwnStyleLook(para.StyleId) : bodyLook;
                if (headingLevel == 0) {
                    // A cell already has the bold and colour its table style gives it.
                    if (ContainerDeclaration(parent, "font-weight:") is { } weight) inherited = inherited with { Bold = weight == "bold" };
                    if (ContainerDeclaration(parent, "font-style:") is { } slant) inherited = inherited with { Italic = slant == "italic" };
                    if (ContainerDeclaration(parent, "color:") is { } color) inherited = inherited with { Color = color.TrimStart('#').ToLowerInvariant() };
                }
                return TextLookCss(look, inherited, options);
            }

            string? InheritedAlignmentCss(IElement parent, WordParagraph para, int headingLevel) {
                string? alignment = AlignmentCss(WordRunFormatting.EnumerateEffectiveParagraphPropertySources(para));
                string? inherited = null;
                for (IElement? container = parent; container != null && inherited == null; container = container.ParentElement) {
                    inherited = ContainerDeclaration(container, "text-align:");
                }
                inherited ??= pageAlignment;
                // Without page rules a heading writes its alignment itself.
                if (options.IncludeParagraphClasses ? CarriesStyle(para, 0) && parent.LocalName != "li" : headingLevel > 0 && WritesPageTextRules(options)) {
                    inherited = AlignmentCss(WordRunFormatting.GetStyleChain(WordRunFormatting.GetStylesRoot(document), para.StyleId, "paragraph")
                        .Select(style => style.WChild("pPr"))) ?? inherited;
                }
                return (alignment ?? "left") == (inherited ?? "left") ? null : alignment ?? "left";
            }

            static string? ContainerDeclaration(IElement? container, string property) =>
                container?.LocalName is "td" or "th" or "li"
                    ? container.GetAttribute("style")?.Split(';').LastOrDefault(declaration => declaration.StartsWith(property, StringComparison.Ordinal))?.Substring(property.Length)
                    : null;

            void AddStyle(IElement element, List<string> css) {
                if (css.Count == 0) return;
                string? style = element.GetAttribute("style");
                SetOutputAttribute(htmlDoc, element, "style", (string.IsNullOrEmpty(style) ? string.Empty : style + ";") + string.Join(";", css), "Paragraph:style");
            }

            void AppendRuns(IElement parent, WordParagraph para, bool processNotes = true) {
                if (pendingDropCap != null && dropCapOwner != null && SameParagraphElement(para, dropCapOwner)) {
                    WordParagraph dropCap = pendingDropCap;
                    pendingDropCap = null;
                    dropCapOwner = null;
                    IElement dropCapElement = CreateDropCapElement(htmlDoc, dropCap);
                    if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(dropCap.StyleId)) {
                        // The frame's paragraph style can carry the letters' size.
                        SetOutputAttribute(dropCapElement, "class", dropCapElement.GetAttribute("class") + " " + GetSafeStyleClassName(dropCap.StyleId), "DropCap:class");
                        paragraphStyles.Add(dropCap.StyleId!);
                    }
                    // Attached first, so its runs resolve fonts against the paragraph they open.
                    parent.AppendChild(dropCapElement);
                    AppendRuns(dropCapElement, dropCap);
                }
                // A list item holds its nested items too, so its paragraph style's look goes on its runs.
                bool lookOnParagraph = parent.LocalName != "li" && (options.IncludeParagraphClasses || !parent.ClassList.Contains("word-drop-cap"));
                TextLook paragraphLook = ParagraphLook(para);
                if (lookOnParagraph && parent.LocalName is "figcaption" or "caption" or "dt" or "dd") AddStyle(parent, InheritedTextCss(null, para, 0));
                AppendAdditionalBookmarkAnchors(parent, para, options);
                bool controlsAsContent = options.ContentControlPolicy == WordContentControlExportPolicy.VisibleContent;
                var runs = para.GetRuns(controlsAsContent ? WordContentControlExpansion.All : WordContentControlExpansion.Pictures).ToList();
                List<OfficeXmlNode> paragraphChildren = WordConverterNodes.ChildNodesIncludingMarkup(para.Node());
                IReadOnlyList<WordEquationOccurrence> equations = VisibleEquations(htmlDoc, para, options);
                // The equations covering each paragraph child, built once instead of filtered for every run.
                List<WordEquationOccurrence>?[]? equationsByChild = null;
                if (equations.Count > 0) {
                    equationsByChild = new List<WordEquationOccurrence>?[paragraphChildren.Count];
                    foreach (WordEquationOccurrence equation in equations) {
                        int last = Math.Min(equation.EndChildIndex, paragraphChildren.Count - 1);
                        for (int index = Math.Max(equation.StartChildIndex, 0); index <= last; index++) {
                            (equationsByChild[index] ??= new List<WordEquationOccurrence>()).Add(equation);
                        }
                    }
                }
                IReadOnlyList<WordEquationOccurrence> CoveringEquations(int childIndex) =>
                    equationsByChild != null && childIndex >= 0 && childIndex < equationsByChild.Length && equationsByChild[childIndex] is { } covering
                        ? covering
                        : Array.Empty<WordEquationOccurrence>();
                List<INode> nodes = new();
                int nextEquation = 0;
                var expandedEquationContainers = new HashSet<OfficeXmlNode>();
                bool inQuote = false;
                IElement? quote = null;
                List<(IElement Box, bool Anchored)>? textBoxes = null;

                // Breaks between a run's text are written in their place: a line break as
                // <br>, a column or page break as the block that starts the next column or page.
                static bool HasTextLineBreaks(WordParagraph run) =>
                    run.Break != null && (run.Text.IndexOf('\n') >= 0 || run.GetNonTextBreakPositions() is { Count: > 0 });

                INode ApplyRunStyleDecorations(WordParagraph run, string? styleId, INode node, string source) {
                    OfficeXmlNode direct = run.RunPropertiesNode();
                    // The character style's underline and position win over the paragraph style's; strikes set by both cancel out.
                    bool ofParagraph = styleId == para.StyleId;
                    bool FromCharacterStyle(string name) => ofParagraph && StyleProperty(run.CharacterStyleId, "character", name).Exists;
                    bool Cancels(string name) => IsExplicitlyDisabled(direct.WChild(name)) ||
                        StyleProperty(run.CharacterStyleId, "character", name).IsOn() && StyleProperty(para.StyleId, "paragraph", name).IsOn();
                    return ApplyStyleDefinitionTextDecorations(document, htmlDoc, styleId, node, source,
                        suppressUnderline: direct.WChild("u").WVal() != null || FromCharacterStyle("u"),
                        suppressStrike: Cancels("strike"),
                        suppressDoubleStrike: Cancels("dstrike"),
                        suppressVerticalPosition: direct.WChild("vertAlign").WVal() != null || FromCharacterStyle("vertAlign"));
                }

                OfficeXmlNode StyleProperty(string? styleId, string type, string name) {
                    if (string.IsNullOrEmpty(styleId)) return OfficeXmlNode.None;
                    foreach (OfficeXmlNode properties in StyleTextSources(document, styleId, type)) {
                        if (properties.WChild(name) is { Exists: true } property) return property;
                    }
                    return OfficeXmlNode.None;
                }

                INode CreateRunTextNode(WordParagraph run) {
                    if (!HasTextLineBreaks(run)) return htmlDoc.CreateTextNode(run.Text);
                    string text = run.Text;
                    IReadOnlyDictionary<int, WordBreakType>? nonTextBreaks = run.GetNonTextBreakPositions();
                    IDocumentFragment content = htmlDoc.CreateDocumentFragment();
                    int start = 0;
                    for (int index = 0; index <= text.Length; index++) {
                        bool lineBreak = index < text.Length && text[index] == '\n';
                        WordBreakType type = default;
                        bool blockBreak = index < text.Length && nonTextBreaks != null && nonTextBreaks.TryGetValue(index, out type);
                        if (index < text.Length && !lineBreak && !blockBreak) continue;
                        if (index > start) content.AppendChild(htmlDoc.CreateTextNode(text.Substring(start, index - start)));
                        if (index == text.Length) break;
                        // Each break was counted as a character of text; its element is counted on its own.
                        ReleaseOutputCharacters(htmlDoc, 1);
                        content.AppendChild(!blockBreak ? CreateOutputElement(htmlDoc, "br")
                            : type == WordBreakType.Column ? CreateColumnBreakElement(htmlDoc) : CreatePageBreakElement(htmlDoc));
                        start = index + 1;
                    }
                    return content;
                }

                void AppendNode(INode node) {
                    if (inQuote && quote != null) {
                        quote.AppendChild(node);
                    } else {
                        nodes.Add(node);
                    }
                }

                bool AppendRunArtifacts(WordParagraph run, List<INode> target, OfficeXmlNode artifactElement = default,
                    Func<OfficeXmlNode, bool>? visible = null) {
                    bool includeAll = artifactElement.IsNone;
                    if ((includeAll || artifactElement.IsW("footnoteReference") || artifactElement.IsW("endnoteReference")) &&
                        TryAppendNoteReference(htmlDoc, run, options, processNotes, target, footnotes, footnoteMap, endnotes, endnoteMap, noteMarks, artifactElement, visible)) {
                        return true;
                    }

                    bool commentArtifact = artifactElement.IsW("commentReference") && artifactElement.IsModelElement();
                    if ((includeAll || commentArtifact) &&
                        TryAppendCommentReference(htmlDoc, run, options, commentsById, commentsByParaId, comments, listedCommentRoots, commentMap, target,
                            commentArtifact ? artifactElement : default)) {
                        return true;
                    }

                    if ((includeAll || artifactElement.IsW("drawing") || artifactElement.IsW("pict") || artifactElement.Is(WordXml.Mc, "AlternateContent") ||
                        artifactElement.NamespaceId == WordXml.V) && HasGraphicContent(run)) {
                        bool appendedDrawing = false;
                        foreach (WordTextBox textBox in run.GetTextBoxes()) {
                            if (!includeAll && !HostsTextBox(artifactElement, textBox)) continue;
                            (textBoxes ??= new()).Add((CreateTextBoxElement(textBox), IsAnchoredTextBox(textBox)));
                            appendedDrawing = true;
                        }
                        foreach (WordShape shape in run.EnumerateShapes()) {
                            if (!includeAll && !HostsDrawing(artifactElement, shape.VmlShapeNode.IsNone ? shape.ShapeDrawingNode : shape.VmlShapeNode)) continue;
                            if (CreateShapeImage(htmlDoc, shape, options, ref embeddedImageBytes, document) is { } shapeImage) target.Add(shapeImage);
                            appendedDrawing = true;
                        }
                        if (run.ShapeGroup is { } shapeGroup && (includeAll || HostsDrawing(artifactElement, shapeGroup.DrawingNode))) {
                            if (CreateShapeGroupElement(run, shapeGroup.DrawingNode) is { } groupElement) {
                                if (groupElement.Block) (textBoxes ??= new()).Add((groupElement.Element, groupElement.Anchored));
                                else target.Add(groupElement.Element);
                            }
                            appendedDrawing = true;
                        }
                        foreach (OfficeXmlNode content in run.EffectiveRunContentNodes()) {
                            if (!WordSmartArt.IsDiagram(content) || !includeAll && !HostsDrawing(artifactElement, content)) continue;
                            if (CreateSmartArtElement(run, content) is { } diagram) {
                                if (diagram.Block) (textBoxes ??= new()).Add((diagram.Element, diagram.Anchored));
                                else target.Add(diagram.Element);
                            }
                            appendedDrawing = true;
                        }
                        if (appendedDrawing) return true;
                    }

                    // The runs of an expanded control come to the run loop on their own. Only a check box, list or
                    // date control that an equation's container holds reaches here whole, so it shows its content.
                    if (controlsAsContent && (includeAll || WordConverterNodes.IsInlineContentControl(artifactElement)) &&
                        run.SdtRunNode().WChild("sdtContent") is { Exists: true } shownContent && !run.IsPictureControl) {
                        target.AddRange(CreateExpandedEquationContainerNodes(shownContent, Array.Empty<WordEquationOccurrence>(), run));
                        return true;
                    }

                    if ((includeAll || WordConverterNodes.IsInlineContentControl(artifactElement)) && run.IsCheckBox && run.CheckBox != null) {
                        target.Add(CreateCheckBoxInput(htmlDoc, run.CheckBox));
                        return true;
                    }

                    if ((includeAll || WordConverterNodes.IsInlineContentControl(artifactElement)) && run.IsDropDownList && run.DropDownList != null) {
                        target.Add(CreateDropDownListSelect(htmlDoc, run.DropDownList, VisibleText(htmlDoc, run.GetControlRuns(), options)));
                        return true;
                    }

                    if ((includeAll || WordConverterNodes.IsInlineContentControl(artifactElement)) && run.IsComboBox && run.ComboBox != null) {
                        formListIndex++;
                        target.AddRange(CreateComboBoxNodes(htmlDoc, run.ComboBox, formListIndex, VisibleText(htmlDoc, run.GetControlRuns(), options)));
                        return true;
                    }

                    if ((includeAll || WordConverterNodes.IsInlineContentControl(artifactElement)) && run.IsDatePicker && run.DatePicker != null) {
                        target.Add(CreateDatePickerInput(htmlDoc, run.DatePicker));
                        return true;
                    }

                    if ((includeAll || WordConverterNodes.IsInlineContentControl(artifactElement)) && run.IsStructuredDocumentTag && run.StructuredDocumentTag != null && !run.IsPictureControl && !run.IsRepeatingSection) {
                        target.Add(CreateStructuredDocumentTagInput(htmlDoc, run.StructuredDocumentTag, VisibleText(htmlDoc, run.GetControlRuns(), options)));
                        return true;
                    }

                    if (HasExtendedChart(artifactElement.Exists ? artifactElement : includeAll ? run.RunNode() : default)) {
                        AddExportDiagnostic(options, OfficeDiagnosticCodes.UnsupportedChart, "An extended Office chart has no supported HTML image projection.",
                            OfficeConversionLossKind.Omission);
                        return true;
                    }
                    if ((includeAll || artifactElement.IsW("drawing")) &&
                        (artifactElement.IsW("drawing") &&
                            WordConverterNodes.DrawingOwnsChart(artifactElement)
                            ? WordConverterNodes.ChartView(run, artifactElement) : includeAll ? run.Chart : null) is WordChart chart) {
                        IElement? chartImage = CreateChartImage(htmlDoc, chart, options, ref embeddedImageBytes);
                        if (chartImage != null) target.Add(chartImage);
                        return true;
                    }

                    if ((includeAll || artifactElement.IsW("drawing") || artifactElement.Is(WordXml.V, "imagedata")) &&
                        (artifactElement.IsW("drawing") &&
                            artifactElement.DescendantElements(WordXml.Pic, "pic").Any(WordConverterNodes.IsModelElement)
                            ? run._document.ImageView(artifactElement)
                            : artifactElement.Is(WordXml.V, "imagedata") &&
                                artifactElement.Ancestors().FirstOrDefault(ancestor => ancestor.Is(WordXml.V, "shape")) is { Exists: true } vmlShape &&
                                vmlShape.IsModelElement() &&
                                run.RunNode().Exists
                                ? WordConverterNodes.VmlImageView(run, vmlShape)
                                : includeAll ? run.Image : null) is WordImage imgObj) {
                        // SVG pictures are written as images like any other, never inlined: a browser runs no script inside an
                        // image and the picture's ids stay out of the page.
                        var img = (IHtmlImageElement)CreateOutputElement(htmlDoc, "img");
                        if (TryGetLinkedImageSource(imgObj, options, out string? linkedSource)) {
                            if (linkedSource != null) {
                                SetOutputAttribute(htmlDoc, img, "src", linkedSource, "Image:src");
                            }
                        } else if (options.ImageExportMode == OfficeImageExportMode.Files) {
                            SetOutputAttribute(htmlDoc, img, "src", WriteImageFile(imgObj), "Image:src");
                        } else if (IsMetafileImage(imgObj)) {
                            // A browser cannot show a metafile, so it is drawn as SVG; its size is only known once converted.
                            byte[] metafileBytes = ReadEmbeddedImageBytes(imgObj, imgObj.FileName ?? "image");
                            string metafileMime = string.IsNullOrWhiteSpace(imgObj.ContentType)
                                ? MimeFromFileName(imgObj.FileName ?? string.Empty)
                                : imgObj.ContentType;
                            if (TryConvertMetafile(metafileBytes, out byte[] svg)) {
                                metafileBytes = svg;
                                metafileMime = "image/svg+xml";
                            }
                            SetOutputAttribute(htmlDoc, img, "src", Base64DataUri("data:" + metafileMime + ";base64,", metafileBytes), "Image:src");
                        } else {
                            var mime = string.IsNullOrWhiteSpace(imgObj.ContentType)
                                ? MimeFromFileName(imgObj.FileName ?? string.Empty)
                                : imgObj.ContentType;
                            var bytes = ReadEmbeddedImageBytes(imgObj, imgObj.FileName ?? "image", mime);
                            ReportPictureInBrowsers(bytes);
                            string src = Base64DataUri("data:" + mime + ";base64,", bytes);
                            SetOutputAttributeAfterValueReservation(htmlDoc, img, "src", src, "Image:src");
                        }
                        if (imgObj.Width is { } displayWidth) {
                            SetOutputAttribute(img, "width", ((int)Math.Round(displayWidth.ToPixels())).ToString(CultureInfo.InvariantCulture), "Image:width");
                        }
                        if (imgObj.Height is { } displayHeight) {
                            SetOutputAttribute(img, "height", ((int)Math.Round(displayHeight.ToPixels())).ToString(CultureInfo.InvariantCulture), "Image:height");
                        }
                        // The responsive stylesheet sets height:auto. Keep the Word frame ratio even
                        // when the SVG has different intrinsic dimensions.
                        if (OfficeImageInfo.FromContentType(imgObj.ContentType) == OfficeImageFormat.Svg &&
                            imgObj.Width is { } svgWidth && imgObj.Height is { } svgHeight &&
                            svgWidth.ToPixels() > 0 && svgHeight.ToPixels() > 0) {
                            SetOutputAttribute(htmlDoc, img, "style", "aspect-ratio:" + FormatImageEffectNumber(svgWidth.ToPixels()) +
                                "/" + FormatImageEffectNumber(svgHeight.ToPixels()), "Image:aspectRatio");
                        }
                        if (!string.IsNullOrEmpty(imgObj.AltText)) {
                            SetOutputAttribute(img, "alt", imgObj.AltText!, "Image:alt");
                        }
                        if (!string.IsNullOrEmpty(imgObj.AltTextTitle)) {
                            SetOutputAttribute(img, "title", imgObj.AltTextTitle!, "Image:title");
                        }
                        IElement imgFrame = ApplyImageEffects(htmlDoc, img, imgObj, options, ref imageFilterCount, target);
                        ApplyFloatingImageLayout(htmlDoc, imgFrame, imgObj, run._document);
                        ApplyImageReviewMetadata(img, imgObj, options);
                        target.Add(imgFrame);
                        return true;
                    }

                    bool appendedBreak = false;
                    if (artifactElement.IsW("br") && artifactElement.WAttr("type") == "column") {
                        target.Add(CreateColumnBreakElement(htmlDoc));
                        return true;
                    }
                    if (artifactElement.IsW("cr") || artifactElement.IsW("br")) {
                        target.Add(artifactElement.IsW("br") && artifactElement.WAttr("type") == "page"
                            ? CreatePageBreakElement(htmlDoc) : CreateOutputElement(htmlDoc, "br"));
                        return true;
                    }
                    // Breaks between the run's text are written with the text, in their place.
                    if (includeAll && run.Break != null && run.PageBreak == null && !HasTextLineBreaks(run)) {
                        target.Add(CreateOutputElement(htmlDoc, "br"));
                        appendedBreak = true;
                    }
                    if (TryCreateRubyNode(htmlDoc, run, options, out var rubyNode)) {
                        // Ruby text without a font of its own follows the run's font, as other runs do.
                        if (options.IncludeFontStyles && RunFontCss(parent, para, run, wrappedInCode: false, characterClassEmitted: false) is { } rubyFont) {
                            var rubySpan = CreateOutputElement(htmlDoc, "span");
                            SetOutputAttribute(htmlDoc, rubySpan, "style", $"font-family:{FontFamilyCss(rubyFont)}", "RubyRunFormatting:font");
                            rubySpan.AppendChild(rubyNode);
                            rubyNode = rubySpan;
                        }
                        target.Add(rubyNode);
                        return true;
                    }

                    return appendedBreak && string.IsNullOrEmpty(run.Text);
                }

                List<INode> CreateExpandedEquationContainerNodes(
                    OfficeXmlNode container,
                    IReadOnlyList<WordEquationOccurrence> coveringEquations,
                    WordParagraph fallbackRun,
                    IReadOnlyList<OfficeXmlNode>? visibleRunChildren = null) {
                    var expandedNodes = new List<INode>();
                    HashSet<OfficeXmlNode>? visibleChildren = visibleRunChildren == null
                        ? null : new HashSet<OfficeXmlNode>(visibleRunChildren);
                    IElement? hyperlinkNode = container.IsW("hyperlink") && container.IsModelElement()
                        ? CreateEquationHyperlinkNode(
                            htmlDoc,
                            new WordHyperlink(para._document, para.ParagraphNode, container),
                            options)
                        : null;

                    bool Visible(OfficeXmlNode element) {
                        if (visibleRunChildren == null || element.Equals(container)) return true;
                        OfficeXmlNode directChild = element;
                        while (directChild.Parent.Exists && !directChild.Parent.Equals(container))
                            directChild = directChild.Parent;
                        return visibleChildren!.Contains(directChild);
                    }
                    // Keep the typed text when no link will replace it.
                    HashSet<OfficeXmlNode>? customMarkTexts = WordNoteLabels.CustomMarkTexts(container,
                        processNotes && options.IncludeFootnotes, processNotes && options.IncludeEndnotes, Visible);
                    bool IncludeVisibleRunElement(OfficeXmlNode element) => Visible(element) && customMarkTexts?.Contains(element) != true;
                    foreach (WordEquationContentSegment segment in WordConverterNodes.VisibleEquationContentSegments(
                        container, coveringEquations, IncludeVisibleRunElement)) {
                        WordParagraph sourceRun = segment.CreateSourceParagraph(
                            para._document,
                            para.Node(),
                            fallbackRun);
                        if (segment.Equation != null) {
                            IElement? mathNode = CreateEquationNode(htmlDoc, parent, segment.Equation, options);
                            if (mathNode != null &&
                                hyperlinkNode == null &&
                                sourceRun.IsHyperlink &&
                                sourceRun.Hyperlink != null) {
                                IElement? sourceAnchor = CreateEquationHyperlinkNode(htmlDoc, sourceRun.Hyperlink, options);
                                if (sourceAnchor != null) {
                                    sourceAnchor.AppendChild(mathNode);
                                    expandedNodes.Add(sourceAnchor);
                                    continue;
                                }
                            }
                            if (mathNode != null) expandedNodes.Add(mathNode);
                            continue;
                        }

                        if (HtmlSemanticMetadata.IsTimeDateTimeMetadataRun(sourceRun)) {
                            continue;
                        }
                        if (IsHiddenRun(htmlDoc, sourceRun) && !(segment.IsRunArtifact && segment.ArtifactNode().IsW("commentReference"))) {
                            ReportHiddenTextOmitted(htmlDoc, document, options);
                            continue;
                        }
                        if (segment.IsRunArtifact) {
                            var artifactNodes = new List<INode>();
                            AppendRunArtifacts(sourceRun, artifactNodes, segment.ArtifactNode(), Visible);
                            if (artifactNodes.Count == 0) continue;
                            if (string.Equals(sourceRun.CharacterStyleId, HtmlSemanticStyleIds.InsertedText, StringComparison.Ordinal) ||
                                string.Equals(sourceRun.CharacterStyleId, HtmlSemanticStyleIds.DeletedText, StringComparison.Ordinal)) {
                                var revision = CreateOutputElement(htmlDoc, string.Equals(sourceRun.CharacterStyleId, HtmlSemanticStyleIds.InsertedText, StringComparison.Ordinal) ? "ins" : "del");
                                foreach (var artifact in artifactNodes) revision.AppendChild(artifact);
                                artifactNodes = new List<INode> { revision };
                            }
                            IElement? sourceAnchor = hyperlinkNode == null && sourceRun.IsHyperlink && sourceRun.Hyperlink != null
                                ? CreateEquationHyperlinkNode(htmlDoc, sourceRun.Hyperlink, options) : null;
                            if (sourceAnchor != null) {
                                foreach (INode artifactNode in artifactNodes) sourceAnchor.AppendChild(artifactNode);
                                if (artifactNodes.Count > 0) expandedNodes.Add(sourceAnchor);
                            } else expandedNodes.AddRange(artifactNodes);
                            continue;
                        }
                        if (string.IsNullOrEmpty(segment.Text)) continue;
                        expandedNodes.Add(CreateEquationAdjacentTextNode(
                            htmlDoc,
                            document,
                            sourceRun,
                            segment.Text!,
                            options,
                            documentLanguage,
                            runStyles,
                            options.IncludeFontStyles ? RunFontCss(parent, para, sourceRun, wrappedInCode: false, characterClassEmitted: options.IncludeRunClasses) : null,
                            includeHyperlink: hyperlinkNode == null));
                    }

                    if (hyperlinkNode == null) return expandedNodes;
                    foreach (INode expandedNode in expandedNodes) {
                        hyperlinkNode.AppendChild(expandedNode);
                    }
                    return new List<INode> { hyperlinkNode };
                }

                INode? CreatePositionedEquationNode(WordEquationOccurrence occurrence) {
                    IElement? mathNode = CreateEquationNode(htmlDoc, parent, occurrence.Equation, options);
                    if (mathNode == null) return null;

                    if (occurrence.StartChildIndex >= 0 &&
                        occurrence.StartChildIndex < paragraphChildren.Count &&
                        paragraphChildren[occurrence.StartChildIndex] is { } hyperlink &&
                        hyperlink.IsW("hyperlink") && hyperlink.IsModelElement()) {
                        IElement? anchor = CreateEquationHyperlinkNode(
                            htmlDoc,
                            new WordHyperlink(para._document, para.ParagraphNode, hyperlink),
                            options);
                        if (anchor != null) {
                            anchor.AppendChild(mathNode);
                            return anchor;
                        }
                    }

                    return mathNode;
                }

                void AppendEquationNodesBefore(int childIndex) {
                    while (nextEquation < equations.Count && equations[nextEquation].StartChildIndex < childIndex) {
                        int equationChildIndex = equations[nextEquation].StartChildIndex;
                        if (equationChildIndex >= 0 &&
                            equationChildIndex < paragraphChildren.Count &&
                            paragraphChildren[equationChildIndex] is { Exists: true } container &&
                            WordConverterNodes.IsVisibleEquationContentContainer(container)) {
                            IReadOnlyList<WordEquationOccurrence> coveringEquations = CoveringEquations(equationChildIndex);
                            if (expandedEquationContainers.Add(container)) {
                                foreach (INode expandedNode in CreateExpandedEquationContainerNodes(container, coveringEquations, para)) {
                                    AppendNode(expandedNode);
                                }
                            }
                            while (nextEquation < equations.Count && equations[nextEquation].StartChildIndex == equationChildIndex) {
                                nextEquation++;
                            }
                            continue;
                        }

                        INode? mathNode = CreatePositionedEquationNode(equations[nextEquation++]);
                        if (mathNode != null) AppendNode(mathNode);
                    }
                }

                // Runs come in document order, so their paragraph children do too: search on from the last one found.
                int nextParagraphChild = 0;
                int ParagraphChildIndex(OfficeXmlNode container) {
                    for (int index = nextParagraphChild; index < paragraphChildren.Count; index++) {
                        if (paragraphChildren[index].Equals(container)) return nextParagraphChild = index;
                    }
                    for (int index = 0; index < nextParagraphChild; index++) {
                        if (paragraphChildren[index].Equals(container)) return nextParagraphChild = index;
                    }
                    return -1;
                }

                for (int i = 0; i < runs.Count; i++) {
                    var run = runs[i];
                    OfficeXmlNode runContentContainer = run.HyperlinkNode();
                    if (runContentContainer.IsNone) runContentContainer = run.SdtRunNode();
                    if (runContentContainer.IsNone) runContentContainer = run.RunNode();
                    OfficeXmlNode runContainer =
                        WordConverterNodes.GetDirectParagraphChild(run.Node(), runContentContainer);
                    int runIndex = runContainer.IsNone ? int.MaxValue : ParagraphChildIndex(runContainer);
                    AppendEquationNodesBefore(runIndex < 0 ? int.MaxValue : runIndex);
                    // Hidden text stays out of the page, except the hidden markers HTML import writes for
                    // its own round trip (a time value, a comment reference), which are handled below.
                    if (IsHiddenRun(htmlDoc, run) &&
                        !HtmlSemanticMetadata.IsTimeDateTimeMetadataRun(run) &&
                        !run.RunNode().WChild("commentReference").Exists) {
                        ReportHiddenTextOmitted(htmlDoc, document, options);
                        continue;
                    }
                    IReadOnlyList<WordEquationOccurrence> coveringEquations = CoveringEquations(runIndex);
                    if (runContainer.Exists &&
                        coveringEquations.Any(equation => equation.StartChildIndex == runIndex) &&
                        expandedEquationContainers.Add(runContainer)) {
                        foreach (INode expandedNode in CreateExpandedEquationContainerNodes(runContainer, coveringEquations, run)) {
                            AppendNode(expandedNode);
                        }
                        while (nextEquation < equations.Count && equations[nextEquation].StartChildIndex == runIndex) {
                            nextEquation++;
                        }
                        continue;
                    }
                    if (coveringEquations.Count > 0) {
                        continue;
                    }
                    // Imported chart runs may also contain text, pictures or other charts.
                    // The existing segment projector preserves the actual child order and
                    // supplies the specific drawing occurrence to artifact conversion.
                    if (run.SdtRunNode().WChild("sdtContent") is { Exists: true } controlContent &&
                        (controlContent.DescendantElements(WordXml.C, "chart").Any(WordConverterNodes.IsModelElement) || HasExtendedChart(controlContent))) {
                        foreach (INode expandedNode in CreateExpandedEquationContainerNodes(controlContent, Array.Empty<WordEquationOccurrence>(), run))
                            AppendNode(expandedNode);
                        continue;
                    }
                    OfficeXmlNode selectedRun = run.RunNode();
                    IReadOnlyList<OfficeXmlNode>? visibleRunSourceChildren = run.VisibleRunSourceChildNodes();
                    int references = (visibleRunSourceChildren ?? (selectedRun.Exists ? selectedRun.Elements().ToList() : null))
                        ?.Count(child => child.IsModelElement() &&
                        (child.IsW("footnoteReference") || child.IsW("endnoteReference") || child.IsW("commentReference"))) ?? 0;
                    // A picture or reference beside text in one run is written in its place, so neither hides the other.
                    bool mixedContent = references > 1 || (references == 1 || run.IsImage) && !string.IsNullOrEmpty(run.Text) ||
                        HasOwnTextBesideDrawing(run, selectedRun, visibleRunSourceChildren);
                    if ((run.IsChart || HasExtendedChart(selectedRun) ||
                        selectedRun.DescendantElements(WordXml.C, "chart").Any(WordConverterNodes.IsModelElement) || mixedContent) && selectedRun.Exists) {
                        foreach (INode expandedNode in CreateExpandedEquationContainerNodes(selectedRun,
                            Array.Empty<WordEquationOccurrence>(), run, visibleRunSourceChildren)) {
                            AppendNode(expandedNode);
                        }
                        continue;
                    }
                    if (HtmlSemanticMetadata.IsTimeDateTimeMetadataRun(run)) {
                        continue;
                    }

                    if (AppendRunArtifacts(run, nodes)) continue;
                    if (string.IsNullOrEmpty(run.Text)) {
                        continue;
                    }

                    bool isHtmlDeletedText = string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.DeletedText, StringComparison.Ordinal);
                    bool isHtmlInsertedText = string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.InsertedText, StringComparison.Ordinal);
                    bool isHtmlMarkedText = string.Equals(run.CharacterStyleId, HtmlSemanticStyleIds.MarkedText, StringComparison.Ordinal);

                    if (string.Equals(run.CharacterStyleId, "HtmlQuote", StringComparison.Ordinal)) {
                        if (!inQuote) {
                            quote = CreateOutputElement(htmlDoc, "q");
                            nodes.Add(quote);
                        } else {
                            quote = null;
                        }
                        inQuote = !inQuote;
                        continue;
                    }

                    INode node = CreateRunTextNode(run);
                    bool wrappedInCode = IsInlineCodeRun(run, documentFontFamily)
                        && !string.Equals(run.CharacterStyleId, "HtmlCode", StringComparison.Ordinal);
                    if (wrappedInCode) {
                        var inlineCode = CreateOutputElement(htmlDoc, "code");
                        inlineCode.AppendChild(node);
                        node = inlineCode;
                    }

                    TextLook runLook = CharacterTextLook(run, paragraphLook, includeStyle: !options.IncludeRunClasses &&
                        !isHtmlDeletedText && !isHtmlInsertedText && !isHtmlMarkedText && !run.IsHyperlink);
                    bool styleBold = runLook.Bold && !paragraphLook.Bold, styleItalic = runLook.Italic && !paragraphLook.Italic;
                    if (run.Bold || styleBold) {
                        var strong = CreateOutputElement(htmlDoc, "strong");
                        strong.AppendChild(node);
                        node = strong;
                    }

                    if (run.Italic || styleItalic) {
                        var em = CreateOutputElement(htmlDoc, "em");
                        em.AppendChild(node);
                        node = em;
                    }

                    node = ApplyWordTextDecorations(
                        htmlDoc,
                        run,
                        node,
                        options,
                        suppressUnderline: isHtmlInsertedText,
                        suppressStrikethrough: isHtmlDeletedText,
                        source: "word:run");

                    if (run.VerticalTextAlignment == WordVerticalTextPosition.Superscript) {
                        var sup = CreateOutputElement(htmlDoc, "sup");
                        sup.AppendChild(node);
                        node = sup;
                    }

                    if (run.VerticalTextAlignment == WordVerticalTextPosition.Subscript) {
                        var sub = CreateOutputElement(htmlDoc, "sub");
                        sub.AppendChild(node);
                        node = sub;
                    }

                    if (run.IsHyperlink && run.Hyperlink != null) {
                        var href = run.Hyperlink.Uri?.ToString();
                        if (string.IsNullOrEmpty(href)) {
                            var anchor = run.Hyperlink.Anchor;
                            if (!string.IsNullOrEmpty(anchor)) {
                                href = "#" + anchor;
                            }
                        }
                        if (IsExportableLink(href, options, "Hyperlink")) {
                            var a = CreateOutputElement(htmlDoc, "a");
                            SetOutputAttribute(htmlDoc, a, "href", href!, "Hyperlink:href");
                            if (run.Hyperlink.TargetFrame is { Length: > 0 } targetFrame) {
                                SetOutputAttribute(htmlDoc, a, "target", targetFrame, "Hyperlink:target");
                            }
                            // A relative link such as #name stays in this page, so it follows a renamed bookmark.
                            if (run.Hyperlink.Uri == null || !run.Hyperlink.Uri.IsAbsoluteUri) MarkBookmarkLink(a);
                            a.AppendChild(node);
                            node = a;
                        }
                        // if href is null/empty, fall back to plain text       
                    }

                    node = ApplyHtmlSemanticCharacterStyle(
                        htmlDoc,
                        run,
                        run.Text ?? string.Empty,
                        node,
                        options.IncludeRunHighlightStyles,
                        out bool handledHtmlStyle);

                    // One span carries the run's font, size, capitalisation and colours; its class and language join it.
                    var runCss = new List<(string Css, string Source)>();
                    // An element such as code or kbd stands for the character style; bold and italic the run turns off still count.
                    if (handledHtmlStyle) runLook = CharacterTextLook(run, paragraphLook, includeStyle: false);
                    // The strong and em elements write bold and italic a character style turns on.
                    else runLook = runLook with { Bold = runLook.Bold && !styleBold, Italic = runLook.Italic && !styleItalic };
                    if (!lookOnParagraph) runCss.AddRange(TextLookCss(paragraphLook, bodyLook, options).Select(css => (css, "RunFormatting:paragraph-style")));
                    if (runLook != paragraphLook) runCss.AddRange(TextLookCss(runLook, paragraphLook, options).Select(css => (css, "RunFormatting:character-style")));
                    if (options.IncludeFontStyles && RunFontCss(parent, para, run, wrappedInCode, characterClassEmitted: options.IncludeRunClasses && !handledHtmlStyle) is { } runFont) {
                        runCss.Add(($"font-family:{FontFamilyCss(runFont)}", "RunFontStyle"));
                    }

                    if (run.FontSize != null) {
                        runCss.Add(($"font-size:{run.FontSize.Value.ToString("pt")}", "RunFormatting:font-size"));
                    }

                    // Caps / SmallCaps. Direct explicit-off values must reset inherited style CSS.
                    if (run.CapsStyle == WordCapsStyle.SmallCaps) {
                        runCss.Add(("font-variant:small-caps", "RunFormatting:caps"));
                    } else if (run.CapsStyle == WordCapsStyle.Caps) {
                        runCss.Add(("text-transform:uppercase", "RunFormatting:caps"));
                    }
                    if (IsExplicitlyDisabled(run.RunPropertiesNode().WChild("smallCaps"))) runCss.Add(("font-variant:normal", "RunFormatting:caps"));
                    if (IsExplicitlyDisabled(run.RunPropertiesNode().WChild("caps"))) runCss.Add(("text-transform:none", "RunFormatting:caps"));
                    if (GetRunKerningCss(htmlDoc, run, writingText: true) is { } kerningCss) runCss.Add((kerningCss, "RunFormatting:kerning"));

                    List<string> effectStyles = GetTextEffectStyles(htmlDoc, run, options);
                    if (effectStyles.Count > 0) {
                        var span = CreateOutputElement(htmlDoc, "span");
                        SetOutputAttribute(span, "style", string.Join(";", effectStyles), "RunFormatting:effects");
                        span.AppendChild(node);
                        node = span;
                    }

                    if (options.IncludeRunColorStyles || options.IncludeRunHighlightStyles) {
                        var inlineStyles = runCss;
                        if (options.IncludeRunColorStyles) {
                            // A theme colour follows the document theme; the stored RGB is only its cached fallback.
                            var colorHex = WordConverterNodes.ResolveColorHex(run.ScopedRunPropertiesNode().WChild("color"), run._document);
                            if (!string.IsNullOrEmpty(colorHex) &&
                                !string.Equals(colorHex, "auto", StringComparison.OrdinalIgnoreCase)) {
                                string? normalized = NormalizeSixDigitHexColor(colorHex);
                                if (normalized != null) {
                                    inlineStyles.Add(($"color:#{normalized}", "RunFormatting:color-highlight"));
                                }
                            }
                        }
                        if (options.IncludeRunHighlightStyles && !isHtmlMarkedText) {
                            string? normalizedRunBackground = NormalizeSixDigitHexColor(
                                WordRunFormatting.ResolveRunShadingFillColorHex(run));
                            string? highlightCss = GetHighlightCss(
                                WordConverterNodes.ResolveRunHighlightToken(run));
                            if (!string.IsNullOrEmpty(highlightCss) &&
                                (!isHtmlMarkedText || normalizedRunBackground != null)) {
                                inlineStyles.Add(($"background-color:{highlightCss}", "RunFormatting:color-highlight"));
                            } else if (normalizedRunBackground != null) {
                                inlineStyles.Add(($"background-color:#{normalizedRunBackground}", "RunFormatting:color-highlight"));
                            }
                        }
                    }

                    IElement? runSpan = CreateRunStyleSpan(htmlDoc, node, runCss);
                    if (runSpan != null) node = runSpan;

                    if (!options.IncludeRunClasses && !handledHtmlStyle && !run.IsHyperlink) {
                        node = ApplyRunStyleDecorations(run, run.CharacterStyleId, node, "RunStyleFormatting");
                    } else if (options.IncludeRunClasses && !string.IsNullOrEmpty(run.CharacterStyleId) && !handledHtmlStyle) {
                        INode decorated = ApplyRunStyleDecorations(run, run.CharacterStyleId, node, "RunStyleFormatting");
                        if (runSpan != null && ReferenceEquals(decorated, runSpan)) {
                            SetOutputAttribute(runSpan, "class", GetSafeStyleClassName(run.CharacterStyleId), "RunFormatting:class");
                        } else {
                            runSpan = CreateOutputElement(htmlDoc, "span");
                            SetOutputAttribute(runSpan, "class", GetSafeStyleClassName(run.CharacterStyleId), "RunFormatting:class");
                            runSpan.AppendChild(decorated);
                            node = runSpan;
                        }
                        runStyles.Add(run.CharacterStyleId!);
                    }

                    var runLanguage = NormalizeRunLanguage(run.Language, documentLanguage);
                    if (!string.IsNullOrEmpty(runLanguage)) {
                        if (runSpan != null && ReferenceEquals(node, runSpan)) {
                            SetOutputAttribute(runSpan, "lang", runLanguage!, "RunFormatting:language");
                        } else {
                            var spanLanguage = CreateOutputElement(htmlDoc, "span");
                            SetOutputAttribute(spanLanguage, "lang", runLanguage!, "RunFormatting:language");
                            spanLanguage.AppendChild(node);
                            node = spanLanguage;
                        }
                    }

                    if (!string.IsNullOrEmpty(para.StyleId)) {
                        node = ApplyRunStyleDecorations(run, para.StyleId, node, "ParagraphStyleFormatting");
                    }

                    if (commentsById.Count > 0) {
                        commentRanges ??= IndexCommentRanges(document, commentsById, commentsByParaId);
                        if (commentRanges.TryGetValue(run.RunNode(), out string[]? commentIds)) node = CreateCommentRangeMark(htmlDoc, node, commentIds);
                    }
                    if (inQuote && quote != null) {
                        quote.AppendChild(node);
                    } else {
                        nodes.Add(node);
                    }
                }

                AppendEquationNodesBefore(int.MaxValue);
                foreach (var node in nodes) {
                    cancellationToken.ThrowIfCancellationRequested();
                    parent.AppendChild(node);
                }
                MergeAdjacentInlineElements(parent);

                if (textBoxes == null) return;
                if (IsPhrasingOnlyElement(parent)) {
                    pendingParagraphTextBoxes = textBoxes;
                    return;
                }
                // A list item, cell or caption holds blocks, so its text boxes go inside it: anchored ones first, so
                // its text wraps beside them, and inline ones where the text ends.
                INode? firstChild = parent.FirstChild;
                foreach ((IElement box, bool anchored) in textBoxes) {
                    if (!anchored) parent.AppendChild(box);
                    else if (firstChild == null) parent.AppendChild(box);
                    else parent.InsertBefore(box, firstChild);
                }
            }

            var tableOfContentsLinks = new List<(IElement Anchor, OfficeXmlNode Heading)>();
            // Headings get ids only when a table of contents needs link targets, so other output is unchanged.
            bool documentHasTableOfContents = document.TableOfContents != null;
            var renderedHeadingIds = new Dictionary<OfficeXmlNode, string>();
            // Headings whose id is a Word bookmark name; their table of contents links follow a renamed bookmark.
            var bookmarkHeadings = new HashSet<OfficeXmlNode>();
            var usedHeadingIds = new HashSet<string>(StringComparer.Ordinal);

            void RecordHeadingId(IElement element, OfficeXmlNode heading) {
                string? id = element.GetAttribute("id");
                if (string.IsNullOrEmpty(id)) {
                    int counter = renderedHeadingIds.Count + 1;
                    do {
                        id = "heading-" + counter.ToString(CultureInfo.InvariantCulture);
                        counter++;
                    } while (!usedHeadingIds.Add(id) || htmlDoc.GetElementById(id) != null);
                    SetOutputAttribute(element, "id", id, "Heading:id");
                } else {
                    usedHeadingIds.Add(id!);
                    if (IsBookmarkElement(element)) bookmarkHeadings.Add(heading);
                }

                renderedHeadingIds[heading] = id!;
            }

            // A Word TOC is a field whose stored result may be stale or empty. HTML cannot update fields, so the
            // table of contents is regenerated from the document headings, the same way the PDF export builds it.
            void AppendTableOfContents(IElement parent, WordTableOfContents tableOfContent) {
                int minLevel = Math.Max(1, tableOfContent.MinLevel);
                int maxLevel = Math.Max(minLevel, tableOfContent.MaxLevel);
                var nav = CreateOutputElement(htmlDoc, "nav");
                SetOutputAttribute(nav, "class", "toc", "TableOfContents:class");
                string title = tableOfContent.TitleParagraph is { } titleParagraph
                    ? VisibleText(htmlDoc, titleParagraph.GetRuns(WordContentControlExpansion.All), options)
                    : string.Empty;
                if (!string.IsNullOrWhiteSpace(title)) {
                    var heading = CreateOutputElement(htmlDoc, "p");
                    SetOutputAttribute(heading, "class", "toc-title", "TableOfContents:class");
                    heading.TextContent = title;
                    nav.AppendChild(heading);
                    SetOutputAttribute(nav, "aria-label", title, "TableOfContents:label");
                }

                var root = CreateOutputElement(htmlDoc, "ul");
                nav.AppendChild(root);
                var stack = new List<(int Level, IElement List, IElement? LastItem)> { (minLevel, root, null) };
                var listedHeadings = new HashSet<OfficeXmlNode>();
                int entries = 0;
                foreach (WordParagraph headingParagraph in document.Paragraphs) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!headingParagraph.Style.HasValue) continue;
                    int level = WordHeadingStyleMapper.GetLevelForHeadingStyle(headingParagraph.Style.Value);
                    if (level < minLevel || level > maxLevel) continue;
                    OfficeXmlNode headingElement = headingParagraph.Node();
                    if (!listedHeadings.Add(headingElement)) continue;
                    string text = VisibleText(htmlDoc, headingParagraph.GetRuns(WordContentControlExpansion.All), options).Trim();
                    if (text.Length == 0) continue;

                    while (stack.Count > 1 && stack[stack.Count - 1].Level > level) stack.RemoveAt(stack.Count - 1);
                    while (stack[stack.Count - 1].Level < level && stack[stack.Count - 1].LastItem != null) {
                        var nested = CreateOutputElement(htmlDoc, "ul");
                        stack[stack.Count - 1].LastItem!.AppendChild(nested);
                        stack.Add((stack[stack.Count - 1].Level + 1, nested, null));
                    }

                    var item = CreateOutputElement(htmlDoc, "li");
                    var anchor = CreateOutputElement(htmlDoc, "a");
                    anchor.TextContent = text;
                    item.AppendChild(anchor);
                    stack[stack.Count - 1].List.AppendChild(item);
                    stack[stack.Count - 1] = (stack[stack.Count - 1].Level, stack[stack.Count - 1].List, item);
                    tableOfContentsLinks.Add((anchor, headingElement));
                    entries++;
                }

                parent.AppendChild(nav);
                if (entries == 0) {
                    // The table can list TC fields or other styles instead of headings; its stored entries are all there is.
                    root.Remove();
                    OfficeXmlNode titleNode = tableOfContent.TitleParagraph?.Node() ?? default;
                    foreach (WordParagraph stored in WordDocumentTraversal.GetBlockContentElements(tableOfContent.Document, tableOfContent.SdtBlockNode(), cancellationToken: cancellationToken)
                        .OfType<WordParagraph>().Distinct(ParagraphElementComparer.Instance)) {
                        if (stored.Node() != titleNode) AppendParagraph(nav, stored);
                    }
                    AddExportDiagnostic(options, "toc-stored-entries",
                        "The table of contents lists no headings, so its stored entries were exported; HTML cannot update Word fields.",
                        OfficeConversionLossKind.Approximation);
                    return;
                }

                AddExportDiagnostic(options, "toc-regenerated-from-headings",
                    "The table of contents field was rebuilt from the document headings because HTML cannot update Word fields; page numbers are not shown.",
                    OfficeConversionLossKind.Approximation);
            }

            void ResolveTableOfContentsLinks() {
                foreach (var (anchor, heading) in tableOfContentsLinks) {
                    if (renderedHeadingIds.TryGetValue(heading, out var id)) {
                        SetOutputAttribute(anchor, "href", "#" + id, "TableOfContents:href");
                        if (bookmarkHeadings.Contains(heading)) MarkBookmarkLink(anchor);
                    }
                }
            }

            // A paragraph with commented text goes through AppendRuns, which marks the comment range; a code block
            // marks it in its own text.
            bool HasCommentRange(WordParagraph para) {
                if (commentsById.Count == 0) return false;
                commentRanges ??= IndexCommentRanges(document, commentsById, commentsByParaId);
                return commentRanges.Count > 0 && para.Node().ModelDescendants("r").Any(_ => commentRanges.ContainsKey(_));
            }

            // The section loop checks a paragraph, then AppendParagraph checks the same one again; keep the last answer.
            WordParagraph? lastCodeCheck = null;
            bool lastCodeCheckInTableCell = false;
            bool lastCodeCheckResult = false;
            WordParagraph? lastNonPlainParagraph = null;

            // The export-wide font replaces the document's fonts, so lines are measured in the font the page shows. With
            // inline fonts a run keeps only its own direct font; without them the body's font shows wherever a written
            // style class doesn't name another.
            string? exportFont = string.IsNullOrWhiteSpace(options.FontFamily) ? null : options.FontFamily;
            double ParagraphSingleLineRatio(WordParagraph para) {
                var expansion = options.ContentControlPolicy == WordContentControlExportPolicy.VisibleContent
                    ? WordContentControlExpansion.All : WordContentControlExpansion.Pictures;
                if (options.IncludeFontStyles) {
                    return WordLineHeight.GetParagraphSingleLineRatio(para,
                        exportFont == null ? null : run => run?.FontFamily ?? exportFont, expansion);
                }
                string? bodyFont = bodyCarriesFont || exportFont == null ? GetStyledBodyFont(document, options)
                    : options.Theme?.Fonts.Body.Family ??
                        (options.Style == OfficeHtmlStyle.WordLike && options.ExportProfile == WordHtmlExportProfile.SemanticDocument
                            ? OfficeTheme.Default.Fonts.Body.Family
                            : OfficeIMO.Html.OfficeHtmlThemePalette.Create(options.Style).FontBody);
                string? paragraphFont = options.IncludeParagraphClasses ? OwnStyleFont(para.StyleId, "paragraph") ?? bodyFont : bodyFont;
                return WordLineHeight.GetParagraphSingleLineRatio(para, run =>
                    (run != null && options.IncludeRunClasses ? OwnStyleFont(run.CharacterStyleId, "character") : null) ?? paragraphFont, expansion);
            }

            // Word's single line follows a paragraph's own font, so a paragraph in a font whose line is taller or
            // shorter than the body's writes its own line height, even with the page's line spacing.
            bool FontChangesLineHeight(WordParagraph para) =>
                pageLineHeight is double page && pageLineSpacing?.MultipleValue is double multiple &&
                WordLineHeight.ToCssLineHeight(multiple, ParagraphSingleLineRatio(para)) != page;

            // Only a list item's own paragraphs are compact. A nested text box or table has its own story.
            (int Before, int After)? PageSpacingFor(IElement parent) =>
                pageParagraphSpacing.HasValue && parent.LocalName == "li" ? (0, 0) : pageParagraphSpacing;

            bool IsCodeParagraph(WordParagraph para, bool inTableCell = false) {
                if (ReferenceEquals(para, lastCodeCheck) && inTableCell == lastCodeCheckInTableCell) return lastCodeCheckResult;
                lastCodeCheckResult = EvaluateCodeParagraph(para, inTableCell);
                lastCodeCheck = para;
                lastCodeCheckInTableCell = inTableCell;
                return lastCodeCheckResult;
            }

            bool EvaluateCodeParagraph(WordParagraph para, bool inTableCell) {
                // A text-only code block cannot carry rendered inline artifacts.
                if (para.GetRuns().Any(run => run.IsChart || HasExtendedChart(run.RunNode()) || run.IsImage ||
                    run.IsStructuredDocumentTag || run.IsEquation ||
                    (options.IncludeFootnotes && run.Footnote != null) ||
                    (options.IncludeEndnotes && run.Endnote != null) ||
                    (options.IncludeComments && run.RunNode().Elements(WordXml.W, "commentReference").Any(WordConverterNodes.IsModelElement)))) return false;
                if (string.Equals(para.StyleId, "Code", StringComparison.Ordinal) ||
                    string.Equals(para.StyleId, "HTMLPreformatted", StringComparison.Ordinal) ||
                    (para.StyleId?.StartsWith("CodeLang_", StringComparison.Ordinal) ?? false)) {
                    return true;
                }
                var runs = para.GetFormattedRuns().ToList();
                if (runs.Count == 0) return false;
                string? documentFont = documentFontFamily;
                bool allMonospace = runs.All(r => r.Code) ||
                    para.GetRuns().Where(run => !string.IsNullOrEmpty(run.Text)).All(run => IsInlineCodeRun(run, documentFont));
                if (!allMonospace) return false;
                inTableCell |= para.Node().Ancestors().Any(ancestor => ancestor.IsW("tc"));
                // Inside a table cell a single monospace line is inline code (a setting name, a value), not a
                // code block; only multi-line monospace content becomes <pre>.
                return !inTableCell || (para.Text?.IndexOf('\n') ?? -1) >= 0;
            }

            bool IsCodeParagraphInCell(WordParagraph para) => IsCodeParagraph(para, inTableCell: true);

            // The whole paragraph, not only its first run; line breaks inside the paragraph stay line breaks.
            string GetCodeParagraphText(WordParagraph para) {
                var text = new StringBuilder();
                foreach (OfficeXmlNode run in CodeParagraphRuns(para)) text.Append(CodeRunText(run));
                return text.ToString();
            }

            IEnumerable<OfficeXmlNode> CodeParagraphRuns(WordParagraph para) {
                foreach (OfficeXmlNode run in para.Node().ModelDescendants("r")) {
                    if (run.Ancestors().Any(ancestor => ancestor.IsW("del") &&
                        ancestor.IsTrackedChangeContainer() && ancestor.IsModelElement())) continue;
                    if (IsHiddenRun(htmlDoc, document.RunView(para.Node(), run))) {
                        ReportHiddenTextOmitted(htmlDoc, document, options);
                        continue;
                    }
                    yield return run;
                }
            }

            static string CodeRunText(OfficeXmlNode run) {
                var text = new StringBuilder();
                foreach (OfficeXmlNode child in run.Elements()) text.Append(WordConverterNodes.CodeRunChildText(child));
                return text.ToString();
            }

            // One code block from consecutive code paragraphs, a line each. Commented text stays preformatted and
            // is marked like the comment's text in other paragraphs.
            bool OmitHiddenCodeLine(WordParagraph line) {
                if (!IsHiddenParagraph(htmlDoc, line, options)) return false;
                ReportHiddenTextOmitted(htmlDoc, document, options);
                return true;
            }

            void SetCodeBlockText(IElement code, IReadOnlyList<WordParagraph> paragraphs) {
                if (!paragraphs.Any(HasCommentRange)) {
                    SetCollapsedCodeText(htmlDoc, code, paragraphs.Select(GetCodeParagraphText).ToList());
                    return;
                }
                ReserveOutputCharacters(htmlDoc, paragraphs.Count - 1,
                    "Generated code-block separators exceed the configured output-character limit before materialization.",
                    "CodeBlockSeparators");
                var text = new StringBuilder();
                void FlushText() {
                    if (text.Length == 0) return;
                    code.AppendChild(htmlDoc.CreateTextNode(text.ToString()));
                    text.Clear();
                }
                for (int index = 0; index < paragraphs.Count; index++) {
                    if (index > 0) text.Append('\n');
                    foreach (OfficeXmlNode run in CodeParagraphRuns(paragraphs[index])) {
                        string runText = CodeRunText(run);
                        if (runText.Length == 0) continue;
                        if (commentRanges!.TryGetValue(run, out string[]? commentIds)) {
                            FlushText();
                            code.AppendChild(CreateCommentRangeMark(htmlDoc, htmlDoc.CreateTextNode(runText), commentIds));
                        } else {
                            text.Append(runText);
                        }
                    }
                }
                FlushText();
            }

            bool HasStructuralBookmark(WordParagraph para) {
                if (!para.IsBookmark || para.Bookmark?.Name is not string name) return false;
                string[] parts = name.Split(new[] { ':' }, 2);
                return parts.Length == 2 && IsStructuralTag(parts[0]);
            }

            bool TryAppendPlainParagraph(IElement parent, WordParagraph para) {
                if (dropCapOwner != null && SameParagraphElement(para, dropCapOwner)) return false;
                if (ReferenceEquals(para, lastNonPlainParagraph)) return false;
                if (TryAppendPlainParagraphCore(parent, para)) return true;
                lastNonPlainParagraph = para;
                return false;
            }

            bool TryAppendPlainParagraphCore(IElement parent, WordParagraph para) {
                if (HasCommentRange(para)) return false;
                // No direct rPr does not imply plain paint: default styles and docDefaults can supply a background.
                if (options.IncludeRunHighlightStyles &&
                    ((WordConverterNodes.ResolveRunHighlightToken(para) is { } highlight && highlight != "none") ||
                    WordRunFormatting.ResolveRunShadingFillColorHex(para) != null)) {
                    return false;
                }
                if (options.IncludeFontStyles && (!string.IsNullOrEmpty(options.FontFamily) || undirectedRunFont != null)) {
                    return false;
                }
                // Nor does it imply no text effects: styles and docDefaults can set an outline or shadow.
                if (StylesHaveTextEffects(htmlDoc, para._document)) {
                    return false;
                }
                // Nor that it shows: styles and docDefaults can hide text.
                if (StylesHideText(htmlDoc, para._document)) {
                    return false;
                }

                // A paragraph without pPr can still inherit numbering from the default style.
                if (GetCachedListInfo(para) != null) {
                    return false;
                }

                OfficeXmlNode paragraph = para.Node();
                if (!WordConverterNodes.FieldVisibilityForParagraph(paragraph).IsVisible) {
                    return false;
                }
                if (WordConverterNodes.FirstChildIncludingMarkup(paragraph.WChild("pPr")).Exists) {
                    return false;
                }
                // Contextual spacing can come from the default paragraph style or the document defaults.
                if (options.IncludeParagraphSpacingStyles &&
                    (SuppressesContextualSpacing(para, before: true) || SuppressesContextualSpacing(para, before: false))) {
                    return false;
                }
                // A table style can give a paragraph other spacing than the page's rules, and a list item's paragraph
                // gets none of the page's.
                if (inlineSpacing || (PageSpacingFor(parent) is { } pageSpacing && ParagraphSpacing(para) != pageSpacing)) {
                    return false;
                }
                if (pageLineSpacing is { } pageLine && ParagraphLineSpacing(para) != pageLine) {
                    return false;
                }
                if (FontChangesLineHeight(para)) {
                    return false;
                }
                // So can the text's look, and the paragraph's alignment, indents, shading and borders.
                if (InheritedTextCss(parent, para, 0).Count > 0 || InheritedAlignmentCss(parent, para, 0) != null || ShadingOf(para) != null ||
                    IndentOf(para) != default || NearestProperty(para, "pBdr").Exists || StartsPage(para)) {
                    return false;
                }
                // Hyphenation and kerning can also come from the style cascade.
                if (KeepsManualHyphens(para) || GetRunKerningCss(htmlDoc, para, writingText: false) != null) {
                    return false;
                }

                StringBuilder? text = null;
                foreach (OfficeXmlNode child in WordConverterNodes.ChildNodesIncludingMarkup(paragraph)) {
                    if (child.IsW("pPr")) {
                        continue;
                    }
                    if (!child.IsW("r") || !child.IsModelElement() || child.WChild("rPr").Exists) {
                        return false;
                    }

                    foreach (OfficeXmlNode runChild in WordConverterNodes.ChildNodesIncludingMarkup(child)) {
                        if (!runChild.IsW("t") || !runChild.IsModelElement()) {
                            return false;
                        }

                        text ??= new StringBuilder();
                        text.Append(runChild.InnerText);
                    }
                }

                var element = CreateOutputElement(htmlDoc, "p");
                if (text != null) {
                    element.TextContent = text.ToString();
                }
                KeepBlankParagraphLine(htmlDoc, element, para);
                parent.AppendChild(element);
                return true;
            }


            void AppendParagraph(IElement parent, WordParagraph para, bool suppressStructuralBookmark = false, BorderGroupPart groupPart = BorderGroupPart.None, bool groupShaded = false) {
                if (!suppressStructuralBookmark && para.IsBookmark && para.Bookmark != null) {
                    var name = para.Bookmark.Name ?? string.Empty;
                    var parts = name.Split(new[] { ':' }, 2);
                    if (parts.Length == 2 && IsStructuralTag(parts[0])) {
                        var structEl = CreateOutputElement(htmlDoc, parts[0]);
                        SetOutputAttribute(structEl, "id", parts[1], "StructuralBookmark:id");
                        AppendParagraph(structEl, para, suppressStructuralBookmark: true, groupPart, groupShaded);
                        parent.AppendChild(structEl);
                        return;
                    }
                }

                if (TryAppendPlainParagraph(parent, para)) {
                    return;
                }

                if (groupPart == BorderGroupPart.None && IsHorizontalRuleParagraph(para)) {
                    var hr = CreateOutputElement(htmlDoc, "hr");
                    ApplyBookmarkId(hr, para);
                    var rule = GetParagraphBottomRuleCss(para);
                    if (rule != null) {
                        // The rule is the paragraph's bottom border, drawn with its own style, width and colour.
                        SetOutputAttribute(hr, "style", $"border:0;border-top:{rule}", "HorizontalRule:style");
                    }
                    parent.AppendChild(hr);
                    return;
                }

                if (IsHiddenParagraph(htmlDoc, para, options)) {
                    ReportHiddenTextOmitted(htmlDoc, document, options);
                    return;
                }

                if (IsCodeParagraph(para)) {
                    var pre = CreateOutputElement(htmlDoc, "pre");
                    ApplyBookmarkId(pre, para);
                    if (para.IndentStart is OfficeLength codeIndent && codeIndent > OfficeLength.Zero) {
                        // Code inside a list item keeps the item's indent.
                        SetOutputAttribute(pre, "style", $"margin-left:{FormatTwips(checked((int)codeIndent.ToTwips()))}", "CodeBlock:indent");
                    }
                    var code = CreateOutputElement(htmlDoc, "code");
                    SetCodeBlockText(code, new[] { para });
                    pre.AppendChild(code);
                    parent.AppendChild(pre);
                    return;
                }

                int level = para.Style.HasValue ? WordHeadingStyleMapper.GetLevelForHeadingStyle(para.Style.Value) : 0;
                bool isBlockQuote = IsBlockQuoteParagraph(para, level);
                var element = CreateOutputElement(htmlDoc, isBlockQuote ? "blockquote" : (level > 0 ? $"h{level}" : "p"));
                if (isBlockQuote && TryGetBlockquoteCiteAttribute(htmlDoc, para, options, out var blockquoteCite)) {
                    SetOutputAttribute(element, "cite", blockquoteCite, "Paragraph:cite");
                }
                ApplyBookmarkId(element, para);
                if (level > 0 && !isBlockQuote && documentHasTableOfContents) {
                    RecordHeadingId(element, para.Node());
                }
                if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(para.StyleId)) {
                    SetOutputAttribute(element, "class", GetSafeStyleClassName(para.StyleId), "Paragraph:class");
                    paragraphStyles.Add(para.StyleId!);
                }
                if (para.RightToLeft) {
                    SetOutputAttribute(element, "dir", "rtl", "Paragraph:direction");
                }
                // Inline paragraph styles: alignment, shading background, and paragraph borders
                List<string> pStyles = new();
                if (KeepsManualHyphens(para)) {
                    pStyles.Add(ManualHyphensCss);
                }
                var alignCss = GetTextAlignCss(para.Justification);
                if (string.IsNullOrEmpty(alignCss)) alignCss = InheritedAlignmentCss(parent, para, level);
                if (!string.IsNullOrEmpty(alignCss)) {
                    pStyles.Add($"text-align:{alignCss}");
                }
                pStyles.AddRange(InheritedTextCss(parent, para, level));
                if (StartsPage(para)) pStyles.Add("break-before:page");
                ShownIndent shownIndent = IndentOf(para);
                bool inBorderGroup = groupPart != BorderGroupPart.None;
                string? normalizedParagraphBackground = ShadingOf(para);
                if (normalizedParagraphBackground != null && !groupShaded) {
                    pStyles.Add($"background-color:#{normalizedParagraphBackground}");
                }
                if (!inBorderGroup) {
                    var pBorderCss = GetParagraphBorderCss(para);
                    if (pBorderCss.Count > 0) {
                        pStyles.AddRange(pBorderCss);
                    }
                } else {
                    // The group box draws the border, so a quotation inside it drops the default
                    // quotation rule and padding.
                    if (isBlockQuote) {
                        pStyles.Add("border:0");
                        pStyles.Add("padding:0");
                    }
                    // Inside a group box Word draws only the between border, above each later paragraph.
                    if (groupPart != BorderGroupPart.First) {
                        pStyles.AddRange(GetParagraphBetweenBorderCss(para));
                    }
                }
                var borderBox = GetParagraphBorderBox(para);
                if (!inBorderGroup) {
                    pStyles.AddRange(borderBox.Padding);
                }
                // An indent is a margin, not a quotation. It stays visible even when the
                // caller did not ask for the remaining indentation styles. A group box carries
                // the indent of the paragraphs it holds.
                if (!inBorderGroup && (!isBlockQuote || options.IncludeParagraphIndentationStyles)) {
                    // Word keeps the text at its indent and draws a side border outside it, past the
                    // border's w:space, so the margin gives up the space and the border's width.
                    int leftTwips = shownIndent.Start - borderBox.LeftOutsetTwips;
                    if (leftTwips != 0) {
                        pStyles.Add($"margin-left:{FormatTwips(leftTwips)}");
                    }
                    int rightTwips = shownIndent.End - borderBox.RightOutsetTwips;
                    if (rightTwips != 0) {
                        pStyles.Add($"margin-right:{FormatTwips(rightTwips)}");
                    }
                }
                if (options.IncludeParagraphIndentationStyles && shownIndent.FirstLine != 0) {
                    pStyles.Add($"text-indent:{FormatTwips(shownIndent.FirstLine)}");
                }
                // The spacing before a group and after it lies outside the box, on the group itself.
                if (groupPart == BorderGroupPart.First) {
                    pStyles.Add("margin-top:0");
                } else if (groupPart == BorderGroupPart.Last) {
                    pStyles.Add("margin-bottom:0");
                }
                if (options.IncludeParagraphSpacingStyles) {
                    // Spacing the paragraph inherits from its style, a table style or the document defaults is written
                    // where it differs from what the page's paragraph rule gives a p.
                    (int Before, int After) spacing = ParagraphSpacing(para);
                    (int Before, int After)? pageSpacing = element.LocalName == "p" ? PageSpacingFor(parent) : null;
                    // The zero also overrides the page's own paragraph margins, as Word drops the spacing.
                    if (groupPart != BorderGroupPart.First) {
                        if (SuppressesContextualSpacing(para, before: true)) {
                            pStyles.Add("margin-top:0");
                        } else if ((inlineSpacing && element.LocalName == "p") || WritesSpacing(para.SpacingBefore, spacing.Before, pageSpacing?.Before)) {
                            pStyles.Add($"margin-top:{SpacingCss(spacing.Before)}");
                        }
                    }
                    if (groupPart != BorderGroupPart.Last) {
                        if (SuppressesContextualSpacing(para, before: false)) {
                            pStyles.Add("margin-bottom:0");
                        } else if ((inlineSpacing && element.LocalName == "p") || WritesSpacing(para.SpacingAfter, spacing.After, pageSpacing?.After)) {
                            pStyles.Add($"margin-bottom:{SpacingCss(spacing.After)}");
                        }
                    }
                    OfficeLineSpacing? lineSpacing = para.LineSpacing;
                    if (inlineSpacing && level == 0) lineSpacing ??= ParagraphLineSpacing(para);
                    // Line spacing the paragraph inherits is written where it, or the paragraph's font, gives another
                    // line height than the page's, which a heading's own line-height replaces.
                    if (lineSpacing == null && pageLineSpacing is { } pageLine && level == 0 &&
                        ParagraphLineSpacing(para) is var inheritedLine &&
                        (inheritedLine != pageLine || FontChangesLineHeight(para))) {
                        lineSpacing = inheritedLine;
                    }
                    if (lineSpacing is OfficeLineSpacing { MultipleValue: double multiple } && multiple > 0) {
                        // Word's single line is the font's own line height, not 1em.
                        double lineHeight = WordLineHeight.ToCssLineHeight(multiple, ParagraphSingleLineRatio(para));
                        pStyles.Add($"line-height:{lineHeight.ToString("0.####", CultureInfo.InvariantCulture)}");
                    } else if (lineSpacing?.Height is global::OfficeIMO.OfficeLength height && height != global::OfficeIMO.OfficeLength.Zero) {
                        // CSS has no minimum line-height mode; retain the existing approximation.
                        pStyles.Add($"line-height:{FormatTwips(checked((int)height.ToTwips()))}");
                    }
                }
                if (pStyles.Count > 0) {
                    SetOutputAttribute(element, "style", string.Join(";", pStyles), "Paragraph:style");
                }
                if (level > 0 && !isBlockQuote) {
                    AppendHeadingNumber(element, para);
                }
                pendingParagraphTextBoxes = null;
                AppendRuns(element, para);
                if (element.TextContent.IndexOf('\t') >= 0) {
                    // Tab stops count from the text column's edge; the first line starts at its exported indents
                    // and later lines at the exported left indent.
                    int lineStart = 0;
                    if (!isBlockQuote || options.IncludeParagraphIndentationStyles) {
                        lineStart += shownIndent.Start;
                    }
                    int continuationLineStart = lineStart;
                    if (options.IncludeParagraphIndentationStyles) lineStart += shownIndent.FirstLine;
                    LayOutTabs(element, para, lineStart, continuationLineStart);
                }
                List<(IElement Box, bool Anchored)>? paragraphTextBoxes = pendingParagraphTextBoxes;
                pendingParagraphTextBoxes = null;
                if (paragraphTextBoxes == null) {
                    KeepBlankParagraphLine(htmlDoc, element, para);
                    parent.AppendChild(element);
                    return;
                }
                // Anchored boxes come before the paragraph, so its text wraps beside a floated one; inline boxes
                // follow its text. A paragraph that held nothing but its text boxes leaves no empty line behind.
                foreach ((IElement box, bool anchored) in paragraphTextBoxes) {
                    if (anchored) parent.AppendChild(box);
                }
                if (element.HasChildNodes || element.Attributes.Length > 0) {
                    parent.AppendChild(element);
                }
                foreach ((IElement box, bool anchored) in paragraphTextBoxes) {
                    if (!anchored) parent.AppendChild(box);
                }
            }

            // Word draws consecutive paragraphs with the same border as one box: the outer borders
            // around the whole run, the between border inside it, and the spacing between the
            // paragraphs inside the box.
            // The run of paragraphs from this one that Word draws in one border box: ordinary
            // paragraphs, one after another, with the same direct borders and side indents.
            // An empty paragraph whose only border is the bottom one is a horizontal rule.
            bool IsHorizontalRuleParagraph(WordParagraph para) =>
                BordersOf(para) is var borders && IsVisibleBorder(borders.BottomStyle) && !IsVisibleBorder(borders.TopStyle) &&
                !IsVisibleBorder(borders.LeftStyle) && !IsVisibleBorder(borders.RightStyle) &&
                // The text can start after a bookmark or an empty first run, and a break, note or comment is content too.
                !para.GetRuns().Any(run => !string.IsNullOrWhiteSpace(run.Text) || run.GetNonTextBreakPositions() != null || run.IsFootnote ||
                    run.IsEndnote || options.IncludeComments && run.RunNode().WChild("commentReference").Exists || run.IsChart || HasExtendedChart(run.RunNode()) || run.IsImage || run.IsStructuredDocumentTag || run.IsEquation);

            List<WordParagraph> CollectBorderGroup(IReadOnlyList<WordElement> elements, int index, WordParagraph start) {
                var members = new List<WordParagraph> { start };
                // A horizontal rule is its own hr, not part of a box.
                string? key = IsHorizontalRuleParagraph(start) ? null : GetParagraphBorderGroupKey(start);
                if (key == null) {
                    return members;
                }
                for (int next = FindNextDistinctElementIndex(elements, index); next < elements.Count; next = FindNextDistinctElementIndex(elements, next)) {
                    if (elements[next] is not WordParagraph candidate ||
                        GetCachedListInfo(candidate) != null ||
                        IsCodeParagraph(candidate) ||
                        IsCaptionParagraph(candidate) ||
                        IsDefinitionListParagraph(candidate) ||
                        candidate.IsImage ||
                        IsHorizontalRuleParagraph(candidate) ||
                        GetParagraphBorderGroupKey(candidate) != key ||
                        HasTrailingFigureCaption(elements, next)) {
                        break;
                    }
                    // Prefer the wrapper that carries the paragraph's bookmark, as the body loop does.
                    for (int sibling = next + 1; sibling < elements.Count && elements[sibling] is WordParagraph wrapper && SameParagraphElement(wrapper, candidate); sibling++) {
                        if (wrapper.IsBookmark) {
                            candidate = wrapper;
                        }
                    }
                    members.Add(candidate);
                }
                return members;
            }

            void AppendBorderGroup(IElement parent, IReadOnlyList<WordParagraph> members) {
                WordParagraph first = members[0];
                WordParagraph last = members[members.Count - 1];
                var group = CreateOutputElement(htmlDoc, "div");
                SetOutputAttribute(group, "class", HtmlWordRoundTripMarkers.ParagraphBorderGroupClass, "ParagraphBorderGroup:class");

                List<string> groupStyles = new();
                string? sharedShading = ShadingOf(first);
                bool shaded = sharedShading != null &&
                    members.All(_ => ShadingOf(_) == sharedShading);
                if (shaded) {
                    groupStyles.Add($"background-color:#{sharedShading}");
                }
                groupStyles.AddRange(GetParagraphBorderCss(first));
                var borderBox = GetParagraphBorderBox(first);
                ShownIndent groupIndent = IndentOf(first);
                groupStyles.AddRange(borderBox.Padding);
                int leftTwips = groupIndent.Start - borderBox.LeftOutsetTwips;
                if (leftTwips != 0) {
                    groupStyles.Add($"margin-left:{FormatTwips(leftTwips)}");
                }
                int rightTwips = groupIndent.End - borderBox.RightOutsetTwips;
                if (rightTwips != 0) {
                    groupStyles.Add($"margin-right:{FormatTwips(rightTwips)}");
                }
                // The group's outer spacing is its first and last paragraph's, which contextual spacing drops next to the same style.
                // A group is a div, which the page gives no margin of its own.
                int groupBefore = 0;
                int groupAfter = 0;
                if (options.IncludeParagraphSpacingStyles) {
                    groupBefore = ParagraphSpacing(first).Before;
                    groupAfter = ParagraphSpacing(last).After;
                }
                if (options.IncludeParagraphSpacingStyles && SuppressesContextualSpacing(first, before: true)) {
                    groupStyles.Add("margin-top:0");
                } else if (groupBefore != 0) {
                    groupStyles.Add($"margin-top:{SpacingCss(groupBefore)}");
                }
                if (options.IncludeParagraphSpacingStyles && SuppressesContextualSpacing(last, before: false)) {
                    groupStyles.Add("margin-bottom:0");
                } else if (groupAfter != 0) {
                    groupStyles.Add($"margin-bottom:{SpacingCss(groupAfter)}");
                } else if (!options.IncludeParagraphSpacingStyles && options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None) {
                    // The shell gives paragraphs this spacing; it falls below the box.
                    groupStyles.Add("margin-bottom:var(--office-paragraph-after)");
                }
                SetOutputAttribute(group, "style", string.Join(";", groupStyles), "ParagraphBorderGroup:style");

                for (int index = 0; index < members.Count; index++) {
                    BorderGroupPart part = index == 0
                        ? BorderGroupPart.First
                        : index == members.Count - 1 ? BorderGroupPart.Last : BorderGroupPart.Middle;
                    AppendParagraph(group, members[index], groupPart: part, groupShaded: shaded);
                }
                parent.AppendChild(group);
            }

            // Lays out the tabs of an exported paragraph whose first line starts lineStart twips from the text column's
            // edge and whose later lines start continuationLineStart twips from it.
            void LayOutTabs(IElement element, WordParagraph para, int lineStart, int continuationLineStart) {
                if (element.TextContent.IndexOf('\t') < 0) return;
                long before = MeasureSerializedHtmlCharacters(element);
                LayOutParagraphTabs(htmlDoc, element, para, currentColumnWidthTwips ?? GetTextColumnWidthTwips(currentSection), lineStart, continuationLineStart);
                long added = MeasureSerializedHtmlCharacters(element) - before;
                if (added > 0) {
                    ReserveOutputCharacters(htmlDoc, added, "Word tab layout exceeds the configured output-character limit.", "Paragraph:tabs");
                }
            }

            void AppendDefinitionListItem(IElement definitionList, WordParagraph para) {
                var item = CreateOutputElement(htmlDoc, GetDefinitionListTagName(para));
                ApplyBookmarkId(item, para);
                ApplyManualHyphens(htmlDoc, item, para);
                if (para.RightToLeft) {
                    SetOutputAttribute(item, "dir", "rtl", "ListItem:direction");
                }
                AppendRuns(item, para);
                LayOutTabs(item, para, 0, 0);
                definitionList.AppendChild(item);
            }

            bool IsCaptionParagraph(WordParagraph para) =>
                string.Equals(para.BuiltInStyleId, "Caption", StringComparison.Ordinal);

            // A paragraph followed by its figure caption is a figure, which the body loop writes on its own.
            bool HasTrailingFigureCaption(IReadOnlyList<WordElement> elements, int index) {
                int following = FindNextDistinctElementIndex(elements, index);
                return following < elements.Count && elements[following] is WordParagraph caption &&
                    IsCaptionParagraph(caption) && HasFigureCaptionMarker(caption, before: false);
            }

            bool HasFigureCaptionMarker(WordParagraph para, bool before) {
                return para.Node().ModelDescendants("bookmarkStart")
                    .Any(bookmark => HtmlWordRoundTripMarkers.IsFigureCaptionBookmark(bookmark.WAttr("name"), before));
            }

            void AppendFigureCaption(IElement figure, WordParagraph captionParagraph) {
                var figCaption = CreateOutputElement(htmlDoc, "figcaption");
                if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(captionParagraph.StyleId)) {
                    SetOutputAttribute(figCaption, "class", GetSafeStyleClassName(captionParagraph.StyleId), "FigureCaption:class");
                    paragraphStyles.Add(captionParagraph.StyleId!);
                }
                ApplyManualHyphens(htmlDoc, figCaption, captionParagraph);
                AppendRuns(figCaption, captionParagraph);
                LayOutTabs(figCaption, captionParagraph, 0, 0);
                figure.AppendChild(figCaption);
            }

            void AppendTableCaption(IElement tableElement, WordParagraph captionParagraph) {
                var caption = CreateOutputElement(htmlDoc, "caption");
                ApplyBookmarkId(caption, captionParagraph);
                if (captionParagraph.RightToLeft) {
                    SetOutputAttribute(caption, "dir", "rtl", "TableCaption:direction");
                }
                if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(captionParagraph.StyleId)) {
                    SetOutputAttribute(caption, "class", GetSafeStyleClassName(captionParagraph.StyleId), "TableCaption:class");
                    paragraphStyles.Add(captionParagraph.StyleId!);
                }
                ApplyManualHyphens(htmlDoc, caption, captionParagraph);
                AppendRuns(caption, captionParagraph);
                LayOutTabs(caption, captionParagraph, 0, 0);
                tableElement.AppendChild(caption);
            }

            string FormatPadding(int twips) => twips == 0 ? "0" : FormatTwips(twips);

            // gridBefore and gridAfter leave grid columns at the start or end of a row with no cell,
            // and Word draws them blank. HTML places a row's cells from the first column, so without
            // a cell for them the row's cells line up with the wrong columns of the rows around it.
            void AppendSkippedGridColumns(IElement tr, int columns, OfficeXmlNode width) {
                if (columns <= 0) {
                    return;
                }

                var cellElement = CreateOutputElement(htmlDoc, "td");
                if (columns > 1) {
                    SetOutputAttribute(cellElement, "colspan", columns.ToString(CultureInfo.InvariantCulture), "TableCell:colspan");
                }

                var cellStyles = new List<string>();
                if (GetWidthCss(ReadSkippedGridWidth(width)) is { } widthCss) {
                    cellStyles.Add($"width:{widthCss}");
                }
                // Padding would hold the cell, and its columns, wider than the grid gives them.
                cellStyles.Add("border:none");
                cellStyles.Add("padding:0");
                SetOutputAttribute(cellElement, "style", string.Join(";", cellStyles), "TableCell:style");
                tr.AppendChild(cellElement);
            }

            // The width only sizes a blank cell, so one that can't be read leaves the cell unsized
            // rather than failing the conversion.
            static WordTableWidth? ReadSkippedGridWidth(OfficeXmlNode width) {
                try {
                    return WordConverterNodes.ReadTableWidth(width);
                } catch (NotSupportedException) {
                    return null;
                }
            }

            void AppendTable(IElement parent, WordTable table, WordParagraph? captionParagraph = null, int nestingDepth = 0) {
                ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTableNestingDepth, nameof(options.MaxTableNestingDepth));
                if (nestingDepth >= options.MaxTableNestingDepth || containerDepth >= options.MaxTableNestingDepth) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.HtmlWord, "MaxTableNestingDepth", options.MaxTableNestingDepth, message: $"The Word table nesting exceeds the {options.MaxTableNestingDepth}-level HTML conversion limit.");
                }
                containerDepth++;
                try {
                    AppendTableContent(parent, table, captionParagraph, nestingDepth);
                } finally {
                    containerDepth--;
                }
            }

            void AppendTableContent(IElement parent, WordTable table, WordParagraph? captionParagraph, int nestingDepth) {
                var tableEl = CreateOutputElement(htmlDoc, "table");
                if (!string.IsNullOrWhiteSpace(table.Title)) {
                    SetOutputAttribute(tableEl, "aria-label", table.Title!, "Table:accessible-name");
                }
                if (!string.IsNullOrWhiteSpace(table.Description)) {
                    SetOutputAttribute(tableEl, "aria-description", table.Description!, "Table:accessible-description");
                }
                var tableStyles = new List<string>();
                // A table belongs to its own Word story even when HTML nests it inside a list item.
                if (parent.LocalName == "li" && options.DocumentOutput.Shell == OfficeHtmlShell.Document &&
                    DocumentHyphenates(document)) {
                    tableStyles.Add(AutoHyphensCss);
                }
                if (WordConverterNodes.IsTableRightToLeft(table.PropertiesNode())) tableStyles.Add("direction:rtl");
                if (WordConverterNodes.ResolveTableShading(table) is { Exists: true } tableShading) {
                    string? tableFill = WordConverterNodes.ResolveShadingFillColorHex(tableShading, table.Document);
                    tableStyles.Add("background-color:" + (tableFill != null ? "#" + tableFill : "transparent"));
                }
                // A table in a text box is sized against the box, not the page's text column.
                var tableWidth = nestingDepth == 0 && storyDepth == 0
                    ? GetTopLevelTableWidthCss(table, currentColumnWidthTwips ?? GetTextColumnWidthTwips(currentSection ?? table.Document.Sections.FirstOrDefault()))
                    : GetWidthCss(table.Width);
                if (!string.IsNullOrEmpty(tableWidth)) {
                    tableStyles.Add($"width:{tableWidth}");
                }
                // A centred or right-aligned table sits there in Word, which ignores its indent.
                OfficeHorizontalAlignment? tableAlignment = table.Alignment;
                if (tableAlignment == OfficeHorizontalAlignment.Center) {
                    tableStyles.Add("margin-left:auto");
                    tableStyles.Add("margin-right:auto");
                } else if (tableAlignment == OfficeHorizontalAlignment.Right) {
                    tableStyles.Add("margin-left:auto");
                }
                var tableIndent = table.PropertiesNode().WChild("tblInd");
                if (tableAlignment is null or OfficeHorizontalAlignment.Left &&
                    tableIndent.WInt32("w") is int indentTwips && indentTwips != 0 &&
                    (tableIndent.WAttr("type") is null or "dxa")) {
                    // tblInd lines the table up with indented paragraphs around it.
                    tableStyles.Add($"margin-left:{FormatTwips(indentTwips)}");
                }
                var tableCellSpacing = GetTableCellSpacingCss(table);
                if (!string.IsNullOrEmpty(tableCellSpacing)) {
                    tableStyles.Add($"border-spacing:{tableCellSpacing}");
                    tableStyles.Add("border-collapse:separate");
                } else {
                    tableStyles.Add("border-spacing:0");
                    tableStyles.Add("border-collapse:collapse");
                }
                if (tableStyles.Count > 0) {
                    SetOutputAttribute(tableEl, "style", string.Join(";", tableStyles), "Table:style");
                }
                if (captionParagraph != null) {
                    AppendTableCaption(tableEl, captionParagraph);
                }
                if (options.IncludeTableColumnGroups || ColumnsNeedTableGrid(table)) {
                    AppendColumnGroup(htmlDoc, tableEl, table);
                }

                int headerRowCount = 0;
                while (headerRowCount < table.Rows.Count && table.Rows[headerRowCount].RepeatHeaderRow) {
                    headerRowCount++;
                }
                // A table style's first-row formatting makes the first row a header even when it is
                // not marked to repeat; without this the header reads as data.
                TableFirstRowAppearance? firstRowAppearance = ResolveTableFirstRowAppearance(table);
                if (headerRowCount == 0 && firstRowAppearance != null) {
                    headerRowCount = 1;
                }
                bool hasFooterRow = table.ConditionalFormattingLastRow == true && table.Rows.Count > headerRowCount;
                IElement? thead = null;
                IElement? tbody = null;
                IElement? tfoot = null;

                for (int r = 0; r < table.Rows.Count; r++) {
                    var row = table.Rows[r];
                    var tr = CreateOutputElement(htmlDoc, "tr");
                    bool isHeaderRow = headerRowCount > 0 && r < headerRowCount;
                    bool isFooterRow = hasFooterRow && r == table.Rows.Count - 1;
                    OfficeXmlNode rowNode = row.RowNode;
                    OfficeXmlNode rowProperties = rowNode.WChild("trPr");
                    // An "at least" or exact row height; a table row's CSS height is a minimum, as Word's
                    // at-least rule is. An exact row that holds more is not clipped.
                    OfficeXmlNode rowHeight = rowProperties.WChild("trHeight");
                    if (rowHeight.WInt32("val") is int rowHeightTwips && rowHeightTwips > 0 && rowHeight.WAttr("hRule") != "auto") {
                        SetOutputAttribute(tr, "style", $"height:{FormatTwips(rowHeightTwips)}", "TableRow:height");
                    }
                    AppendSkippedGridColumns(tr, WordTableXml.GridBefore(rowNode), rowProperties.WChild("wBefore"));
                    for (int c = 0; c < row.Cells.Count; c++) {
                        var cell = row.Cells[c];
                        if (cell.HorizontalMerge == WordCellMerge.Continue || cell.VerticalMerge == WordCellMerge.Continue) {
                            continue;
                        }
                        var cellElement = CreateOutputElement(htmlDoc, isHeaderRow ? "th" : "td");
                        if (isHeaderRow) {
                            SetOutputAttribute(cellElement, "scope", "col", "TableCell:scope");
                        }
                        int colSpan = cell.ColumnSpan;
                        int rowSpan = cell.RowSpan;
                        if (colSpan > 1) {
                            SetOutputAttribute(cellElement, "colspan", colSpan.ToString(CultureInfo.InvariantCulture), "TableCell:colspan");
                        }
                        if (rowSpan > 1) {
                            SetOutputAttribute(cellElement, "rowspan", rowSpan.ToString(CultureInfo.InvariantCulture), "TableCell:rowspan");
                        }

                        var cellStyles = new List<string>();
                        var width = GetWidthCss(cell.Width);
                        if (!string.IsNullOrEmpty(width)) {
                            cellStyles.Add($"width:{width}");
                            // Word's cell width takes in the cell's margins, as a border box takes in its padding.
                            cellStyles.Add("box-sizing:border-box");
                        }
                        var cellAlignment = GetCellAlignment(cell);
                        var align = GetTextAlignCss(cellAlignment);
                        if (string.IsNullOrEmpty(align) && isHeaderRow) {
                            // Browser header alignment must not replace the source table's start edge.
                            align = WordConverterNodes.IsTableRightToLeft(table.PropertiesNode()) ? "right" : "left";
                        }
                        if (!string.IsNullOrEmpty(align)) {
                            cellStyles.Add($"text-align:{align}");
                        }
                        // Vertical alignment within table cells
                        if (cell.VerticalAlignment != null) {
                            string vAlign = "top";
                            if (cell.VerticalAlignment.Value == OfficeTextVerticalAlignment.Center) {
                                vAlign = "middle";
                            } else if (cell.VerticalAlignment.Value == OfficeTextVerticalAlignment.Bottom) {
                                vAlign = "bottom";
                            }
                            cellStyles.Add($"vertical-align:{vAlign}");
                        }
                        if (GetCellWritingMode(cell.TextDirection) is { } writingMode) {
                            cellStyles.Add("writing-mode:" + writingMode);
                        }
                        // Word's cell margins, not the browser's default padding.
                        cellStyles.Add("padding:" + string.Join(" ",
                            new[] { "top", "right", "bottom", "left" }.Select(_ =>
                                FormatPadding(WordConverterNodes.ResolveTableCellMarginTwips(cell, table, _)))));
                        OfficeXmlNode cellShading = WordConverterNodes.ResolveTableCellShading(cell);
                        if (cellShading.Exists) {
                            string? cellFill = WordConverterNodes.ResolveShadingFillColorHex(cellShading, cell.Document);
                            cellStyles.Add("background-color:" + (cellFill != null ? "#" + cellFill : "transparent"));
                        }
                        ReportTableBorderLimitations(cell, options, reportedTableBorderLosses, collapsedBorders: string.IsNullOrEmpty(tableCellSpacing));
                        var borderCss = GetBorderCss(cell);
                        if (borderCss.Count > 0) {
                            cellStyles.AddRange(borderCss);
                        }
                        if (isHeaderRow) {
                            // Header semantics must not introduce browser-default bold text.
                            cellStyles.Add("font-weight:normal");
                        }
                        if (r == 0 && firstRowAppearance != null) {
                            cellStyles.AddRange(firstRowAppearance.ToCss());
                        }
                        if (cellStyles.Count > 0) {
                            SetOutputAttribute(cellElement, "style", string.Join(";", cellStyles), "TableCell:style");
                        }

                        IElement? cellDefinitionList = null;
                        var cellElements = new List<WordElement>();
                        IEnumerable<WordElement> projectedCellElements = ExpandTableCellBlockContent(
                            cell.Document,
                            cell.Node(),
                            options.MaxDocumentElements,
                            cancellationToken);
                        foreach (WordElement wordElement in projectedCellElements) {
                            if (wordElement is WordParagraph candidate &&
                                cellElements.Count > 0 &&
                                cellElements[cellElements.Count - 1] is WordParagraph existing &&
                                SameParagraphElement(existing, candidate)) {
                                if ((!existing.IsBookmark && candidate.IsBookmark) ||
                                    candidate.Text.Length > existing.Text.Length ||
                                    IsEmptyDefinitionListParagraph(existing) && !IsEmptyDefinitionListParagraph(candidate)) {
                                    cellElements[cellElements.Count - 1] = candidate;
                                }
                                continue;
                            }

                            cellElements.Add(wordElement);
                        }
                        var cellListStack = new Stack<IElement>();
                        var cellItemStack = new Stack<IElement>();
                        var cellListNumberStack = new Stack<int>();
                        for (int elementIndex = 0; elementIndex < cellElements.Count; elementIndex++) {
                            if (cellElements[elementIndex] is WordTable nestedTable) {
                                cancellationToken.ThrowIfCancellationRequested();
                                bool belongsToListItem = IsMarkedListItemTable(nestedTable) ||
                                    IsFollowedByContinuingListParagraph(cellElements, elementIndex);
                                IElement nestedParent = cellItemStack.Count > 0 && belongsToListItem
                                    ? cellItemStack.Peek()
                                    : cellElement;
                                AppendTable(nestedParent, nestedTable, nestingDepth: nestingDepth + 1);
                                continue;
                            }
                            if (cellElements[elementIndex] is not WordParagraph p) {
                                continue;
                            }
                            if (p.IsEmpty &&
                                !p.IsBookmark &&
                                cellItemStack.Count > 0 &&
                                elementIndex > 0 &&
                                cellElements[elementIndex - 1] is WordTable &&
                                elementIndex + 1 < cellElements.Count &&
                                cellElements[elementIndex + 1] is WordParagraph nextListParagraph &&
                                GetCachedListInfo(nextListParagraph) != null) {
                                // A table cell must retain a paragraph after a nested table. HTML import can
                                // therefore leave an empty package carrier between that table and the next
                                // list item; it is not a user-authored block and must not close the list.
                                continue;
                            }
                            var cellListInfo = GetCachedListInfo(p);
                            if (cellListInfo != null && !IsNumberedHeading(p)) {
                                cellDefinitionList = null;
                                AppendListParagraph(cellElement, p, cellListInfo.Value, cellListStack, cellItemStack, cellListNumberStack);
                            } else if (IsCodeParagraphInCell(p)) {
                                ClearListStacks(cellListStack, cellItemStack, cellListNumberStack);
                                cellDefinitionList = null;
                                List<WordParagraph> codeParagraphs = new() { p };
                                WordParagraph lastCodeParagraph = p;
                                while (elementIndex + 1 < cellElements.Count &&
                                       cellElements[elementIndex + 1] is WordParagraph nextCodeParagraph &&
                                       IsCodeParagraphInCell(nextCodeParagraph)) {
                                    // Several run wrappers share one Word paragraph; its text is already in the block.
                                    if (!SameParagraphElement(nextCodeParagraph, lastCodeParagraph)) {
                                        codeParagraphs.Add(nextCodeParagraph);
                                        lastCodeParagraph = nextCodeParagraph;
                                    }
                                    elementIndex++;
                                }
                                codeParagraphs.RemoveAll(OmitHiddenCodeLine);
                                if (codeParagraphs.Count == 0) continue;
                                var pre = CreateOutputElement(htmlDoc, "pre");
                                var code = CreateOutputElement(htmlDoc, "code");
                                SetCodeBlockText(code, codeParagraphs);
                                pre.AppendChild(code);
                                cellElement.AppendChild(pre);
                            } else if (IsDefinitionListParagraph(p)) {
                                ClearListStacks(cellListStack, cellItemStack, cellListNumberStack);
                                if (IsEmptyDefinitionListParagraph(p)) {
                                    continue;
                                }
                                if (cellDefinitionList == null) {
                                    cellDefinitionList = CreateOutputElement(htmlDoc, "dl");
                                    cellElement.AppendChild(cellDefinitionList);
                                }
                                AppendDefinitionListItem(cellDefinitionList, p);
                            } else {
                                ClearListStacks(cellListStack, cellItemStack, cellListNumberStack);
                                cellDefinitionList = null;
                                AppendParagraph(cellElement, p);
                            }
                        }

                        tr.AppendChild(cellElement);
                    }
                    AppendSkippedGridColumns(tr, WordTableXml.GridAfter(rowNode), rowProperties.WChild("wAfter"));
                    if (headerRowCount == 0 && !hasFooterRow) {
                        tableEl.AppendChild(tr);
                    } else if (isHeaderRow) {
                        if (thead == null) {
                            thead = CreateOutputElement(htmlDoc, "thead");
                            tableEl.AppendChild(thead);
                        }
                        thead.AppendChild(tr);
                    } else if (isFooterRow) {
                        if (tfoot == null) {
                            tfoot = CreateOutputElement(htmlDoc, "tfoot");
                            tableEl.AppendChild(tfoot);
                        }
                        tfoot.AppendChild(tr);
                    } else {
                        if (tbody == null) {
                            tbody = CreateOutputElement(htmlDoc, "tbody");
                            tableEl.AppendChild(tbody);
                        }
                        tbody.AppendChild(tr);
                    }
                }
                parent.AppendChild(tableEl);
            }

            var formatMap = new Dictionary<string, (string? Type, string Css)>(StringComparer.Ordinal) {
                { "decimal", ("1", "decimal") },
                { "decimalZero", (null, "decimal-leading-zero") },
                { "lowerLetter", ("a", "lower-alpha") },
                { "upperLetter", ("A", "upper-alpha") },
                { "lowerRoman", ("i", "lower-roman") },
                { "upperRoman", ("I", "upper-roman") },
                { "russianLower", (null, "lower-russian") },
                { "russianUpper", (null, "upper-russian") },
                { "hebrew1", (null, "hebrew") },
                { "hebrew2", (null, "hebrew-2") },
                { "arabicAlpha", (null, "arabic-alpha") },
                { "arabicAbjad", (null, "arabic-abjad") },
                { "aiueo", (null, "hiragana") },
                { "iroha", (null, "hiragana-iroha") },
                { "aiueoFullWidth", (null, "katakana") },
                { "irohaFullWidth", (null, "katakana-iroha") },
            };

            var listMarkers = resolvedListMarkers ?? WordDocumentTraversal.BuildResolvedListMarkers(document);
            using var listInfoScope = WordDocumentTraversal.UseResolvedListMarkers(document, listMarkers);
            WordDocumentTraversal.ListInfo? GetCachedListInfo(WordParagraph paragraph) =>
                listMarkers.TryGetValue(paragraph, out var marker) ? marker.Info : null;

            // A heading numbered from its style ("1. Introduction") stays a heading, with Word's number
            // written before its text.
            bool IsNumberedHeading(WordParagraph para) {
                int headingLevel = para.Style.HasValue ? WordHeadingStyleMapper.GetLevelForHeadingStyle(para.Style.Value) : 0;
                return headingLevel > 0 && !IsBlockQuoteParagraph(para, headingLevel);
            }

            void AppendHeadingNumber(IElement heading, WordParagraph para) {
                if (!listMarkers.TryGetValue(para, out var resolved) ||
                    !resolved.Info.MarkerVisible ||
                    string.IsNullOrEmpty(resolved.Marker)) {
                    return;
                }

                // A heading has no list marker that could hold a picture.
                if (resolved.PictureBulletId is { } pictureBulletId) pictureBullets.ReportTextFallback(pictureBulletId);
                var number = CreateOutputElement(htmlDoc, "span");
                SetOutputAttribute(number, "class", HtmlWordRoundTripMarkers.HeadingNumberClass, "Heading:number");
                // Word follows the number with a tab or a space unless its level says nothing.
                string suffix = resolved.Info.LevelSuffix == WordListLevelSuffix.Nothing ? string.Empty : " ";
                WordCapsStyle caps = ResolveListMarkerCaps(para, resolved.Info);
                AddStyle(number, HeadingNumberCapsCss(para, caps));
                SetOutputText(htmlDoc, number, (caps == WordCapsStyle.Caps ? resolved.Marker.ToUpperInvariant() : resolved.Marker) + suffix, "Heading:number");
                heading.AppendChild(number);
            }

            string? GetListStyle(WordDocumentTraversal.ListInfo info, string marker, WordCapsStyle caps) {
                // A string marker has no gap of its own; two no-break spaces keep it off the text unless its level says nothing.
                string gap = info.LevelSuffix == WordListLevelSuffix.Nothing ? string.Empty : "\\a0\\a0 ";
                if (!info.MarkerVisible) return "none";
                var format = info.NumberFormat;
                if (format == WordNumberFormat.None) return QuoteCssListMarker(caps == WordCapsStyle.None ? marker : marker.ToUpperInvariant(), gap);
                if (format == WordNumberFormat.Bullet) {
                    return marker switch {
                        "o" or "◦" => "circle",
                        "■" or "§" => "square",
                        "-" => QuoteCssListMarker("-", gap),
                        "\u2013" => $"'\\2013{gap}'",
                        "\u2014" => $"'\\2014{gap}'",
                        "*" => QuoteCssListMarker("*", gap),
                        "+" => QuoteCssListMarker("+", gap),
                        "•" or "·" or "●" or "∙" or "" or null or "" => "disc",
                        _ => QuoteCssListMarker(marker, gap),
                    };
                }
                if (format != null && formatMap.TryGetValue(CapitalListFormat(format.Value.ToOpenXmlToken(), caps), out var map)) {
                    return map.Css;
                }
                return null;
            }

            static string QuoteCssListMarker(string marker, string gap) {
                var escaped = marker
                    .Replace("\\", "\\\\")
                    .Replace("'", "\\'")
                    // A style element's text ends at "</style", also inside a CSS string.
                    .Replace("<", "\\3c ")
                    .Replace("\r", "\\d ")
                    .Replace("\n", "\\a ")
                    .Replace("\t", "\\9 ");
                return $"'{escaped}{gap}'";
            }

            string? GetListType(WordDocumentTraversal.ListInfo info, string marker, WordCapsStyle caps) {
                if (!info.MarkerVisible) return null;
                var format = info.NumberFormat;
                if (format == WordNumberFormat.Bullet) {
                    return marker switch {
                        "o" or "◦" => "circle",
                        "■" or "§" => "square",
                        "-" or "\u2013" or "\u2014" or "*" or "+" => null,
                        "•" or "·" or "●" or "∙" or "" or null or "" => "disc",
                        _ => null,
                    };
                }
                if (format != null && formatMap.TryGetValue(CapitalListFormat(format.Value.ToOpenXmlToken(), caps), out var map)) {
                    return map.Type;
                }
                return null;
            }

            var listIndices = WordDocumentTraversal.BuildListIndices(document);
            var listCaps = new Dictionary<IElement, bool>();

            void ClearListStacks(Stack<IElement> lists, Stack<IElement> items, Stack<int> numberIds) {
                lists.Clear();
                items.Clear();
                numberIds.Clear();
            }

            void AppendListParagraph(
                IElement parent,
                WordParagraph paragraph,
                WordDocumentTraversal.ListInfo listInfo,
                Stack<IElement> lists,
                Stack<IElement> items,
                Stack<int> numberIds) {
                if (IsHiddenParagraph(htmlDoc, paragraph, options)) {
                    ReportHiddenTextOmitted(htmlDoc, document, options);
                    return;
                }
                int level = listInfo.Level;
                ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxListNestingDepth, nameof(options.MaxListNestingDepth));
                if (level < 0) throw new InvalidDataException("The Word list level is negative.");
                if (level >= options.MaxListNestingDepth) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.HtmlWord, nameof(options.MaxListNestingDepth), options.MaxListNestingDepth, message: $"The Word list level {level} exceeds the {options.MaxListNestingDepth}-level HTML conversion limit.");
                }
                int desiredListDepth = level + 1;

                while (lists.Count > desiredListDepth) {
                    lists.Pop();
                    numberIds.Pop();
                }
                while (items.Count > level) {
                    items.Pop();
                }

                bool ordered = listInfo.Ordered;
                string listTag = ordered ? "ol" : "ul";
                int numberId = paragraph._listNumberId.GetValueOrDefault();
                string marker = listMarkers.TryGetValue(paragraph, out var resolvedMarker) ? resolvedMarker.Marker : listInfo.LevelText ?? string.Empty;
                if (lists.Count == desiredListDepth
                    && (numberIds.Peek() != numberId
                        || !string.Equals(lists.Peek().TagName, listTag, StringComparison.OrdinalIgnoreCase))) {
                    lists.Pop();
                    numberIds.Pop();
                }

                HtmlPictureBullets.SizedPicture? pictureBullet = pictureBullets.Find(paragraph, listInfo);
                WordCapsStyle caps = ResolveListMarkerCaps(paragraph, listInfo);
                while (lists.Count < desiredListDepth) {
                    var listEl = CreateOutputElement(htmlDoc, listTag);
                    if (ordered) {
                        if (listIndices.TryGetValue(paragraph, out var indexInfo)) {
                            SetOutputAttribute(listEl, "start", indexInfo.Index.ToString(CultureInfo.InvariantCulture), "List:start");
                        } else {
                            SetOutputAttribute(listEl, "start", listInfo.Start.ToString(CultureInfo.InvariantCulture), "List:start");
                        }
                    }
                    var typeAttr = GetListType(listInfo, marker, caps);
                    if (!string.IsNullOrEmpty(typeAttr)) {
                        SetOutputAttribute(listEl, "type", typeAttr!, "List:type");
                    }
                    var listStyle = GetListStyle(listInfo, marker, caps);
                    listCaps[listEl] = caps != WordCapsStyle.None;
                    if ((options.IncludeListStyles || !listInfo.MarkerVisible) && !string.IsNullOrEmpty(listStyle)) {
                        SetOutputAttribute(listEl, "style", $"list-style-type:{listStyle}", "List:style");
                    }
                    if (options.IncludeListDefinitions) {
                        ApplyListDefinition(listEl, listInfo, listStyle, listDefinitions, options.AltChunkDepth > 0);
                    }
                    pictureBullets.ApplyToList(listEl, pictureBullet, lists.Concat(items), ref embeddedImageBytes);
                    if (items.Count > 0) {
                        items.Peek().AppendChild(listEl);
                    } else {
                        parent.AppendChild(listEl);
                    }
                    lists.Push(listEl);
                    numberIds.Push(numberId);
                }

                var li = CreateOutputElement(htmlDoc, "li");
                ApplyBookmarkId(li, paragraph);
                // A nested list inherits its parent item's suppression unless we restore the document rule.
                if (items.Count > 0 && options.DocumentOutput.Shell == OfficeHtmlShell.Document &&
                    DocumentHyphenates(document) && !SuppressesHyphenation(paragraph)) {
                    SetOutputAttribute(htmlDoc, li, "style", AutoHyphensCss, "List:hyphenation");
                } else {
                    ApplyManualHyphens(htmlDoc, li, paragraph);
                }
                // An item whose paragraph mark has other capitals than its list's first item.
                if (listCaps[lists.Peek()] != (caps != WordCapsStyle.None)) {
                    if (options.IncludeListStyles || options.IncludeListDefinitions) {
                        if (GetListStyle(listInfo, marker, caps) is { } itemStyle) AddStyle(li, new List<string> { "list-style-type:" + itemStyle });
                    } else if (GetListType(listInfo, marker, caps) is { } itemType) {
                        SetOutputAttribute(li, "type", itemType, "List:type");
                    }
                }
                pictureBullets.ApplyToItem(li, lists.Peek(), pictureBullet, ref embeddedImageBytes);
                lists.Peek().AppendChild(li);
                items.Push(li);
                if (InheritedAlignmentCss(li, paragraph, 0) is { } alignment) AddStyle(li, new List<string> { "text-align:" + alignment });
                AppendRuns(li, paragraph);
                // A list item's text starts at its left indent, where Word puts the text after the number: the paragraph's
                // own indent, otherwise its numbering level's.
                int listLineStart = paragraph.IndentStart is OfficeLength listIndent
                    ? checked((int)listIndent.ToTwips())
                    : listInfo.LeftIndentTwips ?? 0;
                LayOutTabs(li, paragraph, listLineStart, listLineStart);
            }

            void AppendHeaderFooterParagraph(IElement parent, WordParagraph paragraph) {
                WordDocumentTraversal.ListInfo? listInfo = GetCachedListInfo(paragraph);
                if (listInfo != null && !IsNumberedHeading(paragraph)) {
                    AppendListParagraph(parent, paragraph, listInfo.Value, listStack, itemStack, listNumberStack);
                    return;
                }

                CloseLists();
                AppendParagraph(parent, paragraph);
            }

            // A text box's paragraphs, lists and tables convert as the body's do, inside a frame drawn from the box.
            // Its lists are its own, so a box in a list item does not close or continue the item's list.
            int wordArtCount = 0;
            void SetTextBoxStyles(IElement box, List<string> styles) {
                // A text box starts a separate story even inside a list item or caption.
                if (options.DocumentOutput.Shell == OfficeHtmlShell.Document && DocumentHyphenates(document))
                    styles.Add(AutoHyphensCss);
                SetOutputAttribute(box, "style", string.Join(";", styles), "TextBox:style");
            }

            IElement CreateTextBoxElement(WordTextBox textBox) {
                var container = CreateOutputElement(htmlDoc, "div");
                SetOutputAttribute(container, "class", "officeimo-textbox", "TextBox:class");
                SetTextBoxStyles(container, GetTextBoxStyles(textBox, document));
                if (HasTextWarp(textBox) &&
                    CreateWordArtDrawing(htmlDoc, textBox, "officeimo-wordart-" + (++wordArtCount).ToString(CultureInfo.InvariantCulture), options) is { } wordArt) {
                    container.AppendChild(wordArt);
                    return container;
                }
                AppendStoryElements(container, textBox.Elements);
                return container;
            }

            // A shape group as one SVG drawing of its shapes. Its text boxes are laid over the drawing at their places,
            // in a positioned block that, like a text box, goes beside its paragraph rather than in it.
            (IElement Element, bool Anchored, bool Block)? CreateShapeGroupElement(WordParagraph run, OfficeXmlNode drawing, OfficeXmlNode diagram = default) {
                if (!WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout)) {
                    AddShapeGroupOmittedDiagnostic();
                    return null;
                }
                double width = layout.Width.ToPoints(), height = layout.Height.ToPoints();
                var groupTextBoxes = new List<WordShapeGroupTextBox>();
                bool omittedContent;
                OfficeDrawing? scene = diagram.Exists
                    ? WordShapeDrawing.CreateGroupDrawing(run, drawing, diagram, width, height, groupTextBoxes, out omittedContent, cancellationToken)
                    : WordShapeDrawing.CreateGroupDrawing(run, drawing, width, height, groupTextBoxes, out omittedContent, cancellationToken);
                if (omittedContent) {
                    AddExportDiagnostic(options, "word-shape-group-content-omitted",
                        "Pictures, geometry without a shared form or other content in a Word shape group were not drawn in HTML.",
                        OfficeConversionLossKind.Omission);
                }
                if (scene == null) return null;
                IElement? image = CreateDrawingImage(htmlDoc, () => scene, options, ref embeddedImageBytes, "shape group", "WordShapeGroup");
                if (image == null) {
                    AddShapeGroupOmittedDiagnostic();
                } else {
                    SetOutputAttribute(image, "alt", GetDrawingDescription(drawing) ?? string.Empty, "WordShapeGroup:alt");
                    SetOutputAttribute(image, "width", FormatPixels(width), "WordShapeGroup:width");
                    SetOutputAttribute(image, "height", FormatPixels(height), "WordShapeGroup:height");
                    AddExportDiagnostic(options, "word-shape-rendered-as-image",
                        "A Word shape is represented by a static SVG image; its editable geometry is not preserved in HTML.",
                        OfficeConversionLossKind.Approximation);
                }
                bool anchored = layout.Placement != WordDrawingPlacementKind.Inline;
                List<string>? placement = anchored ? GetDrawingFloatStyles(drawing, width, document) : null;
                // A rotated group turns as a whole, its text boxes with it, as a rotated shape does.
                double rotation = WordShapeDrawing.GetGroupRotation(drawing);
                if (rotation != 0D) {
                    (placement ??= new List<string>()).Insert(0, "transform:rotate(" + rotation.ToString("0.##", CultureInfo.InvariantCulture) + "deg)");
                }
                if (groupTextBoxes.Count == 0) {
                    if (image == null) return null;
                    if (placement != null) SetOutputAttribute(image, "style", string.Join(";", placement), "WordShapeGroup:style");
                    return (image, anchored, false);
                }

                var container = CreateOutputElement(htmlDoc, "div");
                SetOutputAttribute(container, "class", "officeimo-shape-group", "WordShapeGroup:class");
                var containerStyles = new List<string> { "position:relative", "width:" + FormatPoints(width), "height:" + FormatPoints(height) };
                if (placement != null) containerStyles.AddRange(placement);
                // Beside its paragraph, a group in the line of text stands where the paragraph aligns it.
                if (!anchored && AlignmentCss(WordRunFormatting.EnumerateEffectiveParagraphPropertySources(run)) is ("center" or "right") and var side) {
                    containerStyles.Add(side == "center" ? "margin:0 auto" : "margin-left:auto");
                }
                SetOutputAttribute(container, "style", string.Join(";", containerStyles), "WordShapeGroup:style");
                if (image != null) {
                    SetOutputAttribute(image, "style", "position:absolute;left:0;top:0;width:100%;height:100%", "WordShapeGroup:image");
                    container.AppendChild(image);
                }
                foreach (WordShapeGroupTextBox groupTextBox in groupTextBoxes) {
                    cancellationToken.ThrowIfCancellationRequested();
                    var box = CreateOutputElement(htmlDoc, "div");
                    SetOutputAttribute(box, "class", "officeimo-textbox", "TextBox:class");
                    OfficeXmlNode body = groupTextBox.Shape.Elements(WordXml.Wps, "bodyPr").FirstOrDefault();
                    var boxStyles = new List<string> {
                        "position:absolute",
                        "left:" + FormatPoints(groupTextBox.X),
                        "top:" + FormatPoints(groupTextBox.Y),
                        "width:" + FormatPoints(groupTextBox.Width),
                        "height:" + FormatPoints(groupTextBox.Height),
                        "box-sizing:border-box",
                    };
                    AddTextFrameStyles(boxStyles, GetBodyInsets(body), body.Attribute("anchor"));
                    if (groupTextBox.Rotation != 0D) {
                        boxStyles.Add("transform:rotate(" + groupTextBox.Rotation.ToString("0.##", CultureInfo.InvariantCulture) + "deg)");
                    }
                    SetTextBoxStyles(box, boxStyles);
                    AppendStoryElements(box, WordDocumentTraversal.ProjectStoryElements(document, groupTextBox.Content));
                    container.AppendChild(box);
                }
                return (container, anchored, true);
            }

            // A diagram is the shapes that Office stored of it, with text over them. Without a current stored drawing it is one
            // picture in an approximate layout, which its nodes describe.
            (IElement Element, bool Anchored, bool Block)? CreateSmartArtElement(WordParagraph run, OfficeXmlNode drawing) {
                var smartArt = new WordSmartArt(document, run, drawing);
                bool hasLayout = WordConverterNodes.TryReadDrawingLayout(drawing, out WordDrawingLayoutInfo layout);
                bool simplified = false;
                OfficeXmlNode group = hasLayout ? smartArt.CreateStoredDrawingGroup(layout.WidthPoints, layout.HeightPoints, out simplified) : default;
                if (group.Exists && CreateShapeGroupElement(run, drawing, group) is { } stored) {
                    if (simplified) AddExportDiagnostic(options, "word-smart-art-simplified",
                        "The stored drawing of a SmartArt diagram is shown with approximate fills, text formatting or, after an edit, text sizes and places.", OfficeConversionLossKind.Approximation);
                    return stored;
                }
                OfficeDrawing? approximate = null;
                var texts = new List<string>();
                try {
                    approximate = WordSmartArtDrawingRenderer.CreateDrawing(smartArt, out _, cancellationToken);
                    for (int index = 0; index < smartArt.NodeCount; index++) texts.Add(smartArt.GetNodeText(index));
                } catch (Exception exception) when (exception is InvalidOperationException or KeyNotFoundException or ArgumentOutOfRangeException or System.Xml.XmlException or
                    FormatException or OverflowException) {
                    // Damaged diagram data leaves out the diagram, not the document.
                }
                IElement? image = approximate == null ? null : CreateDrawingImage(htmlDoc, () => approximate, options, ref embeddedImageBytes, "SmartArt", "WordSmartArt");
                if (image == null) {
                    AddExportDiagnostic(options, "word-smart-art-omitted", "A SmartArt diagram was not drawn in HTML because its data could not be read.", OfficeConversionLossKind.Omission);
                    return null;
                }
                SetOutputAttribute(image, "alt", GetDrawingDescription(drawing) ?? string.Join(", ", texts.Where(text => !string.IsNullOrWhiteSpace(text))), "WordSmartArt:alt");
                SetOutputAttribute(image, "width", FormatPixels(approximate!.Width), "WordSmartArt:width");
                SetOutputAttribute(image, "height", FormatPixels(approximate.Height), "WordSmartArt:height");
                AddExportDiagnostic(options, "word-smart-art-layout-approximated",
                    "A SmartArt diagram without a current stored drawing is shown as a picture of its text in an approximate layout.", OfficeConversionLossKind.Approximation);
                bool anchored = hasLayout && layout.Placement != WordDrawingPlacementKind.Inline;
                if (anchored && GetDrawingFloatStyles(drawing, approximate.Width, document) is { } placement)
                    SetOutputAttribute(image, "style", string.Join(";", placement), "WordSmartArt:style");
                return (image, anchored, false);
            }

            void AddShapeGroupOmittedDiagnostic() =>
                AddExportDiagnostic(options, "word-shape-omitted",
                    "A Word shape group was not drawn in HTML because its frame or drawing could not be read.",
                    OfficeConversionLossKind.Omission);

            // A story's paragraphs, lists and tables convert as the body's do. Its lists are its own, so a story in a list
            // item does not close or continue the item's list.
            void AppendStoryElements(IElement container, IReadOnlyList<WordElement> storyElements) {
                if (containerDepth >= options.MaxTableNestingDepth) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.HtmlWord, "MaxTableNestingDepth", options.MaxTableNestingDepth, message: $"The Word text box nesting exceeds the {options.MaxTableNestingDepth}-level HTML conversion limit.");
                }
                containerDepth++;
                storyDepth++;
                try {
                    AppendStoryContent(container, storyElements);
                } finally {
                    containerDepth--;
                    storyDepth--;
                }
            }

            void AppendStoryContent(IElement container, IReadOnlyList<WordElement> storyElements) {
                var lists = new Stack<IElement>();
                var items = new Stack<IElement>();
                var numberIds = new Stack<int>();
                IReadOnlyList<WordElement> elements = storyElements;
                IReadOnlyList<WordElement> projected = WordDocumentTraversal.ExpandBlockContentControls(elements, cancellationToken);
                if (!ReferenceEquals(projected, elements)) {
                    AddExportDiagnostic(options, "block-content-control-flattened",
                        "Word block content controls were exported as static content. Their editing behavior is not represented in HTML.",
                        OfficeConversionLossKind.Approximation);
                    elements = projected;
                }
                // Elements holds one object per run of a paragraph, and each one writes the whole paragraph.
                // The one that carries the paragraph's bookmark is preferred, as in the document body.
                var appended = new HashSet<WordParagraph>(ParagraphElementComparer.Instance);
                for (int index = 0; index < elements.Count; index++) {
                    WordElement element = elements[index];
                    cancellationToken.ThrowIfCancellationRequested();
                    if (element is WordParagraph paragraph) {
                        if (!appended.Add(paragraph)) continue;
                        for (int next = index + 1; !paragraph.IsBookmark && next < elements.Count &&
                            elements[next] is WordParagraph sibling && SameParagraphElement(sibling, paragraph); next++) {
                            if (sibling.IsBookmark) paragraph = sibling;
                        }
                        if (GetCachedListInfo(paragraph) is { } listInfo && !IsNumberedHeading(paragraph)) {
                            AppendListParagraph(container, paragraph, listInfo, lists, items, numberIds);
                            continue;
                        }
                        ClearListStacks(lists, items, numberIds);
                        AppendParagraph(container, paragraph);
                    } else if (element is WordTable table) {
                        ClearListStacks(lists, items, numberIds);
                        AppendTable(container, table);
                    }
                }
            }

            var processedParagraphs = new HashSet<WordParagraph>(ParagraphElementComparer.Instance);
            List<string?> pageNames = options.IncludeSectionMetadata ? GetSectionPageNames(document) : new List<string?>();
            int sectionIndex = 0;
            // With section metadata each page-starting section is a page box. A section Word keeps on the
            // same page (a continuous or next-column break) is a block inside the current page box, which
            // keeps the headers and footers of the section that started the page.
            IElement? pageBox = null;
            WordSection? pageSection = null;
            int pageSectionIndex = 0;
            WordNoteLabels? pageLabels = null;
            void AppendPageFooters() {
                if (pageBox == null || pageSection == null) return;
                CloseLists();
                // The footer is laid out on its own page's text width, not that of the section after it.
                WordSection? bodySection = currentSection;
                int? bodyColumnWidthTwips = currentColumnWidthTwips;
                WordNoteLabels bodyLabels = noteMarks.Labels;
                noteMarks.Labels = pageLabels!;
                currentSection = pageSection;
                currentColumnWidthTwips = null;
                AppendHeaderFooterRegions(htmlDoc, pageBox, pageSection, pageSectionIndex, false, AppendHeaderFooterParagraph, (parent, table) => AppendTable(parent, table), CloseLists, options, cancellationToken);
                noteMarks.Labels = bodyLabels;
                currentSection = bodySection;
                currentColumnWidthTwips = bodyColumnWidthTwips;
            }
            foreach (var section in WordDocumentTraversal.EnumerateSections(document)) {
                cancellationToken.ThrowIfCancellationRequested();
                currentSection = section;
                IElement sectionContainer = body;
                bool startsPage = true;
                if (options.IncludeSectionMetadata) {
                    startsPage = pageBox == null || pageSection == null || StartsNewPage(section, pageSection);
                    if (startsPage) {
                        AppendPageFooters();
                        string? pageName = sectionIndex < pageNames.Count ? pageNames[sectionIndex] : null;
                        pageBox = CreateSectionElement(htmlDoc, section, sectionIndex, sectionIndex == 0, pageName, options);
                        pageSection = section;
                        pageSectionIndex = sectionIndex;
                        body.AppendChild(pageBox);
                        sectionContainer = pageBox;
                    } else {
                        CloseLists();
                        sectionContainer = CreateContinuedSectionElement(htmlDoc, section, sectionIndex, pageSection!, options);
                        pageBox!.AppendChild(sectionContainer);
                    }
                }
                // Finish the previous footer with its own numbering before starting this section's header.
                noteMarks.Labels = noteMarks.Labels.ForSection(section);
                if (startsPage) {
                    if (options.IncludeSectionMetadata) pageLabels = noteMarks.Labels;
                    AppendHeaderFooterRegions(htmlDoc, sectionContainer, section, sectionIndex, true, AppendHeaderFooterParagraph, (parent, table) => AppendTable(parent, table), CloseLists, options, cancellationToken);
                }
                // The body of a section set in columns flows through its own multi-column box, so its
                // header and footer keep the full width. Lists do not continue across that box.
                IElement sectionParent = sectionContainer;
                if (CreateSectionColumnsElement(htmlDoc, section, options, out int columnWidthTwips) is { } columnsElement) {
                    CloseLists();
                    sectionContainer.AppendChild(columnsElement);
                    sectionParent = columnsElement;
                    currentColumnWidthTwips = columnWidthTwips;
                }

                var elements = section.Elements;
                if (elements == null || elements.Count == 0) {
                    // Fallback: compose elements from paragraphs and tables when section enumeration yields none
                    var composed = new List<WordElement>(section.Paragraphs.Count + section.Tables.Count);
                    composed.AddRange(section.Paragraphs);
                    composed.AddRange(section.Tables);
                    elements = composed;
                }
                if (elements == null) {
                    continue;
                }
                var projectedElements = WordDocumentTraversal.ExpandBlockContentControls(elements, cancellationToken);
                if (!ReferenceEquals(projectedElements, elements)) {
                    AddExportDiagnostic(options, "block-content-control-flattened",
                        "Word block content controls were exported as static content. Their editing behavior is not represented in HTML.",
                        OfficeConversionLossKind.Approximation);
                    elements = projectedElements;
                }
                IElement? activeDefinitionList = null;
                for (int idx = 0; idx < elements.Count; idx++) {
                        var element = elements[idx];
                        if (element is WordParagraph paragraph) {
                        // Render each underlying OpenXml paragraph exactly once.
                        // Prefer the bookmark-bearing wrapper when multiple wrappers exist for the same paragraph.
                        if (processedParagraphs.Contains(paragraph)) {
                            continue;
                        }
                        if (!paragraph.IsBookmark) {
                            // Look ahead for a sibling wrapper (same underlying paragraph) that carries a bookmark
                            for (int j = idx + 1; j < elements.Count; j++) {
                                if (elements[j] is WordParagraph sibling && SameParagraphElement(sibling, paragraph)) {
                                    if (sibling.IsBookmark) { paragraph = sibling; }
                                    continue;
                                }
                                break;
                            }
                        }
                        processedParagraphs.Add(paragraph);
                        int nextDistinctIndex = FindNextDistinctElementIndex(elements, idx);
                        if (pendingDropCap != null && !SameParagraphElement(paragraph, dropCapOwner!)) {
                            // The paragraph after the drop cap did not take it; keep its letters in place.
                            WordParagraph unplacedDropCap = pendingDropCap;
                            pendingDropCap = null;
                            dropCapOwner = null;
                            AppendParagraph(sectionParent, unplacedDropCap);
                        }
                        if (IsCaptionParagraph(paragraph) && HasFigureCaptionMarker(paragraph, before: true) &&
                            nextDistinctIndex < elements.Count && elements[nextDistinctIndex] is WordParagraph figureContentParagraph) {
                            CloseLists();
                            activeDefinitionList = null;
                            var figure = CreateOutputElement(htmlDoc, "figure");
                            ApplyBookmarkId(figure, figureContentParagraph);
                            AppendFigureCaption(figure, paragraph);
                            AppendParagraph(figure, figureContentParagraph);
                            sectionParent.AppendChild(figure);
                            processedParagraphs.Add(figureContentParagraph);
                            idx = nextDistinctIndex;
                            continue;
                        }
                        if (!IsCaptionParagraph(paragraph) && nextDistinctIndex < elements.Count &&
                            elements[nextDistinctIndex] is WordParagraph trailingFigureCaption &&
                            IsCaptionParagraph(trailingFigureCaption) &&
                            HasFigureCaptionMarker(trailingFigureCaption, before: false)) {
                            CloseLists();
                            activeDefinitionList = null;
                            var figure = CreateOutputElement(htmlDoc, "figure");
                            ApplyBookmarkId(figure, paragraph);
                            AppendParagraph(figure, paragraph);
                            AppendFigureCaption(figure, trailingFigureCaption);
                            sectionParent.AppendChild(figure);
                            processedParagraphs.Add(trailingFigureCaption);
                            idx = nextDistinctIndex;
                            continue;
                        }
                        // A frame with its own structural role must keep its block in the output.
                        if (IsDropCapFrame(paragraph) && !HasStructuralBookmark(paragraph) &&
                            GetCachedListInfo(paragraph) == null && !IsNumberedHeading(paragraph) &&
                            !IsBlockQuoteParagraph(paragraph, 0) && !IsDefinitionListParagraph(paragraph) &&
                            !IsCaptionParagraph(paragraph) && !IsCodeParagraph(paragraph) &&
                            !IsHorizontalRuleParagraph(paragraph) && !paragraph.GetRuns().Any(HasGraphicContent) &&
                            !paragraph.Node().ModelDescendants("txbxContent").Any() && nextDistinctIndex < elements.Count &&
                            elements[nextDistinctIndex] is WordParagraph droppedInto &&
                            !IsCaptionParagraph(droppedInto) && !IsDropCapFrame(droppedInto) && !IsCodeParagraph(droppedInto) &&
                            paragraph.GetRuns().Any(run => !string.IsNullOrWhiteSpace(run.Text) && !IsHiddenRun(htmlDoc, run)) &&
                            droppedInto.GetRuns().Any(run => !string.IsNullOrWhiteSpace(run.Text) && !IsHiddenRun(htmlDoc, run))) {
                            CloseLists();
                            activeDefinitionList = null;
                            pendingDropCap = paragraph;
                            dropCapOwner = droppedInto;
                            continue;
                        }
                        if (TryAppendPlainParagraph(sectionParent, paragraph)) {
                            CloseLists();
                            activeDefinitionList = null;
                            continue;
                        }
                        if (IsCaptionParagraph(paragraph) && nextDistinctIndex < elements.Count && elements[nextDistinctIndex] is WordTable) {
                            activeDefinitionList = null;
                            continue;
                        }
                        var listInfo = GetCachedListInfo(paragraph);
                        if (listInfo != null && !IsNumberedHeading(paragraph)) {
                            activeDefinitionList = null;
                            AppendListParagraph(sectionParent, paragraph, listInfo.Value, listStack, itemStack, listNumberStack);
                        } else {
                            CloseLists();
                            if (IsDefinitionListParagraph(paragraph)) {
                                if (IsEmptyDefinitionListParagraph(paragraph)) {
                                    continue;
                                }
                                if (activeDefinitionList == null) {
                                    activeDefinitionList = CreateOutputElement(htmlDoc, "dl");
                                    sectionParent.AppendChild(activeDefinitionList);
                                }
                                AppendDefinitionListItem(activeDefinitionList, paragraph);
                            } else if (paragraph.IsImage && nextDistinctIndex < elements.Count && elements[nextDistinctIndex] is WordParagraph captionPara && string.Equals(captionPara.BuiltInStyleId, "Caption", StringComparison.Ordinal)) {
                                activeDefinitionList = null;
                                var figure = CreateOutputElement(htmlDoc, "figure");
                                ApplyBookmarkId(figure, paragraph);
                                AppendRuns(figure, paragraph);
                                var figCap = CreateOutputElement(htmlDoc, "figcaption");
                                if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(captionPara.StyleId)) {
                                    SetOutputAttribute(figCap, "class", GetSafeStyleClassName(captionPara.StyleId), "FigureCaption:class");
                                    paragraphStyles.Add(captionPara.StyleId!);
                                }
                                ApplyManualHyphens(htmlDoc, figCap, captionPara);
                                AppendRuns(figCap, captionPara);
                                LayOutTabs(figCap, captionPara, 0, 0);
                                figure.AppendChild(figCap);
                                sectionParent.AppendChild(figure);
                                processedParagraphs.Add(captionPara);
                                idx = nextDistinctIndex;
                            } else if (IsCaptionParagraph(paragraph) && nextDistinctIndex < elements.Count && elements[nextDistinctIndex] is WordParagraph imagePara && imagePara.IsImage) {
                                activeDefinitionList = null;
                                var figure = CreateOutputElement(htmlDoc, "figure");
                                ApplyBookmarkId(figure, imagePara);
                                var figCap = CreateOutputElement(htmlDoc, "figcaption");
                                if (options.IncludeParagraphClasses && !string.IsNullOrEmpty(paragraph.StyleId)) {
                                    SetOutputAttribute(figCap, "class", GetSafeStyleClassName(paragraph.StyleId), "FigureCaption:class");
                                    paragraphStyles.Add(paragraph.StyleId!);
                                }
                                ApplyManualHyphens(htmlDoc, figCap, paragraph);
                                AppendRuns(figCap, paragraph);
                                LayOutTabs(figCap, paragraph, 0, 0);
                                figure.AppendChild(figCap);
                                AppendRuns(figure, imagePara);
                                sectionParent.AppendChild(figure);
                                processedParagraphs.Add(imagePara);
                                idx = nextDistinctIndex;
                            } else if (IsCodeParagraph(paragraph)) {
                                activeDefinitionList = null;
                                List<WordParagraph> codeParagraphs = new() { paragraph };
                                WordParagraph lastCodeParagraph = paragraph;
                                while (idx + 1 < elements.Count && elements[idx + 1] is WordParagraph nextPara && GetCachedListInfo(nextPara) == null && IsCodeParagraph(nextPara)) {
                                    // Several run wrappers share one Word paragraph; its text is already in the block.
                                    if (!SameParagraphElement(nextPara, lastCodeParagraph)) {
                                        codeParagraphs.Add(nextPara);
                                        lastCodeParagraph = nextPara;
                                    }
                                    processedParagraphs.Add(nextPara);
                                    idx++;
                                }
                                codeParagraphs.RemoveAll(OmitHiddenCodeLine);
                                if (codeParagraphs.Count == 0) continue;
                                var pre = CreateOutputElement(htmlDoc, "pre");
                                ApplyBookmarkId(pre, codeParagraphs[0]);
                                var code = CreateOutputElement(htmlDoc, "code");
                                SetCodeBlockText(code, codeParagraphs);
                                pre.AppendChild(code);
                                sectionParent.AppendChild(pre);
                            } else {
                                activeDefinitionList = null;
                                var borderGroup = CollectBorderGroup(elements, idx, paragraph);
                                if (borderGroup.Count > 1) {
                                    foreach (WordParagraph member in borderGroup) {
                                        processedParagraphs.Add(member);
                                    }
                                    AppendBorderGroup(sectionParent, borderGroup);
                                } else {
                                    AppendParagraph(sectionParent, paragraph);
                                }
                            }
                        }
                    } else if (element is WordTableOfContents tableOfContent) {
                        CloseLists();
                        activeDefinitionList = null;
                        AppendTableOfContents(sectionParent, tableOfContent);
                    } else if (element is WordEmbeddedDocument embeddedDocument) {
                        CloseLists();
                        activeDefinitionList = null;
                        if (CreateAltChunkElement(htmlDoc, embeddedDocument, options, ref embeddedImageBytes, cancellationToken) is { } chunkElement) {
                            sectionParent.AppendChild(chunkElement);
                        }
                    } else if (element is WordTable table) {
                        CloseLists();
                        activeDefinitionList = null;
                        WordParagraph? captionParagraph = null;
                        int previousDistinctIndex = FindPreviousDistinctElementIndex(elements, idx);
                        int nextDistinctIndex = FindNextDistinctElementIndex(elements, idx);
                        if (previousDistinctIndex >= 0 && elements[previousDistinctIndex] is WordParagraph previousCaption && IsCaptionParagraph(previousCaption)) {
                            captionParagraph = previousCaption;
                        } else if (nextDistinctIndex < elements.Count && elements[nextDistinctIndex] is WordParagraph nextCaption && IsCaptionParagraph(nextCaption)) {
                            captionParagraph = nextCaption;
                            processedParagraphs.Add(nextCaption);
                            idx = nextDistinctIndex;
                        }
                        bool figureCaptionBefore = captionParagraph != null && HasFigureCaptionMarker(captionParagraph, before: true);
                        bool figureCaptionAfter = captionParagraph != null && HasFigureCaptionMarker(captionParagraph, before: false);
                        if (captionParagraph != null && (figureCaptionBefore || figureCaptionAfter)) {
                            var figure = CreateOutputElement(htmlDoc, "figure");
                            if (figureCaptionBefore) AppendFigureCaption(figure, captionParagraph);
                            AppendTable(figure, table);
                            if (figureCaptionAfter) AppendFigureCaption(figure, captionParagraph);
                            sectionParent.AppendChild(figure);
                        } else {
                            AppendTable(sectionParent, table, captionParagraph);
                        }
                    }
                }
                if (pendingDropCap != null) {
                    AppendParagraph(sectionParent, pendingDropCap);
                    pendingDropCap = null;
                    dropCapOwner = null;
                }
                if (!ReferenceEquals(sectionParent, sectionContainer)) {
                    CloseLists();
                    currentColumnWidthTwips = null;
                }
                if (options.IncludeSectionMetadata) {
                    CloseLists();
                } else if (options.IncludeHeadersAndFooters) {
                    CloseLists();
                    AppendHeaderFooterRegions(htmlDoc, sectionContainer, section, sectionIndex, false, AppendHeaderFooterParagraph, (parent, table) => AppendTable(parent, table), CloseLists, options, cancellationToken);
                }
                sectionIndex++;
            }
            AppendPageFooters();

            CloseLists();
            ResolveTableOfContentsLinks();

            DiscoverTransitiveNotes(htmlDoc, footnotes, footnoteMap, endnotes, endnoteMap, noteMarks, options, cancellationToken);
            AppendFootnotes(htmlDoc, body, footnotes, noteMarks, options, cancellationToken, (parent, paragraph) => AppendParagraph(parent, paragraph), CloseLists);
            AppendEndnotes(htmlDoc, body, endnotes, noteMarks, options, cancellationToken, (parent, paragraph) => AppendParagraph(parent, paragraph), CloseLists);
            AppendComments(htmlDoc, body, comments, IndexCommentRepliesByParent(documentComments), options, cancellationToken);
            AppendReviewInventories(htmlDoc, body, reviewInfo, fieldInfo, options);
            AppendListDefinitions(htmlDoc, head, listDefinitions, cancellationToken);
            pictureBullets.AppendStyles(htmlDoc, head);
            bool fragmentStyles = options.DocumentOutput.Shell == OfficeHtmlShell.Fragment &&
                options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None;
            bool nestedChunk = options.AltChunkDepth > 0;
            AppendStyleDefinitions(document, htmlDoc, head, paragraphStyles, runStyles, fragmentStyles || nestedChunk, nestedChunk, cancellationToken);
            ResolveBookmarkIds(htmlDoc, document);
            ApplyBodyKerning(htmlDoc, body, options);

            using var outputWriter = new BoundedHtmlWriter(
                options.MaxOutputCharacters,
                actual => ThrowExportLimitExceeded(options, "word-html-output-limit-exceeded", "Generated HTML exceeds the configured output-character limit.", "MaxOutputCharacters", actual, options.MaxOutputCharacters));
            if (options.DocumentOutput.Shell == OfficeHtmlShell.Document) {
                outputWriter.Write("<!doctype html>");
                outputWriter.Write(options.DocumentOutput.NewLine);
                htmlDoc.DocumentElement.ToHtml(outputWriter, HtmlMarkupFormatter.Instance);
            } else {
                bool wroteNode = false;
                if (options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None) {
                    foreach (IElement style in head.QuerySelectorAll("style,link[rel=stylesheet]")) {
                        if (wroteNode) outputWriter.Write(options.DocumentOutput.NewLine);
                        style.ToHtml(outputWriter, HtmlMarkupFormatter.Instance);
                        wroteNode = true;
                    }
                }
                foreach (INode node in body.ChildNodes) {
                    if (wroteNode) outputWriter.Write(options.DocumentOutput.NewLine);
                    node.ToHtml(outputWriter, HtmlMarkupFormatter.Instance);
                    wroteNode = true;
                }
            }
            OutputConstructionBudgets.Remove(htmlDoc);
            options.EmbeddedImageBytes = embeddedImageBytes;
            return outputWriter.ToString();
        }

        private static bool SameParagraphElement(WordParagraph left, WordParagraph right) =>
            left.Node().Equals(right.Node());

        private static int FindNextDistinctElementIndex(IReadOnlyList<WordElement> elements, int currentIndex) {
            WordParagraph? currentParagraph = elements[currentIndex] as WordParagraph;
            for (int index = currentIndex + 1; index < elements.Count; index++) {
                if (currentParagraph != null &&
                    elements[index] is WordParagraph candidate &&
                    SameParagraphElement(currentParagraph, candidate)) {
                    continue;
                }
                return index;
            }
            return elements.Count;
        }

        private static int FindPreviousDistinctElementIndex(IReadOnlyList<WordElement> elements, int currentIndex) {
            WordParagraph? currentParagraph = elements[currentIndex] as WordParagraph;
            for (int index = currentIndex - 1; index >= 0; index--) {
                if (currentParagraph != null &&
                    elements[index] is WordParagraph candidate &&
                    SameParagraphElement(currentParagraph, candidate)) {
                    continue;
                }
                return index;
            }
            return -1;
        }

        private sealed class ParagraphElementComparer : IEqualityComparer<WordParagraph> {
            internal static readonly ParagraphElementComparer Instance = new();

            public bool Equals(WordParagraph? left, WordParagraph? right) =>
                ReferenceEquals(left, right) ||
                (left != null && right != null && SameParagraphElement(left, right));

            public int GetHashCode(WordParagraph paragraph) {
                OfficeXmlNode identity = paragraph.Node();
                return identity.Exists ? identity.GetHashCode() : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(paragraph);
            }
        }

        private static string? NormalizeRunLanguage(string? language, string? documentLanguage) {
            var normalized = language?.Trim();
            if (string.IsNullOrEmpty(normalized)) {
                return null;
            }

            var normalizedDocumentLanguage = documentLanguage?.Trim();
            if (!string.IsNullOrEmpty(normalizedDocumentLanguage) &&
                string.Equals(normalized, normalizedDocumentLanguage, StringComparison.OrdinalIgnoreCase)) {
                return null;
            }

            return normalized;
        }
    }
}
