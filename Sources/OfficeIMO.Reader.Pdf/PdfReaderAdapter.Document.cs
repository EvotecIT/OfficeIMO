using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {

    /// <summary>
    /// Reads a PDF file and returns logical tables in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTable> ReadTables(string pdfPath, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExtractTables(Read(pdfPath, readerOptions, pdfOptions, cancellationToken), cancellationToken);
    }

    /// <summary>
    /// Reads a PDF stream and returns logical tables in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTable> ReadTables(Stream pdfStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExtractTables(Read(pdfStream, sourceName, readerOptions, pdfOptions, cancellationToken), cancellationToken);
    }

    /// <summary>
    /// Reads PDF bytes and returns logical tables in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTable> ReadTables(byte[] pdfBytes, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExtractTables(Read(pdfBytes, sourceName, readerOptions, pdfOptions, cancellationToken), cancellationToken);
    }

    /// <summary>
    /// Converts an already loaded logical PDF model into logical tables in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTable> ReadTables(PdfDocumentReadResult document, string sourceName = "document.pdf", ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExtractTables(Read(document, sourceName, readerOptions, pdfOptions, cancellationToken), cancellationToken);
    }

    /// <summary>
    /// Reads a PDF file and returns logical table export payloads in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTableExportBundle> ReadTableExports(string pdfPath, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, bool indentedJson = false, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExportTables(ReadTables(pdfPath, readerOptions, pdfOptions, cancellationToken), indentedJson, cancellationToken);
    }

    /// <summary>
    /// Reads a PDF stream and returns logical table export payloads in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTableExportBundle> ReadTableExports(Stream pdfStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, bool indentedJson = false, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExportTables(ReadTables(pdfStream, sourceName, readerOptions, pdfOptions, cancellationToken), indentedJson, cancellationToken);
    }

    /// <summary>
    /// Reads PDF bytes and returns logical table export payloads in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTableExportBundle> ReadTableExports(byte[] pdfBytes, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, bool indentedJson = false, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExportTables(ReadTables(pdfBytes, sourceName, readerOptions, pdfOptions, cancellationToken), indentedJson, cancellationToken);
    }

    /// <summary>
    /// Converts an already loaded logical PDF model into logical table export payloads in source order.
    /// </summary>
    public static IReadOnlyList<ReaderTableExportBundle> ReadTableExports(PdfDocumentReadResult document, string sourceName = "document.pdf", ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, bool indentedJson = false, CancellationToken cancellationToken = default) {
        return DocumentReaderEngine.ExportTables(ReadTables(document, sourceName, readerOptions, pdfOptions, cancellationToken), indentedJson, cancellationToken);
    }

    /// <summary>
    /// Reads a PDF file and returns the shared OfficeIMO read result envelope.
    /// </summary>
    public static OfficeDocumentReadResult ReadDocument(string pdfPath, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(pdfPath);
        if (pdfPath.Length == 0) throw new ArgumentException("PDF path cannot be empty.", nameof(pdfPath));
        if (!File.Exists(pdfPath)) throw new FileNotFoundException($"PDF file '{pdfPath}' doesn't exist.", pdfPath);

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        ReaderInputLimits.EnforceFileSize(pdfPath, effectiveReaderOptions.MaxInputBytes);
        var source = new SourceMetadata(ReaderSource.FromPath(pdfPath, effectiveReaderOptions.ComputeHashes, cancellationToken));
        PdfDocument pdf = OpenReaderPdf(pdfPath, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        PdfDocumentPreflight preflight = WithNativeLimits(() => pdf.Preflight(null, cancellationToken));
        PdfInspectionReadResult? inspection = LoadInspection(pdf, source, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        PdfDocumentReadResult document = inspection?.Document ?? LoadDocument(pdf, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        return BuildDocumentResult(document, source, effectiveReaderOptions, effectivePdfOptions, preflight, applyPageRanges: false, cancellationToken, inspection, pdf);
    }

    /// <summary>
    /// Reads a PDF stream and returns the shared OfficeIMO read result envelope.
    /// </summary>
    public static OfficeDocumentReadResult ReadDocument(Stream pdfStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(pdfStream);
        if (!pdfStream.CanRead) throw new ArgumentException("PDF stream must be readable.", nameof(pdfStream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        var source = new SourceMetadata(ReaderSource.FromName(sourceName, "document.pdf", effectiveReaderOptions));

        cancellationToken.ThrowIfCancellationRequested();
        PdfDocument pdf = OpenReaderPdf(pdfStream, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        MeasurePdf(source, pdfStream, pdf, effectiveReaderOptions.ComputeHashes);
        PdfDocumentPreflight preflight = WithNativeLimits(() => pdf.Preflight(null, cancellationToken));
        PdfInspectionReadResult? inspection = LoadInspection(pdf, source, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        PdfDocumentReadResult document = inspection?.Document ?? LoadDocument(pdf, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        return BuildDocumentResult(document, source, effectiveReaderOptions, effectivePdfOptions, preflight, applyPageRanges: false, cancellationToken, inspection, pdf);
    }

    /// <summary>
    /// Reads PDF bytes and returns the shared OfficeIMO read result envelope.
    /// </summary>
    public static OfficeDocumentReadResult ReadDocument(byte[] pdfBytes, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(pdfBytes);

        using var stream = new MemoryStream(pdfBytes, writable: false);
        return ReadDocument(stream, sourceName, readerOptions, pdfOptions, cancellationToken);
    }

    /// <summary>
    /// Converts an already loaded logical PDF model into the shared OfficeIMO read result envelope.
    /// </summary>
    public static OfficeDocumentReadResult ReadDocument(PdfDocumentReadResult document, string sourceName = "document.pdf", ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(sourceName);

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        var source = new SourceMetadata(ReaderSource.FromName(sourceName, "document.pdf", effectiveReaderOptions));

        return BuildDocumentResult(document, source, effectiveReaderOptions, effectivePdfOptions, preflight: null, applyPageRanges: true, cancellationToken);
    }

    private static OfficeDocumentReadResult BuildDocumentResult(PdfDocumentReadResult document, SourceMetadata source,
        ReaderOptions readerOptions, ReaderPdfOptions pdfOptions, PdfDocumentPreflight? preflight, bool applyPageRanges,
        CancellationToken cancellationToken, PdfInspectionReadResult? inspection = null, PdfDocument? pdf = null) =>
        WithNativeLimits(() => BuildDocumentResultCore(document, source, readerOptions, pdfOptions, preflight, applyPageRanges, cancellationToken, inspection, pdf));

    private static OfficeDocumentReadResult BuildDocumentResultCore(PdfDocumentReadResult document, SourceMetadata source, ReaderOptions readerOptions, ReaderPdfOptions pdfOptions, PdfDocumentPreflight? preflight, bool applyPageRanges, CancellationToken cancellationToken, PdfInspectionReadResult? inspection = null, PdfDocument? pdf = null) {
        if (readerOptions.Projection == ReaderProjection.TextAndMetadata)
            return BuildTextAndMetadataResult(document, source, readerOptions, pdfOptions, preflight, applyPageRanges, cancellationToken, inspection, pdf);
        var markdownOptions = ReaderPdfOptions.CloneMarkdownOptions(pdfOptions.MarkdownOptions) ?? ReaderPdfOptions.CreateOfficeIMOProfile().MarkdownOptions!;
        markdownOptions.IncludePageSeparators = false;
        IReadOnlyList<PdfLogicalPage> pages = applyPageRanges ? GetReaderPages(document, pdfOptions) : document.Pages;
        var pageEnds = new List<int>(pages.Count);
        string markdown = BuildMarkdown(pages, markdownOptions, pageEnds);
        ReaderChunk[] chunks = Read(document, source, readerOptions, pdfOptions, applyPageRanges, cancellationToken, pdf)
            .Concat(BuildInspectionWarningChunks(inspection, source, includeWarningText: !pdfOptions.AllowPartialPageResults)).ToArray();
        // Attachment tables and visuals belong to their nested documents, not to this PDF's pages.
        ReaderChunk[] ownChunks = chunks.Where(chunk => !IsAttachmentChunk(chunk, source)).ToArray();
        ReaderTable[] tables = DocumentReaderEngine.ExtractTables(ownChunks, cancellationToken).ToArray();
        OfficeDocumentBlock[] blocks = BuildDocumentBlocks(pages, source).ToArray();
        List<OfficeDocumentAsset> assets = BuildDocumentAssets(pages, source).ToList();
        OfficeDocumentLink[] links = BuildDocumentLinks(pages, source, cancellationToken).ToArray();
        OfficeDocumentFormField[] forms = BuildDocumentForms(pages, source).ToArray();
        OfficeDocumentOcrCandidate[] ocrCandidates = BuildDocumentOcrCandidates(pages, source, assets, pdfOptions, cancellationToken).ToArray();
        if (!pdfOptions.ChunkByPage && ocrCandidates.Length > 0) SetPageEnds(ocrCandidates, ownChunks, pages, source, markdown, pageEnds);

        var result = new OfficeDocumentReadResult {
            Kind = ReaderInputKind.Pdf,
            Source = new OfficeDocumentSource {
                Path = source.Path,
                SourceId = source.SourceId,
                SourceHash = source.SourceHash,
                LastWriteUtc = source.LastWriteUtc,
                Length = source.Length,
                Title = document.Properties.Title,
                Author = document.Properties.Author,
                Subject = document.Properties.Subject,
                Keywords = document.Properties.Keywords
            },
            CapabilitiesUsed = BuildCapabilitiesUsed(pdfOptions),
            Markdown = markdown,
            Chunks = chunks,
            Metadata = BuildDocumentMetadata(document, source, preflight, applyPageRanges ? pages : null, tables, ocrCandidates, pdfOptions),
            Pages = BuildDocumentPages(pages, source, blocks, tables, assets, links, forms, ocrCandidates, cancellationToken),
            Blocks = blocks,
            Tables = tables,
            Assets = assets,
            Links = links,
            Forms = forms,
            OcrCandidates = ocrCandidates,
            Visuals = ownChunks
                .Where(chunk => chunk.Visuals != null)
                .SelectMany(chunk => chunk.Visuals!)
                .ToArray(),
            Diagnostics = BuildDocumentDiagnostics(chunks, ocrCandidates, preflight, pages, source, inspection is not null,
                FindUnreviewedImagePages(pages, pdfOptions, cancellationToken))
        };
        return AddInspectionEvidence(result, pages, inspection, readerOptions, source, cancellationToken);
    }

    private static IReadOnlyList<string> BuildCapabilitiesUsed(ReaderPdfOptions options) {
        var capabilities = new List<string> {
            "officeimo.reader.pdf",
            "officeimo.pdf.logical-document",
            "officeimo.pdf.logical-markdown",
            "officeimo.reader.pdf.pages.native"
        };
        if (options.IncludeParagraphContinuationMetadata) {
            capabilities.Add("officeimo.pdf.paragraph-continuations");
        }
        return capabilities.AsReadOnly();
    }

    internal static IReadOnlyList<OfficeDocumentPage> BuildDocumentPages(
        IReadOnlyList<PdfLogicalPage> pages,
        SourceMetadata source,
        IReadOnlyList<OfficeDocumentBlock> blocks,
        IReadOnlyList<ReaderTable> tables,
        IReadOnlyList<OfficeDocumentAsset> assets,
        IReadOnlyList<OfficeDocumentLink> links,
        IReadOnlyList<OfficeDocumentFormField> forms,
        IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates,
        CancellationToken cancellationToken) {
        if (pages.Count == 0) {
            return Array.Empty<OfficeDocumentPage>();
        }

        var blocksByPage = ReaderContainers.Group(blocks, static block => block.Location, bySelection: true, cancellationToken);
        var tablesByPage = ReaderContainers.Group(tables, static table => table.Location, bySelection: true, cancellationToken);
        var assetsByPage = ReaderContainers.Group(assets, static asset => asset.Location, bySelection: true, cancellationToken);
        var linksByPage = ReaderContainers.Group(links, static link => link.Location, bySelection: true, cancellationToken);
        var formsByPage = ReaderContainers.Group(forms, static form => form.Location, bySelection: true, cancellationToken);
        var candidatesByPage = ReaderContainers.Group(ocrCandidates, static candidate => candidate.Location, bySelection: true, cancellationToken);
        var result = new List<OfficeDocumentPage>(pages.Count);
        for (int i = 0; i < pages.Count; i++) {
            PdfLogicalPage page = pages[i];
            int selectionIndex = GetPageSelectionIndex(source, i);
            ReaderLocation location = BuildLocation(source, page.PageNumber, selectionIndex, "page", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture));
            var key = ReaderContainers.GetKey(location, bySelection: true);
            result.Add(new OfficeDocumentPage {
                Number = page.PageNumber,
                Width = page.Width,
                Height = page.Height,
                RotationDegrees = page.RotationDegrees,
                Location = location,
                Blocks = blocksByPage[key].ToArray(),
                Tables = tablesByPage[key].ToArray(),
                Assets = assetsByPage[key].ToArray(),
                Links = linksByPage[key].ToArray(),
                Forms = formsByPage[key].ToArray(),
                OcrCandidates = candidatesByPage[key].ToArray()
            });
        }

        return result.AsReadOnly();
    }

    private static IEnumerable<OfficeDocumentBlock> BuildDocumentBlocks(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfLogicalPage page = pages[pageIndex];
            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            IReadOnlyList<PdfLogicalReadingOrderItem> readingOrder = PdfLogicalReadingOrderAnalysis.Analyze(page, PdfLogicalReadingOrderScope.PageContent);
            Dictionary<int, List<OfficeDocumentBlock>>? formBlocks = BuildFormValueBlocks(page, readingOrder, source, selectionIndex);
            PdfLogicalListItem[] projectedLists = readingOrder
                .Where(static item => item.Kind == PdfLogicalReadingOrderKind.ListItem)
                .Select(item => page.ListItems[item.SourceIndex]).ToArray();
            var headings = new Dictionary<PdfLogicalTextBlock, PdfLogicalHeading>();
            foreach (PdfLogicalHeading heading in page.Headings) {
                foreach (PdfLogicalTextBlock line in heading.Lines) headings[line] = heading;
            }
            int tableIndex = 0;
            for (int elementIndex = 0; elementIndex <= page.Elements.Count; elementIndex++) {
                // Filled form values follow the element they come after in reading order.
                if (formBlocks is not null && formBlocks.TryGetValue(elementIndex - 1, out List<OfficeDocumentBlock>? values)) {
                    foreach (OfficeDocumentBlock value in values) yield return value;
                }
                if (elementIndex == page.Elements.Count) break;
                IPdfLogicalElement element = page.Elements[elementIndex];
                if (element is PdfLogicalTextBlock textBlock) {
                    if (textBlock.IsTableContent) continue;
                    // The first line stands for a heading that wraps.
                    if (headings.TryGetValue(textBlock, out PdfLogicalHeading? heading) && !ReferenceEquals(heading.Line, textBlock)) continue;
                    PdfLogicalListItem? listItem = FindListItem(projectedLists, textBlock);
                    if (listItem is not null && !ReferenceEquals(listItem.Line, textBlock)) continue;
                    string kind = heading != null
                        ? "heading"
                        : listItem != null
                            ? "list-item"
                            : ToDocumentBlockKind(textBlock.Kind);
                    yield return new OfficeDocumentBlock {
                        Id = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-block-" + elementIndex.ToString("D4", CultureInfo.InvariantCulture),
                        Kind = kind,
                        Text = heading?.Text ?? (listItem is null ? null : FormatListItemText(listItem)) ?? textBlock.Text,
                        Level = heading?.Level ?? listItem?.Level,
                        Marker = listItem?.Marker,
                        Location = BuildLocation(source, page.PageNumber, selectionIndex, kind, "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-block-" + elementIndex.ToString("D4", CultureInfo.InvariantCulture)),
                        Region = new OfficeDocumentRegion {
                            X = textBlock.XStart,
                            Y = textBlock.BaselineY,
                            Width = Math.Max(0D, textBlock.XEnd - textBlock.XStart),
                            Height = 0D
                        }
                    };
                } else if (element is PdfLogicalLeaderRow leaderRow) {
                    yield return new OfficeDocumentBlock {
                        Id = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-block-" + elementIndex.ToString("D4", CultureInfo.InvariantCulture),
                        Kind = "leader-row",
                        Text = leaderRow.Label + "\t" + leaderRow.Value,
                        Marker = leaderRow.Label,
                        Location = BuildLocation(source, page.PageNumber, selectionIndex, "leader-row", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-block-" + elementIndex.ToString("D4", CultureInfo.InvariantCulture))
                    };
                } else if (element is PdfLogicalTable table) {
                    // Regions of text and tables share user space, also where the table has visual bounds.
                    (double left, double bottom, double right, double top) = table.GetUserBounds(page);
                    yield return new OfficeDocumentBlock {
                        Id = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-table-" + tableIndex.ToString("D4", CultureInfo.InvariantCulture),
                        Kind = "table",
                        // The table's text lives in its cells. This block supplies geometry and identity only.
                        Text = string.Empty,
                        Location = BuildLocation(source, page.PageNumber, selectionIndex, "table", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-table-" + tableIndex.ToString(CultureInfo.InvariantCulture)),
                        Region = new OfficeDocumentRegion {
                            X = left,
                            Y = bottom,
                            Width = right - left,
                            Height = top - bottom
                        }
                    };
                    tableIndex++;
                }
            }
        }
    }

    /// <summary>Builds a block for every filled form value, keyed by the index of the page element it follows: its label, or else the element before it (-1 for the page start).</summary>
    private static Dictionary<int, List<OfficeDocumentBlock>>? BuildFormValueBlocks(PdfLogicalPage page,
        IReadOnlyList<PdfLogicalReadingOrderItem> readingOrder, SourceMetadata source, int selectionIndex) {
        if (page.FormWidgets.Count == 0) return null;
        string?[] values = PdfLogicalFormText.GetVisibleValues(page);
        if (Array.TrueForAll(values, static value => value is null)) return null;
        var elementIndexes = new Dictionary<IPdfLogicalElement, int>(page.Elements.Count);
        for (int index = 0; index < page.Elements.Count; index++) elementIndexes[page.Elements[index]] = index;
        var blocks = new Dictionary<int, List<OfficeDocumentBlock>>();
        int previous = -1;
        foreach (PdfLogicalReadingOrderItem item in readingOrder) {
            if (item.Kind != PdfLogicalReadingOrderKind.FormWidget) {
                IPdfLogicalElement? element = item.Kind switch {
                    PdfLogicalReadingOrderKind.TextBlock => page.TextBlocks[item.SourceIndex],
                    PdfLogicalReadingOrderKind.Heading => page.Headings[item.SourceIndex].Lines.LastOrDefault(),
                    PdfLogicalReadingOrderKind.Paragraph => page.Paragraphs[item.SourceIndex].Lines.LastOrDefault(),
                    PdfLogicalReadingOrderKind.ListItem => page.ListItems[item.SourceIndex].Lines.LastOrDefault(),
                    PdfLogicalReadingOrderKind.Table => page.Tables[item.SourceIndex],
                    _ => null
                };
                if (element is not null && elementIndexes.TryGetValue(element, out int position)) previous = position;
                continue;
            }
            if (values[item.SourceIndex] is not string value) continue;
            PdfLogicalFormWidget widget = page.FormWidgets[item.SourceIndex];
            string id = "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-form-value-" + item.SourceIndex.ToString("D4", CultureInfo.InvariantCulture);
            int anchor = PdfLogicalFormText.FindLabel(page, widget) is PdfLogicalTextBlock label && elementIndexes.TryGetValue(label, out int labelIndex)
                ? labelIndex : previous;
            if (!blocks.TryGetValue(anchor, out List<OfficeDocumentBlock>? following)) blocks.Add(anchor, following = new());
            following.Add(new OfficeDocumentBlock {
                Id = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + id,
                Kind = "form-field",
                Text = value,
                Marker = widget.FieldName,
                Location = BuildLocation(source, page.PageNumber, selectionIndex, "form-field", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + id),
                Region = new OfficeDocumentRegion { X = widget.X1, Y = widget.Y1, Width = widget.Width, Height = widget.Height }
            });
        }
        return blocks;
    }

    private static IEnumerable<OfficeDocumentAsset> BuildDocumentAssets(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfLogicalPage page = pages[pageIndex];
            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            for (int imageIndex = 0; imageIndex < page.Images.Count; imageIndex++) {
                PdfLogicalImage image = page.Images[imageIndex];
                string imageObjectId = image.SourceImage.ObjectNumber > 0
                    ? image.SourceImage.ObjectNumber.ToString(CultureInfo.InvariantCulture)
                    : image.ResourceName;
                string assetId = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-image-" + imageIndex.ToString("D4", CultureInfo.InvariantCulture);
                yield return new OfficeDocumentAsset {
                    Id = assetId,
                    Kind = "image",
                    MediaType = image.ContentType,
                    Extension = image.SourceImage.FileExtension,
                    AltText = image.PrimaryRegion?.AltText,
                    FileName = OfficeDocumentAssetNaming.BuildFileName(assetId, image.SourceImage.FileExtension),
                    Width = image.Width,
                    Height = image.Height,
                    Length = image.SourceImage.Bytes.LongLength,
                    PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(image.SourceImage.Bytes),
                    PayloadBytes = image.SourceImage.Bytes,
                    SourceObjectId = imageObjectId,
                    Region = BuildImageAssetRegion(image),
                    Location = BuildLocation(source, page.PageNumber, selectionIndex, "image", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-image-" + imageIndex.ToString(CultureInfo.InvariantCulture))
                };
            }
        }
    }

    private static OfficeDocumentRegion? BuildImageAssetRegion(PdfLogicalImage image) {
        PdfImagePlacement? placement = image.PrimaryPlacement;
        if (placement == null) {
            return null;
        }

        return new OfficeDocumentRegion {
            X = placement.X,
            Y = placement.Y,
            Width = placement.Width,
            Height = placement.Height
        };
    }

    private static IEnumerable<OfficeDocumentLink> BuildDocumentLinks(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source, CancellationToken cancellationToken) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfLogicalPage page = pages[pageIndex];
            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            string?[] texts = PdfLogicalInlineText.GetLinkTexts(page, cancellationToken);
            for (int linkIndex = 0; linkIndex < page.Links.Count; linkIndex++) {
                PdfLogicalLinkAnnotation link = page.Links[linkIndex];
                yield return new OfficeDocumentLink {
                    Id = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                    Kind = GetLinkKind(link),
                    Uri = link.Uri,
                    DestinationName = link.DestinationName,
                    DestinationPageNumber = link.DestinationPageNumber,
                    DestinationMode = link.DestinationMode?.ToString(),
                    DestinationTop = NormalizeFiniteCoordinate(link.DestinationTop),
                    DestinationLeft = NormalizeFiniteCoordinate(link.DestinationLeft),
                    DestinationBottom = NormalizeFiniteCoordinate(link.DestinationBottom),
                    DestinationRight = NormalizeFiniteCoordinate(link.DestinationRight),
                    NamedAction = link.NamedAction,
                    RemoteFile = link.RemoteFile,
                    RemoteDestinationName = link.RemoteDestinationName,
                    RemoteDestinationPageNumber = link.RemoteDestinationPageNumber,
                    RemoteDestinationMode = link.RemoteDestinationMode?.ToString(),
                    RemoteDestinationTop = NormalizeFiniteCoordinate(link.RemoteDestinationTop),
                    RemoteDestinationLeft = NormalizeFiniteCoordinate(link.RemoteDestinationLeft),
                    RemoteDestinationBottom = NormalizeFiniteCoordinate(link.RemoteDestinationBottom),
                    RemoteDestinationRight = NormalizeFiniteCoordinate(link.RemoteDestinationRight),
                    Text = texts[linkIndex] ?? link.Contents,
                    Location = BuildLocation(source, page.PageNumber, selectionIndex, "link", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-link-" + linkIndex.ToString(CultureInfo.InvariantCulture)),
                    Region = new OfficeDocumentRegion {
                        X = link.X1,
                        Y = link.Y1,
                        Width = link.Width,
                        Height = link.Height
                    }
                };
            }
        }
    }

    private static IEnumerable<OfficeDocumentFormField> BuildDocumentForms(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfLogicalPage page = pages[pageIndex];
            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            for (int formIndex = 0; formIndex < page.FormWidgets.Count; formIndex++) {
                PdfLogicalFormWidget widget = page.FormWidgets[formIndex];
                yield return new OfficeDocumentFormField {
                    Id = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-form-" + formIndex.ToString("D4", CultureInfo.InvariantCulture),
                    Name = widget.FieldName,
                    Kind = widget.Field.Kind.ToString(),
                    Value = widget.Field.IsPassword ? null : widget.Value,
                    IsReadOnly = widget.Field.IsReadOnly || widget.IsReadOnly,
                    IsRequired = widget.Field.IsRequired,
                    Location = BuildLocation(source, page.PageNumber, selectionIndex, "form-widget", "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-form-" + formIndex.ToString(CultureInfo.InvariantCulture)),
                    Region = new OfficeDocumentRegion {
                        X = widget.X1,
                        Y = widget.Y1,
                        Width = widget.Width,
                        Height = widget.Height
                    }
                };
            }
        }
    }

    private static IReadOnlyList<OfficeDocumentMetadataEntry> BuildDocumentMetadata(PdfDocumentReadResult document, SourceMetadata source, PdfDocumentPreflight? preflight, IReadOnlyList<PdfLogicalPage>? selectedPages, IReadOnlyList<ReaderTable> tables, IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates, ReaderPdfOptions pdfOptions, bool textAndMetadata = false) {
        var entries = new List<OfficeDocumentMetadataEntry>();
        HashSet<int>? selectedPageNumbers = BuildSelectedPageNumberSet(selectedPages);
        AddMetadata(entries, "pdf-catalog-page-mode", "pdf.catalog", "PageMode", document.Catalog.CatalogPageMode);
        AddMetadata(entries, "pdf-catalog-page-layout", "pdf.catalog", "PageLayout", document.Catalog.CatalogPageLayout);
        AddMetadata(entries, "pdf-catalog-version", "pdf.catalog", "Version", document.Catalog.CatalogVersion);
        AddMetadata(entries, "pdf-catalog-language", "pdf.catalog", "Language", document.Catalog.CatalogLanguage);
        AddCountMetadata(entries, "pdf-outline-count", "pdf.outline", "Count", CountOutlines(document.Catalog.Bookmarks, selectedPageNumbers));
        AddCountMetadata(entries, "pdf-named-destination-count", "pdf.destination", "Count", CountNamedDestinations(document.Catalog.NamedDestinations, selectedPageNumbers));
        AddAttachmentMetadata(entries, document.Catalog.Attachments);
        AddOutputIntentMetadata(entries, document.Catalog.OutputIntents);
        AddOptionalContentMetadata(entries, document.Catalog.OptionalContent);
        AddTaggedContentMetadata(entries, document.Catalog.TaggedContent);
        AddXmpMetadata(entries, document.Catalog.XmpMetadata);
        AddSecurityMetadata(entries, document.Catalog.Security);
        AddCountMetadata(entries, "pdf-catalog-action-count", "pdf.catalog.action", "Count", document.Catalog.CatalogActions.Count);
        AddCountMetadata(entries, "pdf-form-field-count", "pdf.form", "Count", CountFormFields(document.Catalog.FormFields, selectedPageNumbers));
        if (!textAndMetadata) AddImageGeometryMetadata(entries, selectedPages ?? document.Pages);
        if (!textAndMetadata) AddTableQualityMetadata(entries, tables);
        if (!textAndMetadata && pdfOptions.IncludeParagraphContinuationMetadata) {
            AddParagraphContinuationMetadata(entries, document, source, selectedPages, pdfOptions.ParagraphContinuationOptions);
        }
        if (!textAndMetadata) AddOcrCandidateMetadata(entries, ocrCandidates);
        AddLinkMetadata(entries, selectedPages ?? document.Pages);
        AddAnnotationMetadata(entries, source, selectedPages ?? document.Pages);
        if (!textAndMetadata) AddFormWidgetMetadata(entries, selectedPages ?? document.Pages);
        AddActionMetadata(entries, document, selectedPages ?? document.Pages);
        AddMetadata(entries, "pdf-acroform-need-appearances", "pdf.form", "NeedAppearances", ToMetadataText(document.Catalog.AcroFormNeedAppearances), "boolean");
        AddMetadata(entries, "pdf-acroform-signature-flags", "pdf.form", "SignatureFlags", ToMetadataText(document.Catalog.AcroFormSignatureFlags), "number");
        AddAcroFormXfaMetadata(entries, document.Catalog.AcroFormXfa);
        entries.AddRange(BuildPdfPreflightMetadata(preflight));

        if (document.Catalog.OpenAction != null && IsSelectedPage(document.Catalog.OpenAction.PageNumber, selectedPageNumbers)) {
            entries.Add(new OfficeDocumentMetadataEntry {
                Id = "pdf-open-action",
                Category = "pdf.catalog.openAction",
                Name = document.Catalog.OpenAction.ActionType,
                Value = document.Catalog.OpenAction.PageNumber?.ToString(CultureInfo.InvariantCulture),
                ValueType = "object",
                Location = BuildMetadataLocation(source, document.Catalog.OpenAction.PageNumber, "open-action", "pdf-open-action"),
                Attributes = BuildDestinationAttributes(
                    document.Catalog.OpenAction.PageNumber,
                    document.Catalog.OpenAction.DestinationTop,
                    document.Catalog.OpenAction.DestinationMode,
                    document.Catalog.OpenAction.DestinationLeft,
                    document.Catalog.OpenAction.DestinationBottom,
                    document.Catalog.OpenAction.DestinationRight)
            });
        }

        if (document.Catalog.ViewerPreferences != null) {
            foreach (KeyValuePair<string, string> preference in document.Catalog.ViewerPreferences.Values.OrderBy(item => item.Key, StringComparer.Ordinal)) {
                entries.Add(new OfficeDocumentMetadataEntry {
                    Id = "pdf-viewer-preference-" + entries.Count.ToString("D4", CultureInfo.InvariantCulture),
                    Category = "pdf.viewerPreference",
                    Name = preference.Key,
                    Value = preference.Value,
                    ValueType = "string"
                });
            }
        }

        AddOutlineMetadata(entries, source, document.Catalog.Bookmarks, selectedPageNumbers);

        for (int i = 0; i < document.Catalog.NamedDestinations.Count; i++) {
            PdfNamedDestination destination = document.Catalog.NamedDestinations[i];
            if (!IsSelectedPage(destination.PageNumber, selectedPageNumbers)) {
                continue;
            }

            entries.Add(new OfficeDocumentMetadataEntry {
                Id = "pdf-named-destination-" + i.ToString("D4", CultureInfo.InvariantCulture),
                Category = "pdf.destination",
                Name = destination.Name,
                Value = destination.PageNumber?.ToString(CultureInfo.InvariantCulture),
                ValueType = "object",
                Location = BuildMetadataLocation(source, destination.PageNumber, "named-destination", "pdf-named-destination-" + i.ToString("D4", CultureInfo.InvariantCulture)),
                Attributes = BuildDestinationAttributes(
                    destination.PageNumber,
                    destination.DestinationTop,
                    destination.DestinationMode,
                    destination.DestinationLeft,
                    destination.DestinationBottom,
                    destination.DestinationRight)
            });
        }

        for (int i = 0; i < document.Catalog.CatalogActions.Count; i++) {
            PdfCatalogAction action = document.Catalog.CatalogActions[i];
            var attributes = new Dictionary<string, string>(StringComparer.Ordinal) {
                ["actionType"] = action.ActionType,
                ["source"] = action.Source
            };
            if (!string.IsNullOrWhiteSpace(action.TriggerName)) {
                attributes["triggerName"] = action.TriggerName!;
            }

            entries.Add(new OfficeDocumentMetadataEntry {
                Id = "pdf-catalog-action-" + i.ToString("D4", CultureInfo.InvariantCulture),
                Category = "pdf.catalog.action",
                Name = action.Name,
                Value = action.ActionType,
                ValueType = "object",
                Attributes = attributes
            });
        }

        return entries.Count == 0 ? Array.Empty<OfficeDocumentMetadataEntry>() : entries.AsReadOnly();
    }

    private static void AddOutlineMetadata(List<OfficeDocumentMetadataEntry> entries, SourceMetadata source, IReadOnlyList<PdfBookmarkItem> outlines, HashSet<int>? selectedPageNumbers) {
        for (int i = 0; i < outlines.Count; i++) {
            PdfBookmarkItem outline = outlines[i];
            if (IsSelectedPage(outline.PageNumber, selectedPageNumbers)) {
                string id = "pdf-outline-" + entries.Count.ToString("D4", CultureInfo.InvariantCulture);
                var attributes = BuildDestinationAttributes(
                    outline.PageNumber,
                    outline.DestinationTop,
                    outline.DestinationMode,
                    outline.DestinationLeft,
                    outline.DestinationBottom,
                    outline.DestinationRight);
                attributes["level"] = outline.Level.ToString(CultureInfo.InvariantCulture);
                attributes["isExpanded"] = ToMetadataText(outline.IsExpanded)!;
                attributes["childCount"] = CountOutlines(outline.Children, selectedPageNumbers).ToString(CultureInfo.InvariantCulture);

                entries.Add(new OfficeDocumentMetadataEntry {
                    Id = id,
                    Category = "pdf.outline",
                    Name = outline.Title,
                    Value = outline.Title,
                    ValueType = "object",
                    Location = BuildMetadataLocation(source, outline.PageNumber, "outline", id),
                    Attributes = attributes
                });
            }

            AddOutlineMetadata(entries, source, outline.Children, selectedPageNumbers);
        }
    }

    private static Dictionary<string, string> BuildDestinationAttributes(
        int? pageNumber,
        double? destinationTop,
        PdfOpenActionDestinationMode? destinationMode,
        double? destinationLeft,
        double? destinationBottom,
        double? destinationRight) {
        var attributes = new Dictionary<string, string>(StringComparer.Ordinal);
        AddAttribute(attributes, "pageNumber", pageNumber);
        AddAttribute(attributes, "destinationTop", destinationTop);
        AddAttribute(attributes, "destinationMode", destinationMode?.ToString());
        AddAttribute(attributes, "destinationLeft", destinationLeft);
        AddAttribute(attributes, "destinationBottom", destinationBottom);
        AddAttribute(attributes, "destinationRight", destinationRight);
        return attributes;
    }

    private static void AddAttribute(Dictionary<string, string> attributes, string name, int? value) {
        if (value.HasValue) {
            attributes[name] = value.Value.ToString(CultureInfo.InvariantCulture);
        }
    }

    private static void AddAttribute(Dictionary<string, string> attributes, string name, double? value) {
        double? normalized = NormalizeFiniteCoordinate(value);
        if (normalized.HasValue) {
            attributes[name] = OfficeIMO.OfficeRoundTripNumberText.Format(normalized.Value, CultureInfo.InvariantCulture);
        }
    }

    private static double? NormalizeFiniteCoordinate(double? value) =>
        value.HasValue && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value)
            ? value
            : null;

    private static void AddAttribute(Dictionary<string, string> attributes, string name, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) {
            attributes[name] = value!;
        }
    }

    private static HashSet<int>? BuildSelectedPageNumberSet(IReadOnlyList<PdfLogicalPage>? selectedPages) {
        if (selectedPages == null) {
            return null;
        }

        var pages = new HashSet<int>();
        for (int i = 0; i < selectedPages.Count; i++) {
            pages.Add(selectedPages[i].PageNumber);
        }

        return pages;
    }

    private static bool IsSelectedPage(int? pageNumber, HashSet<int>? selectedPageNumbers) {
        return selectedPageNumbers == null || !pageNumber.HasValue || selectedPageNumbers.Contains(pageNumber.Value);
    }

    private static int CountNamedDestinations(IReadOnlyList<PdfNamedDestination> destinations, HashSet<int>? selectedPageNumbers) {
        if (selectedPageNumbers == null) {
            return destinations.Count;
        }

        int count = 0;
        for (int i = 0; i < destinations.Count; i++) {
            if (IsSelectedPage(destinations[i].PageNumber, selectedPageNumbers)) {
                count++;
            }
        }

        return count;
    }

    private static int CountFormFields(IReadOnlyList<PdfFormField> fields, HashSet<int>? selectedPageNumbers) {
        if (selectedPageNumbers == null) {
            return fields.Count;
        }

        int count = 0;
        for (int i = 0; i < fields.Count; i++) {
            PdfFormField field = fields[i];
            for (int widgetIndex = 0; widgetIndex < field.Widgets.Count; widgetIndex++) {
                int? pageNumber = field.Widgets[widgetIndex].PageNumber;
                if (pageNumber.HasValue && selectedPageNumbers.Contains(pageNumber.Value)) {
                    count++;
                    break;
                }
            }
        }

        return count;
    }

    private static int CountOutlines(IReadOnlyList<PdfBookmarkItem> outlines, HashSet<int>? selectedPageNumbers = null) {
        int count = 0;
        for (int i = 0; i < outlines.Count; i++) {
            if (IsSelectedPage(outlines[i].PageNumber, selectedPageNumbers)) {
                count++;
            }

            count += CountOutlines(outlines[i].Children, selectedPageNumbers);
        }

        return count;
    }

    private static string? ToMetadataText(bool? value) {
        return value.HasValue ? ToMetadataText(value.Value) : null;
    }

    private static string ToMetadataText(bool value) {
        return value ? "true" : "false";
    }

    private static string? ToMetadataText(int? value) {
        return value.HasValue ? value.Value.ToString(CultureInfo.InvariantCulture) : null;
    }

    private static ReaderLocation? BuildMetadataLocation(SourceMetadata source, int? pageNumber, string sourceBlockKind, string blockAnchor) {
        return pageNumber.HasValue ? BuildLocation(source, pageNumber.Value, 0, sourceBlockKind, blockAnchor) : null;
    }

    // A contents entry's title is its list text; its printed page number stays with it.
    private static string FormatListItemText(PdfLogicalListItem item) =>
        item.IsContentsEntry && !string.IsNullOrEmpty(item.TargetPageLabel) ? item.Text + " \u2014 " + item.TargetPageLabel : item.Text;

    private static PdfLogicalListItem? FindListItem(IReadOnlyList<PdfLogicalListItem> projectedLists, PdfLogicalTextBlock textBlock) {
        for (int i = 0; i < projectedLists.Count; i++) {
            if (projectedLists[i].Lines.Any(line => ReferenceEquals(line, textBlock))) {
                return projectedLists[i];
            }
        }

        return null;
    }

    internal static string ToDocumentBlockKind(PdfLogicalElementKind kind) {
        switch (kind) {
            case PdfLogicalElementKind.TextBlock:
                return "text-block";
            case PdfLogicalElementKind.Heading:
                return "heading";
            case PdfLogicalElementKind.ListItem:
                return "list-item";
            case PdfLogicalElementKind.LeaderRow:
                return "leader-row";
            case PdfLogicalElementKind.Table:
                return "table";
            case PdfLogicalElementKind.Image:
                return "image";
            case PdfLogicalElementKind.LinkAnnotation:
                return "link";
            case PdfLogicalElementKind.FormWidget:
                return "form-widget";
            case PdfLogicalElementKind.Header:
                return "header";
            case PdfLogicalElementKind.Footer:
                return "footer";
            case PdfLogicalElementKind.Caption:
                return "caption";
            case PdfLogicalElementKind.Footnote:
                return "footnote";
            default:
                throw new ArgumentOutOfRangeException(nameof(kind), kind, "Unknown PDF logical element kind.");
        }
    }

    private static string GetLinkKind(PdfLogicalLinkAnnotation link) {
        if (link.IsUriLink) return "uri";
        if (link.IsNamedDestinationLink || link.DestinationPageNumber.HasValue) return "destination";
        if (link.IsNamedActionLink) return "named-action";
        if (link.IsRemoteGoToLink) return "remote";
        return "link";
    }

    private static ReaderLocation BuildLocation(SourceMetadata source, int pageNumber, int selectionIndex, string sourceBlockKind, string blockAnchor) {
        return new ReaderLocation {
            Path = source.Path,
            PageNumber = pageNumber,
            SourceBlockIndex = selectionIndex,
            SourceBlockKind = sourceBlockKind,
            BlockAnchor = blockAnchor
        };
    }
}
