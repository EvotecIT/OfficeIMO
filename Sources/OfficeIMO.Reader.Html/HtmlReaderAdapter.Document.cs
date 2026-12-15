using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Reader;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    /// <summary>Reads an HTML file into the shared rich document envelope.</summary>
    public static OfficeDocumentReadResult ReadDocument(string htmlPath, ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(htmlPath);
        if (htmlPath.Length == 0) throw new ArgumentException("HTML path cannot be empty.", nameof(htmlPath));
        if (!File.Exists(htmlPath)) throw new FileNotFoundException($"HTML file '{htmlPath}' doesn't exist.", htmlPath);
        ReaderOptions effective = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(htmlPath, effective.MaxInputBytes);
        SourceMetadata source = BuildSourceMetadataFromPath(htmlPath, effective.ComputeHashes);
        using var stream = new FileStream(htmlPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        ReaderHtmlOptions effectiveHtmlOptions = ReaderHtmlOptionsCloner.CloneOrDefault(htmlOptions);
        string html = ReadAllText(stream, effectiveHtmlOptions.InputEncoding, cancellationToken);
        return BuildHtmlDocumentResult(html, source, effective, htmlOptions, cancellationToken);
    }

    /// <summary>Reads an HTML stream into the shared rich document envelope.</summary>
    public static OfficeDocumentReadResult ReadDocument(Stream htmlStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(htmlStream);
        if (!htmlStream.CanRead) throw new ArgumentException("HTML stream must be readable.", nameof(htmlStream));
        ReaderOptions effective = readerOptions ?? new ReaderOptions();
        string logicalSourceName = string.IsNullOrWhiteSpace(sourceName) ? "document.html" : sourceName!.Trim();
        var source = new SourceMetadata { Path = logicalSourceName, SourceId = BuildSourceId(logicalSourceName) };
        Stream parseStream = ReaderInputLimits.EnsureSeekableReadStream(htmlStream, effective.MaxInputBytes, out bool ownsParseStream, cancellationToken);
        try {
            UpdateSourceMetadataFromSeekableStream(source, parseStream, effective.ComputeHashes);
            ReaderHtmlOptions effectiveHtmlOptions = ReaderHtmlOptionsCloner.CloneOrDefault(htmlOptions);
            string html = ReadAllText(parseStream, effectiveHtmlOptions.InputEncoding, cancellationToken);
            return BuildHtmlDocumentResult(html, source, effective, htmlOptions, cancellationToken);
        } finally {
            if (ownsParseStream) parseStream.Dispose();
        }
    }

    /// <summary>Reads an HTML string into the shared rich document envelope.</summary>
    public static OfficeDocumentReadResult ReadContentDocument(string html, string sourceName = "document.html", ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(html);
        ArgumentNullException.ThrowIfNull(sourceName);
        ReaderOptions effective = readerOptions ?? new ReaderOptions();
        string logicalSourceName = string.IsNullOrWhiteSpace(sourceName) ? "document.html" : sourceName.Trim();
        SourceMetadata source = BuildSourceMetadataFromHtmlString(logicalSourceName, html, effective.ComputeHashes);
        return BuildHtmlDocumentResult(html, source, effective, htmlOptions, cancellationToken);
    }

    internal static OfficeDocumentReadResult ReadContentDocument(string html, SourceMetadata source, ReaderOptions readerOptions, ReaderHtmlOptions? htmlOptions, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(html);
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(readerOptions);
        return BuildHtmlDocumentResult(html, source, readerOptions, htmlOptions, cancellationToken);
    }

    // Archive adapters need the parser's source count to enforce a budget across topic projections.
    internal static OfficeDocumentReadResult ReadContentDocument(string html, string sourceName, ReaderOptions readerOptions,
        ReaderHtmlOptions htmlOptions, CancellationToken cancellationToken, out int sourceNodeCount) {
        SourceMetadata source = BuildSourceMetadataFromHtmlString(sourceName, html, readerOptions.ComputeHashes);
        return BuildHtmlDocumentResult(html, source, readerOptions, htmlOptions, cancellationToken, true, out sourceNodeCount);
    }

    /// <summary>Reads an HTML file into the shared rich document JSON envelope.</summary>
    public static string ReadDocumentJson(string htmlPath, ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, bool indented = false, CancellationToken cancellationToken = default) {
        return OfficeDocumentReadResultJson.Serialize(ReadDocument(htmlPath, readerOptions, htmlOptions, cancellationToken), indented);
    }

    /// <summary>Reads an HTML stream into the shared rich document JSON envelope.</summary>
    public static string ReadDocumentJson(Stream htmlStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, bool indented = false, CancellationToken cancellationToken = default) {
        return OfficeDocumentReadResultJson.Serialize(ReadDocument(htmlStream, sourceName, readerOptions, htmlOptions, cancellationToken), indented);
    }

    /// <summary>Reads an HTML string into the shared rich document JSON envelope.</summary>
    public static string ReadContentDocumentJson(string html, string sourceName = "document.html", ReaderOptions? readerOptions = null, ReaderHtmlOptions? htmlOptions = null, bool indented = false, CancellationToken cancellationToken = default) {
        return OfficeDocumentReadResultJson.Serialize(ReadContentDocument(html, sourceName, readerOptions, htmlOptions, cancellationToken), indented);
    }

    private static OfficeDocumentReadResult BuildHtmlDocumentResult(string html, SourceMetadata source,
        ReaderOptions readerOptions, ReaderHtmlOptions? htmlOptions, CancellationToken cancellationToken) =>
        BuildHtmlDocumentResult(html, source, readerOptions, htmlOptions, cancellationToken, false, out _);

    private static OfficeDocumentReadResult BuildHtmlDocumentResult(string html, SourceMetadata source,
        ReaderOptions readerOptions, ReaderHtmlOptions? htmlOptions, CancellationToken cancellationToken, bool countSourceNodes, out int sourceNodeCount) {
        ReaderHtmlOptions effectiveHtmlOptions = ReaderHtmlOptionsCloner.CloneOrDefault(htmlOptions);
        HtmlMarkdownExportOptions projectionOptions = effectiveHtmlOptions.HtmlToMarkdownOptions ?? HtmlMarkdownExportOptions.CreateOfficeIMOProfile();
        bool hasProjectionFilters = projectionOptions.ExcludeSelectors.Count > 0 || projectionOptions.ElementFilters.Count > 0;
        string projectedHtml = html;
        HtmlConversionDocument conversionDocument = ParseConversionDocument(
            html,
            effectiveHtmlOptions,
            projectionOptions.BaseUri,
            cancellationToken);
        sourceNodeCount = countSourceNodes ? conversionDocument.CountSourceNodes(cancellationToken) : 0;
        var filtered = HtmlToMarkdownConverter.PrepareDocument(
            conversionDocument.CreateNativeDocumentForConversion(HtmlCssMediaContext.Screen, cancellationToken),
            projectionOptions, cancellationToken);
        HtmlLogicalDocument logical = HtmlLogicalDocumentBuilder.FromDocument(filtered, useBodyContentsOnly: false, cancellationToken);
        if (hasProjectionFilters) {
            projectedHtml = filtered.DocumentElement?.OuterHtml ?? html;
        }
        string markdown = hasProjectionFilters
            ? HtmlMarkdownConverterExtensions.ToMarkdownPreparedDocument(conversionDocument, filtered, projectionOptions, cancellationToken)
            : conversionDocument.ToMarkdown(projectionOptions, cancellationToken).ToMarkdown(projectionOptions.Output);
        // Raw-source Markdown resolves its authored base against the source fallback.
        // Rich references instead use the base already normalized in the projected DOM.
        projectionOptions.BaseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(filtered, projectionOptions.BaseUri);
        ReaderChunk[] chunks = ChunkMarkdown(markdown, source, readerOptions, effectiveHtmlOptions, cancellationToken).ToArray();
        HtmlProjection projection = ProjectHtml(logical, source.Path, readerOptions.MaxTableRows, projectionOptions, cancellationToken);
        var documentSource = new OfficeDocumentSource {
            Path = source.Path,
            SourceId = source.SourceId,
            SourceHash = source.SourceHash,
            LastWriteUtc = source.LastWriteUtc,
            LengthBytes = source.LengthBytes,
            Title = FindHtmlMetadata(logical.Root, "title", null),
            Author = FindHtmlMetadata(logical.Root, "meta", "author"),
            Subject = FindHtmlMetadata(logical.Root, "meta", "description"),
            Keywords = FindHtmlMetadata(logical.Root, "meta", "keywords")
        };
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.Html,
            documentSource,
            new[] { "officeimo.reader.html.rich-v5", "officeimo.html.logical-document" }
                .Concat(logical.Capabilities.Select(static capability => "officeimo.html." + capability)),
            projection.Assets);
        result.Html = projectedHtml;
        result.Blocks = projection.Blocks;
        result.Tables = projection.Tables;
        result.Links = projection.Links;
        result.Forms = projection.Forms;
        result.Visuals = projection.Visuals;
        result.Metadata = BuildHtmlMetadata(logical, projection);
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    private static HtmlProjection ProjectHtml(
        HtmlLogicalDocument document,
        string? path,
        int maxTableRows,
        HtmlMarkdownExportOptions htmlOptions,
        CancellationToken cancellationToken) {
        var projection = new HtmlProjection();
        int blockIndex = 0;
        int tableIndex = 0;
        int linkIndex = 0;
        int assetIndex = 0;
        int formIndex = 0;
        TraverseHtml(document.Root, null, 0, false, null, path, maxTableRows, htmlOptions, projection, ref blockIndex, ref tableIndex, ref linkIndex, ref assetIndex, ref formIndex, cancellationToken);
        return projection;
    }

    private static void TraverseHtml(
        HtmlLogicalNode node,
        HtmlListProjectionContext? listContext,
        int listLevel,
        bool suppressBlockEmission,
        int? ownerBlockIndex,
        string? path,
        int maxTableRows,
        HtmlMarkdownExportOptions htmlOptions,
        HtmlProjection projection,
        ref int blockIndex,
        ref int tableIndex,
        ref int linkIndex,
        ref int assetIndex,
        ref int formIndex,
        CancellationToken cancellationToken,
        bool listItemParagraph = false) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlListProjectionContext? nextListContext = node.Kind == HtmlLogicalNodeKind.List
            ? HtmlListProjectionContext.Create(node, "html-list-" + (projection.ListCount++).ToString("D4", CultureInfo.InvariantCulture))
            : listContext;
        int nextListLevel = node.Kind == HtmlLogicalNodeKind.List ? listLevel + 1 : listLevel;
        ReaderTable? mappedTable = !suppressBlockEmission && node.Kind == HtmlLogicalNodeKind.Table
            ? MapHtmlTable(node, path, tableIndex++, maxTableRows)
            : null;
        // A paragraph directly inside a list item is already part of the item's text. Emitting it again would
        // repeat it and end the list before the item's nested lists.
        if (IsHtmlBlock(node.Kind)
            && !suppressBlockEmission
            && !listItemParagraph) {
            string kind = NormalizeHtmlBlockKind(node.Kind);
            string anchor = "html-" + kind + "-" + blockIndex.ToString("D4", CultureInfo.InvariantCulture);
            ownerBlockIndex = blockIndex;
            projection.Blocks.Add(new OfficeDocumentBlock {
                Id = anchor,
                Kind = kind,
                Text = mappedTable == null ? GetHtmlNodeAccessibleText(node) : BuildHtmlTableBlockText(mappedTable),
                Level = node.Kind == HtmlLogicalNodeKind.Heading ? ParseHtmlHeadingLevel(node) : node.Kind == HtmlLogicalNodeKind.ListItem ? nextListLevel : null,
                Marker = node.Kind == HtmlLogicalNodeKind.ListItem ? nextListContext?.GetMarker(node) ?? "-" : null,
                ListId = node.Kind == HtmlLogicalNodeKind.ListItem ? nextListContext?.Id : null,
                Location = BuildHtmlLocation(path, blockIndex, kind, anchor)
            });
            blockIndex++;
        }
        if (mappedTable != null) projection.Tables.Add(mappedTable);
        if (node.Kind == HtmlLogicalNodeKind.Link
            && !IsHtmlFootnoteBacklink(node)
            && node.Attributes.TryGetValue("href", out string? href)) {
            string resolvedHref = HtmlUrlPolicyEvaluator.ResolveUrl(href, htmlOptions.BaseUri, htmlOptions.UrlPolicy);
            if (!string.IsNullOrWhiteSpace(resolvedHref)) {
                string linkText = GetHtmlLinkText(node);
                projection.Links.Add(new OfficeDocumentLink {
                    Id = "html-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                    Kind = resolvedHref.StartsWith("#", StringComparison.Ordinal) ? "internal" : "uri",
                    Uri = resolvedHref.StartsWith("#", StringComparison.Ordinal) ? null : resolvedHref,
                    DestinationName = resolvedHref.StartsWith("#", StringComparison.Ordinal) ? resolvedHref.Substring(1) : null,
                    Text = linkText,
                    // The containing block's index ties the link to the text it appears in. A link named by aria-label
                    // or title has a text that is not in the block, so it is not tied to the block.
                    Location = BuildHtmlLocation(path,
                        string.Equals(linkText, GetHtmlNodeText(node), StringComparison.Ordinal) ? ownerBlockIndex : null, "hyperlink", "html-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture))
                });
                linkIndex++;
            }
        }
        if (node.Kind == HtmlLogicalNodeKind.Image) {
            OfficeDocumentAsset? asset = MapHtmlImage(node, path, assetIndex, htmlOptions);
            if (asset != null) {
                assetIndex++;
                projection.Assets.Add(asset);
                projection.Visuals.Add(MapHtmlVisual(node, asset.Location, asset.PayloadHash, asset.MediaType, htmlOptions, asset.SourceObjectId));
            } else if (!HasHtmlImageSourceCandidate(node)
                && !string.IsNullOrWhiteSpace(node.AccessibleName)) {
                string anchor = "html-image-visual-" + projection.Visuals.Count.ToString("D4", CultureInfo.InvariantCulture);
                projection.Visuals.Add(MapHtmlVisual(node, BuildHtmlLocation(path, null, "image", anchor), null, null, htmlOptions));
            }
        } else if (node.Kind == HtmlLogicalNodeKind.Media &&
            !string.Equals(node.Name, "source", StringComparison.OrdinalIgnoreCase)) {
            string anchor = "html-media-" + projection.Visuals.Count.ToString("D4", CultureInfo.InvariantCulture);
            projection.Visuals.Add(MapHtmlVisual(node, BuildHtmlLocation(path, null, "media", anchor), null, null, htmlOptions));
        }
        if (node.Kind == HtmlLogicalNodeKind.FormControl &&
            !string.Equals(node.Name, "option", StringComparison.OrdinalIgnoreCase)) {
            projection.Forms.Add(MapHtmlFormControl(node, path, formIndex++));
        }
        bool suppressChildBlocks = suppressBlockEmission
            || node.Kind == HtmlLogicalNodeKind.Quote
            || node.Kind == HtmlLogicalNodeKind.Footnote;
        foreach (HtmlLogicalNode child in node.Children) {
            TraverseHtml(child, nextListContext, nextListLevel, suppressChildBlocks, ownerBlockIndex, path, maxTableRows, htmlOptions, projection, ref blockIndex, ref tableIndex, ref linkIndex, ref assetIndex, ref formIndex, cancellationToken,
                node.Kind == HtmlLogicalNodeKind.ListItem && child.Kind == HtmlLogicalNodeKind.Paragraph);
        }
    }

    private static ReaderTable MapHtmlTable(HtmlLogicalNode table, string? path, int tableIndex, int maxRows) {
        List<HtmlLogicalNode> rows = GetHtmlTableRows(table).ToList();
        int columnCount = rows.Count == 0 ? 0 : rows.Max(row => row.Children.Count(child => child.Kind == HtmlLogicalNodeKind.TableCell));
        bool hasHeaderRow = rows.Count > 0 && rows[0].Children.Any(child =>
            child.Kind == HtmlLogicalNodeKind.TableCell && IsHtmlColumnHeaderCell(child));
        IReadOnlyList<string> columns = hasHeaderRow
            ? BuildHtmlTableRow(rows[0], columnCount, true)
            : Enumerable.Range(1, columnCount)
                .Select(index => "Column " + index.ToString(CultureInfo.InvariantCulture))
                .ToArray();
        int dataStart = hasHeaderRow ? 1 : 0;
        int totalRows = Math.Max(0, rows.Count - dataStart);
        int emittedRows = maxRows > 0 ? Math.Min(totalRows, maxRows) : totalRows;
        IReadOnlyList<IReadOnlyList<string>> values = rows.Skip(dataStart).Take(emittedRows).Select(row => BuildHtmlTableRow(row, columnCount, false)).ToArray();
        return new ReaderTable {
            Title = table.Children.FirstOrDefault(child => child.Kind == HtmlLogicalNodeKind.TableCaption)?.Text ?? "HTML table " + (tableIndex + 1).ToString(CultureInfo.InvariantCulture),
            Kind = "html-table",
            Location = BuildHtmlLocation(path, null, "table", "html-table-" + tableIndex.ToString("D4", CultureInfo.InvariantCulture), tableIndex),
            Columns = columns,
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, values),
            Rows = values,
            TotalRowCount = totalRows,
            Truncated = emittedRows < totalRows
        };
    }

    private static IReadOnlyList<string> BuildHtmlTableRow(HtmlLogicalNode row, int columnCount, bool fallbacks) {
        HtmlLogicalNode[] cells = row.Children.Where(child => child.Kind == HtmlLogicalNodeKind.TableCell).ToArray();
        return Enumerable.Range(0, columnCount).Select(index => {
            string value = index < cells.Length ? GetHtmlNodeText(cells[index]) : string.Empty;
            return string.IsNullOrWhiteSpace(value) && fallbacks ? "Column " + (index + 1).ToString(CultureInfo.InvariantCulture) : value;
        }).ToArray();
    }

    private static bool IsHtmlColumnHeaderCell(HtmlLogicalNode cell) =>
        string.Equals(cell.Name, "th", StringComparison.OrdinalIgnoreCase)
        || (cell.Attributes.TryGetValue("role", out string? role) && ContainsHtmlToken(role, "columnheader"));

    private static OfficeDocumentAsset? MapHtmlImage(HtmlLogicalNode node, string? path, int index, HtmlMarkdownExportOptions htmlOptions) {
        node.Attributes.TryGetValue("alt", out string? altText);
        if (!string.IsNullOrWhiteSpace(node.AccessibleName)) altText = node.AccessibleName;
        node.Attributes.TryGetValue("title", out string? title);
        string resolvedSource = ResolveHtmlImageSource(node, htmlOptions);
        if (string.IsNullOrWhiteSpace(resolvedSource)) return null;
        byte[]? payload = null;
        string? mediaType = null;
        string? extension = null;
        if (HtmlImageDataUri.TryParse(resolvedSource, out HtmlImageDataUri dataUri)) {
            if (dataUri.IsBase64 && htmlOptions.ImageExportMode is OfficeImageExportMode.Files or OfficeImageExportMode.None) return null;
            if (!dataUri.TryDecodeBytes(out byte[] bytes)) return null;
            payload = bytes;
            mediaType = dataUri.MediaType;
            extension = dataUri.FileExtension;
        }
        string id = "html-image-" + index.ToString("D4", CultureInfo.InvariantCulture);
        return new OfficeDocumentAsset {
            Id = id,
            Kind = "image",
            MediaType = mediaType,
            Extension = extension,
            FileName = extension == null ? null : OfficeDocumentAssetNaming.BuildFileName(id, extension),
            AltText = altText,
            Title = title,
            LengthBytes = payload?.LongLength,
            PayloadHash = payload == null ? null : ComputeHtmlHash(payload),
            PayloadBytes = payload,
            SourceObjectId = payload == null ? resolvedSource : "data-uri",
            Location = BuildHtmlLocation(path, null, "image", id)
        };
    }

    private static OfficeDocumentFormField MapHtmlFormControl(HtmlLogicalNode node, string? path, int index) {
        node.Attributes.TryGetValue("name", out string? name);
        bool hasValue = node.Attributes.TryGetValue("value", out string? value);
        string kind = node.Attributes.TryGetValue("type", out string? type) && !string.IsNullOrWhiteSpace(type)
            ? type
            : node.Name;
        if (!hasValue && string.Equals(node.Name, "textarea", StringComparison.OrdinalIgnoreCase)) {
            value = GetHtmlNodeText(node);
        } else if (!hasValue && string.Equals(node.Name, "select", StringComparison.OrdinalIgnoreCase)) {
            HtmlLogicalOption[] options = EnumerateHtmlOptions(node).ToArray();
            HtmlLogicalOption[] selected = options.Where(option => option.Node.Attributes.ContainsKey("selected")).ToArray();
            bool multiple = node.Attributes.ContainsKey("multiple");
            if (!multiple) {
                HtmlLogicalOption? effective = selected.LastOrDefault() ?? options.FirstOrDefault(option => !option.IsDisabled);
                selected = effective == null ? Array.Empty<HtmlLogicalOption>() : new[] { effective };
            }
            value = string.Join("\n", selected.Select(option =>
                option.Node.Attributes.TryGetValue("value", out string? optionValue)
                    ? optionValue
                    : HtmlFormControlSemantics.NormalizeOptionText(GetHtmlNodeText(option.Node))));
        }
        if (string.Equals(kind, "checkbox", StringComparison.OrdinalIgnoreCase)
            || string.Equals(kind, "radio", StringComparison.OrdinalIgnoreCase)) {
            value = node.Attributes.ContainsKey("checked")
                ? hasValue ? value : "on"
                : null;
        }
        string id = "html-form-" + index.ToString("D4", CultureInfo.InvariantCulture);
        return new OfficeDocumentFormField {
            Id = id,
            Name = name,
            Kind = kind,
            Value = value,
            IsReadOnly = node.Attributes.ContainsKey("readonly") || node.Attributes.ContainsKey("disabled"),
            IsRequired = node.Attributes.ContainsKey("required"),
            Location = BuildHtmlLocation(path, null, "form-control", id)
        };
    }

    private static IEnumerable<HtmlLogicalOption> EnumerateHtmlOptions(
        HtmlLogicalNode node,
        bool disabledByOptGroup = false) {
        foreach (HtmlLogicalNode child in node.Children) {
            bool childDisabledByOptGroup = disabledByOptGroup
                || string.Equals(child.Name, "optgroup", StringComparison.OrdinalIgnoreCase)
                    && child.Attributes.ContainsKey("disabled");
            if (child.Kind == HtmlLogicalNodeKind.FormControl &&
                string.Equals(child.Name, "option", StringComparison.OrdinalIgnoreCase)) {
                yield return new HtmlLogicalOption(
                    child,
                    child.Attributes.ContainsKey("disabled") || childDisabledByOptGroup);
            }
            foreach (HtmlLogicalOption descendant in EnumerateHtmlOptions(child, childDisabledByOptGroup)) {
                yield return descendant;
            }
        }
    }

    private sealed class HtmlLogicalOption {
        internal HtmlLogicalOption(HtmlLogicalNode node, bool isDisabled) {
            Node = node;
            IsDisabled = isDisabled;
        }

        internal HtmlLogicalNode Node { get; }
        internal bool IsDisabled { get; }
    }

    private static string BuildHtmlTableBlockText(ReaderTable table) {
        IEnumerable<IReadOnlyList<string>> rows = table.Columns.Count == 0
            ? table.Rows
            : new[] { table.Columns }.Concat(table.Rows);
        return string.Join(Environment.NewLine, rows.Select(static row => string.Join(" | ", row)));
    }

    private static string ResolveHtmlImageSource(HtmlLogicalNode node, HtmlMarkdownExportOptions options) {
        HtmlUrlPolicy policy = options.ResourceUrlPolicy ?? options.UrlPolicy;
        foreach (string attribute in new[] { "data-src", "data-original", "data-original-src", "data-lazy-src" }) {
            if (!node.Attributes.TryGetValue(attribute, out string? value)) continue;
            string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(value, options.BaseUri, policy);
            if (!string.IsNullOrWhiteSpace(resolved)) return resolved;
        }
        foreach (string attribute in new[] { "srcset", "data-srcset", "data-original-srcset", "data-lazy-srcset" }) {
            if (!node.Attributes.TryGetValue(attribute, out string? value)) continue;
            string resolved = HtmlImageSourceResolver.ResolveUrlFromSrcSet(value, options.BaseUri, policy);
            if (!string.IsNullOrWhiteSpace(resolved)) return resolved;
        }
        return node.Attributes.TryGetValue("src", out string? source)
            ? HtmlUrlPolicyEvaluator.ResolveUrl(source, options.BaseUri, policy)
            : string.Empty;
    }

    private static bool HasHtmlImageSourceCandidate(HtmlLogicalNode node) {
        foreach (string attribute in new[] {
            "src", "data-src", "data-original", "data-original-src", "data-lazy-src",
            "srcset", "data-srcset", "data-original-srcset", "data-lazy-srcset"
        }) {
            if (node.Attributes.TryGetValue(attribute, out string? value)
                && !string.IsNullOrWhiteSpace(value)) {
                return true;
            }
        }
        return false;
    }

    private static ReaderVisual MapHtmlVisual(
        HtmlLogicalNode node,
        ReaderLocation location,
        string? payloadHash,
        string? mediaType,
        HtmlMarkdownExportOptions options,
        string? sourceOverride = null) {
        string source = node.Attributes.TryGetValue("src", out string? candidate)
            ? HtmlUrlPolicyEvaluator.ResolveUrl(candidate, options.BaseUri, options.ResourceUrlPolicy ?? options.UrlPolicy)
            : string.Empty;
        HtmlLogicalNode? mediaSource = null;
        if (string.IsNullOrWhiteSpace(source) && node.Kind == HtmlLogicalNodeKind.Media) {
            mediaSource = FindHtmlMediaSource(node, options);
            if (mediaSource != null) source = HtmlUrlPolicyEvaluator.ResolveUrl(mediaSource.Attributes["src"], options.BaseUri, options.ResourceUrlPolicy ?? options.UrlPolicy);
        }
        if (!string.IsNullOrWhiteSpace(sourceOverride)) source = sourceOverride!;
        node.Attributes.TryGetValue("alt", out string? altText);
        if (!string.IsNullOrWhiteSpace(node.AccessibleName)) altText = node.AccessibleName;
        node.Attributes.TryGetValue("title", out string? title);
        if (mediaType == null && node.Attributes.TryGetValue("type", out string? declaredType)) mediaType = declaredType;
        if (mediaType == null && mediaSource != null && mediaSource.Attributes.TryGetValue("type", out string? sourceType)) {
            mediaType = sourceType;
        }
        string content = altText ?? title ?? GetHtmlNodeText(node);
        if (string.IsNullOrWhiteSpace(content)) content = string.IsNullOrWhiteSpace(source) ? node.Name : source;
        return new ReaderVisual {
            Kind = node.Kind == HtmlLogicalNodeKind.Image ? "image" : "media",
            Language = node.Name,
            Content = content,
            PayloadHash = payloadHash,
            SourceName = string.IsNullOrWhiteSpace(source) ? null : source,
            MimeType = mediaType,
            PlacementCount = 1,
            Location = new ReaderLocation {
                Path = location.Path,
                SourceBlockIndex = location.SourceBlockIndex,
                SourceBlockKind = location.SourceBlockKind,
                BlockAnchor = location.BlockAnchor
            }
        };
    }

    private static HtmlLogicalNode? FindHtmlMediaSource(HtmlLogicalNode node, HtmlMarkdownExportOptions options) {
        foreach (HtmlLogicalNode child in node.Children) {
            if (child.Kind == HtmlLogicalNodeKind.Media
                && string.Equals(child.Name, "source", StringComparison.OrdinalIgnoreCase)
                && child.Attributes.TryGetValue("src", out string? source)
                && !string.IsNullOrWhiteSpace(HtmlUrlPolicyEvaluator.ResolveUrl(source, options.BaseUri, options.ResourceUrlPolicy ?? options.UrlPolicy))) {
                return child;
            }
            HtmlLogicalNode? descendant = FindHtmlMediaSource(child, options);
            if (descendant != null) return descendant;
        }
        return null;
    }

    private static IReadOnlyList<OfficeDocumentMetadataEntry> BuildHtmlMetadata(HtmlLogicalDocument logical, HtmlProjection projection) {
        return new[] {
            CountHtmlMetadata("html-block-count", "BlockCount", projection.Blocks.Count),
            CountHtmlMetadata("html-table-count", "TableCount", projection.Tables.Count),
            CountHtmlMetadata("html-link-count", "LinkCount", projection.Links.Count),
            CountHtmlMetadata("html-image-count", "ImageCount", projection.Assets.Count),
            CountHtmlMetadata("html-form-count", "FormFieldCount", projection.Forms.Count),
            CountHtmlMetadata("html-visual-count", "VisualCount", projection.Visuals.Count),
            CountHtmlMetadata("html-heading-count", "HeadingCount", logical.Count(HtmlLogicalNodeKind.Heading))
        };
    }

    private static OfficeDocumentMetadataEntry CountHtmlMetadata(string id, string name, int count) => new OfficeDocumentMetadataEntry {
        Id = id, Category = "html.summary", Name = name, Value = count.ToString(CultureInfo.InvariantCulture), ValueType = "count"
    };

    private static string? FindHtmlMetadata(HtmlLogicalNode node, string elementName, string? metaName) {
        if (node.Kind == HtmlLogicalNodeKind.Metadata && string.Equals(node.Name, elementName, StringComparison.OrdinalIgnoreCase)) {
            if (metaName == null) return node.Text;
            if (node.Attributes.TryGetValue("name", out string? name) && string.Equals(name, metaName, StringComparison.OrdinalIgnoreCase)
                && node.Attributes.TryGetValue("content", out string? content)) return content;
        }
        foreach (HtmlLogicalNode child in node.Children) {
            string? value = FindHtmlMetadata(child, elementName, metaName);
            if (!string.IsNullOrWhiteSpace(value)) return value;
        }
        return null;
    }

    private static IEnumerable<HtmlLogicalNode> Descendants(HtmlLogicalNode node, HtmlLogicalNodeKind kind) {
        foreach (HtmlLogicalNode child in node.Children) {
            if (child.Kind == kind) yield return child;
            foreach (HtmlLogicalNode descendant in Descendants(child, kind)) yield return descendant;
        }
    }

    private static IEnumerable<HtmlLogicalNode> GetHtmlTableRows(HtmlLogicalNode node) {
        foreach (HtmlLogicalNode child in node.Children) {
            if (child.Kind == HtmlLogicalNodeKind.Table) continue;
            if (child.Kind == HtmlLogicalNodeKind.TableRow) yield return child;
            foreach (HtmlLogicalNode row in GetHtmlTableRows(child)) yield return row;
        }
    }

    private static string GetHtmlNodeText(HtmlLogicalNode node) {
        if (node.Text.Length > 0) return node.Text;
        return string.Join(" ", Descendants(node, HtmlLogicalNodeKind.Text).Select(static child => child.Text).Where(static text => text.Length > 0));
    }

    private static string GetHtmlNodeAccessibleText(HtmlLogicalNode node) {
        string text = GetHtmlNodeText(node);
        return text.Length > 0 ? text : node.AccessibleName ?? string.Empty;
    }

    private static string GetHtmlLinkText(HtmlLogicalNode node) =>
        !string.IsNullOrWhiteSpace(node.AccessibleName)
            ? node.AccessibleName!
            : GetHtmlNodeText(node);

    private static bool IsHtmlFootnoteBacklink(HtmlLogicalNode node) {
        if (node.Attributes.ContainsKey("data-footnote-backref")) return true;
        return (node.Attributes.TryGetValue("role", out string? role) && ContainsHtmlToken(role, "doc-backlink"))
            || (node.Attributes.TryGetValue("epub:type", out string? epubType) && ContainsHtmlToken(epubType, "backlink"))
            || (node.Attributes.TryGetValue("class", out string? className) && ContainsHtmlToken(className, "footnote-backref"));
    }

    private static bool ContainsHtmlToken(string? value, string token) {
        if (string.IsNullOrWhiteSpace(value)) return false;
        return value!.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries)
            .Any(candidate => candidate.Equals(token, StringComparison.OrdinalIgnoreCase));
    }

    private static bool IsHtmlBlock(HtmlLogicalNodeKind kind) => kind == HtmlLogicalNodeKind.Heading || kind == HtmlLogicalNodeKind.Paragraph
        || kind == HtmlLogicalNodeKind.Code || kind == HtmlLogicalNodeKind.Quote || kind == HtmlLogicalNodeKind.Footnote
        || kind == HtmlLogicalNodeKind.ListItem || kind == HtmlLogicalNodeKind.Table || kind == HtmlLogicalNodeKind.Figure
        || kind == HtmlLogicalNodeKind.Image || kind == HtmlLogicalNodeKind.Media || kind == HtmlLogicalNodeKind.Form;

    private static string NormalizeHtmlBlockKind(HtmlLogicalNodeKind kind) => kind switch {
        HtmlLogicalNodeKind.ListItem => "list-item",
        _ => kind.ToString().ToLowerInvariant()
    };

    private static int? ParseHtmlHeadingLevel(HtmlLogicalNode node) {
        string name = node.Name;
        if (name.Length == 2 && name[0] == 'h' && name[1] >= '1' && name[1] <= '6') return name[1] - '0';
        if (!node.Attributes.TryGetValue("aria-level", out string? value) || !int.TryParse(value, out int level)) return 2;
        if (level < 1) return 1;
        return level > 6 ? 6 : level;
    }

    private static ReaderLocation BuildHtmlLocation(string? path, int? blockIndex, string kind, string anchor, int? tableIndex = null) => new ReaderLocation {
        Path = path, SourceBlockIndex = blockIndex, SourceBlockKind = kind, BlockAnchor = anchor, TableIndex = tableIndex
    };

    internal static string ComputeHtmlHash(byte[] bytes) {
        using var sha = SHA256.Create();
        return string.Concat(sha.ComputeHash(bytes).Select(static value => value.ToString("x2", CultureInfo.InvariantCulture)));
    }

    private sealed class HtmlProjection {
        internal List<OfficeDocumentBlock> Blocks { get; } = new List<OfficeDocumentBlock>();
        internal List<ReaderTable> Tables { get; } = new List<ReaderTable>();
        internal List<OfficeDocumentLink> Links { get; } = new List<OfficeDocumentLink>();
        internal List<OfficeDocumentAsset> Assets { get; } = new List<OfficeDocumentAsset>();
        internal List<OfficeDocumentFormField> Forms { get; } = new List<OfficeDocumentFormField>();
        internal List<ReaderVisual> Visuals { get; } = new List<ReaderVisual>();
        internal int ListCount { get; set; }
    }

    private sealed class HtmlListProjectionContext {
        private readonly Dictionary<HtmlLogicalNode, string> _markers;

        private HtmlListProjectionContext(Dictionary<HtmlLogicalNode, string> markers, string id) {
            _markers = markers;
            Id = id;
        }

        internal string Id { get; }

        internal static HtmlListProjectionContext Create(HtmlLogicalNode list, string id) {
            HtmlLogicalNode[] items = list.Children.Where(static child => child.Kind == HtmlLogicalNodeKind.ListItem).ToArray();
            var markers = new Dictionary<HtmlLogicalNode, string>();
            if (!string.Equals(list.Name, "ol", StringComparison.OrdinalIgnoreCase)) {
                foreach (HtmlLogicalNode item in items) markers[item] = "-";
                return new HtmlListProjectionContext(markers, id);
            }

            bool reversed = list.Attributes.ContainsKey("reversed");
            int value = reversed ? items.Length : 1;
            if (list.Attributes.TryGetValue("start", out string? startValue)
                && HtmlIntegerSemantics.TryParseInteger(startValue, out int parsedStart)) {
                value = parsedStart;
            }
            list.Attributes.TryGetValue("type", out string? markerType);
            int step = reversed ? -1 : 1;
            foreach (HtmlLogicalNode item in items) {
                if (item.Attributes.TryGetValue("value", out string? itemValue)
                    && HtmlIntegerSemantics.TryParseInteger(itemValue, out int parsedValue)) {
                    value = parsedValue;
                }
                markers[item] = FormatOrderedMarker(value, markerType) + ".";
                value = HtmlIntegerSemantics.AdvanceSaturating(value, step);
            }
            return new HtmlListProjectionContext(markers, id);
        }

        internal string? GetMarker(HtmlLogicalNode item) =>
            _markers.TryGetValue(item, out string? marker) ? marker : null;

        private static string FormatOrderedMarker(int value, string? markerType) {
            switch (markerType?.Trim()) {
                case "a": return FormatAlpha(value, uppercase: false);
                case "A": return FormatAlpha(value, uppercase: true);
                case "i": return FormatRoman(value, uppercase: false);
                case "I": return FormatRoman(value, uppercase: true);
                default: return value.ToString(CultureInfo.InvariantCulture);
            }
        }

        private static string FormatAlpha(int value, bool uppercase) {
            if (value <= 0) return value.ToString(CultureInfo.InvariantCulture);
            var builder = new StringBuilder();
            int remaining = value;
            while (remaining > 0) {
                remaining--;
                char character = (char)((uppercase ? 'A' : 'a') + remaining % 26);
                builder.Insert(0, character);
                remaining /= 26;
            }
            return builder.ToString();
        }

        private static string FormatRoman(int value, bool uppercase) {
            if (value <= 0 || value > 3999) return value.ToString(CultureInfo.InvariantCulture);
            int[] values = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
            string[] symbols = { "m", "cm", "d", "cd", "c", "xc", "l", "xl", "x", "ix", "v", "iv", "i" };
            var builder = new StringBuilder();
            int remaining = value;
            for (int index = 0; index < values.Length; index++) {
                while (remaining >= values[index]) {
                    builder.Append(symbols[index]);
                    remaining -= values[index];
                }
            }
            string marker = builder.ToString();
            return uppercase ? marker.ToUpperInvariant() : marker;
        }
    }
}
