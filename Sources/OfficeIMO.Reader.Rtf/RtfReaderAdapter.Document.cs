using OfficeIMO.Reader;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Diagnostics;

namespace OfficeIMO.Reader.Rtf;

internal static partial class RtfReaderAdapter {
    /// <summary>Reads an RTF file into the shared rich document envelope.</summary>
    public static OfficeDocumentReadResult ReadDocument(string rtfPath, ReaderOptions? readerOptions = null, ReaderRtfOptions? rtfOptions = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(rtfPath);
        if (rtfPath.Length == 0) throw new ArgumentException("RTF path cannot be empty.", nameof(rtfPath));
        if (!File.Exists(rtfPath)) throw new FileNotFoundException($"RTF file '{rtfPath}' doesn't exist.", rtfPath);
        ReaderOptions effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderRtfOptions effectiveRtfOptions = ReaderRtfOptionsCloner.CloneOrDefault(rtfOptions);
        ReaderInputLimits.EnforceFileSize(rtfPath, effectiveReaderOptions.MaxInputBytes);
        ReaderSource source = ReaderSource.FromPath(rtfPath, effectiveReaderOptions.ComputeHashes, cancellationToken);
        RtfDocument readResult = RtfDocument.Load(rtfPath, GetEffectiveReadOptions(effectiveReaderOptions, effectiveRtfOptions, encoding), cancellationToken);
        return BuildRtfDocumentResult(readResult, source, effectiveReaderOptions, effectiveRtfOptions, cancellationToken);
    }

    /// <summary>Reads an RTF stream into the shared rich document envelope.</summary>
    public static OfficeDocumentReadResult ReadDocument(Stream rtfStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderRtfOptions? rtfOptions = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(rtfStream);
        if (!rtfStream.CanRead) throw new ArgumentException("RTF stream must be readable.", nameof(rtfStream));
        ReaderOptions effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderRtfOptions effectiveRtfOptions = ReaderRtfOptionsCloner.CloneOrDefault(rtfOptions);
        ReaderSource source = ReaderSource.FromName(sourceName, "document.rtf", effectiveReaderOptions);
        Stream parseStream = ReaderInputLimits.EnsureSeekableReadStream(rtfStream, effectiveReaderOptions.MaxInputBytes, out bool ownsParseStream, cancellationToken);
        try {
            long start = parseStream.CanSeek ? parseStream.Position : 0L;
            source.Measure(parseStream, effectiveReaderOptions.ComputeHashes, cancellationToken, start);
            if (parseStream.CanSeek) parseStream.Position = start;
            RtfDocument readResult = RtfDocument.Load(parseStream, GetEffectiveReadOptions(effectiveReaderOptions, effectiveRtfOptions, encoding), cancellationToken);
            return BuildRtfDocumentResult(readResult, source, effectiveReaderOptions, effectiveRtfOptions, cancellationToken);
        } finally {
            if (ownsParseStream) parseStream.Dispose();
        }
    }

    /// <summary>Converts a loaded RTF semantic document into the shared rich document envelope.</summary>
    public static OfficeDocumentReadResult ReadDocument(RtfDocument document, string sourceName = "document.rtf", ReaderOptions? readerOptions = null, ReaderRtfOptions? rtfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(sourceName);
        ReaderOptions effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderRtfOptions effectiveRtfOptions = ReaderRtfOptionsCloner.CloneOrDefault(rtfOptions);
        ReaderSource source = ReaderSource.FromName(sourceName, "document.rtf", effectiveReaderOptions);
        return BuildRtfDocumentResult(document, source, effectiveReaderOptions, effectiveRtfOptions, cancellationToken);
    }

    internal static OfficeDocumentReadResult ProjectDocument(RtfDocument readResult, string sourceName,
        ReaderOptions readerOptions, ReaderRtfOptions rtfOptions, CancellationToken cancellationToken) {
        ReaderSource source = ReaderSource.FromName(sourceName, "document.rtf", readerOptions);
        return BuildRtfDocumentResult(readResult, source, readerOptions, rtfOptions, cancellationToken);
    }

    private static OfficeDocumentReadResult BuildRtfDocumentResult(RtfDocument readResult, ReaderSource source, ReaderOptions readerOptions, ReaderRtfOptions rtfOptions, CancellationToken cancellationToken) {
        return BuildRtfDocumentResult(readResult, readResult.Diagnostics, source, readerOptions, rtfOptions, cancellationToken);
    }

    private static OfficeDocumentReadResult BuildRtfDocumentResult(RtfDocument document, IReadOnlyList<RtfDiagnostic> sourceDiagnostics, ReaderSource source, ReaderOptions readerOptions, ReaderRtfOptions rtfOptions, CancellationToken cancellationToken) {
        if (readerOptions.Projection == ReaderProjection.TextAndMetadata)
            return BuildTextAndMetadataResult(document, sourceDiagnostics, source, readerOptions, rtfOptions, cancellationToken);
        IReadOnlyList<RtfDiagnostic> includedDiagnostics = rtfOptions.IncludeDiagnostics ? sourceDiagnostics : Array.Empty<RtfDiagnostic>();
        List<RtfReaderBlock>? combined = rtfOptions.ChunkByBlock ? null : new();
        ReaderChunk[] chunks = Read(document, source, readerOptions, rtfOptions, includedDiagnostics, cancellationToken, combined).ToArray();
        RtfRichProjection projection = ProjectRtfDocument(document, source.Path, readerOptions.MaxTableRows, rtfOptions, new RtfPicturePlaces(chunks, combined), cancellationToken);
        var documentSource = new OfficeDocumentSource {
            Path = source.Path,
            SourceId = source.SourceId,
            SourceHash = source.SourceHash,
            LastWriteUtc = source.LastWriteUtc,
            Length = source.Length,
            Title = document.Properties.Title,
            Author = document.Properties.Author,
            Subject = document.Properties.Subject,
            Keywords = document.Properties.Keywords
        };
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.Rtf,
            documentSource,
            rtfOptions.IncludePageLocations
                ? new[] {
                    "officeimo.reader.rtf.rich-v5",
                    "officeimo.rtf.semantic-model",
                    "officeimo.reader.rtf.pages.explicit"
                }
                : new[] { "officeimo.reader.rtf.rich-v5", "officeimo.rtf.semantic-model" },
            projection.Assets);
        result.Blocks = projection.Blocks;
        result.Tables = projection.Tables;
        result.Links = projection.Links;
        result.Forms = projection.Forms;
        result.Visuals = projection.Visuals;
        result.Metadata = BuildRtfMetadata(document, projection);
        result.Pages = rtfOptions.IncludePageLocations
            ? BuildRtfPages(document, projection, source.Path, cancellationToken)
            : Array.Empty<OfficeDocumentPage>();
        result.Diagnostics = result.Diagnostics
            .Concat(MapRtfDiagnostics(includedDiagnostics, source.Path))
            .Concat(MapReaderRtfConversionDiagnostics(rtfOptions.Report, source.Path))
            .Concat(rtfOptions.IncludePageLocations
                ? BuildRtfPageDiagnostics(document, result.Pages, source.Path)
                : Array.Empty<OfficeDocumentDiagnostic>())
            .ToArray();
        if (readerOptions.Inspection != null) {
            var inspection = new ReaderInspectionMetadataBuilder(readerOptions, "rtf", cancellationToken);
            if (inspection.Options.IncludeContentSafety)
                OfficeIMO.Reader.FormatInternals.NativeInspectionProjection.InspectContentSafety(inspection, safety =>
                    document.InspectContentSafety(safety, cancellationToken), source.Path);
            inspection.Coverage("rich-content", "native-profile", "Existing semantic blocks, forms, image and object assets; explicit page breaks retain their own provenance.", new ReaderLocation { Path = source.Path });
            return inspection.Complete(result);
        }
        return result;
    }

    private static RtfRichProjection ProjectRtfDocument(RtfDocument document, string sourcePath, int maxTableRows, ReaderRtfOptions options, RtfPicturePlaces places, CancellationToken cancellationToken) {
        var projection = new RtfRichProjection(places);
        int omittedChunks = 0;
        int blockIndex = 0;
        int tableIndex = 0;
        int linkIndex = 0;
        int assetIndex = 0;
        int formIndex = 0;
        var numbering = new RtfListNumbering(document);
        foreach (IRtfBlock sourceBlock in document.Blocks) {
            cancellationToken.ThrowIfCancellationRequested();
            string kind = ResolveRtfBlockKind(sourceBlock);
            places.ChunkBlock = blockIndex - omittedChunks;
            ReaderLocation location = BuildRtfRichLocation(sourcePath, blockIndex, kind, "rtf-" + kind + "-" + blockIndex.ToString("D4", CultureInfo.InvariantCulture));
            switch (sourceBlock) {
                case RtfParagraph paragraph:
                    projection.Blocks.Add(MapRtfParagraphBlock(paragraph, location, numbering.Next(paragraph)));
                    ProjectRtfParagraphContent(paragraph, location, projection, ref linkIndex, ref assetIndex, ref formIndex, 0, projection.Blocks[projection.Blocks.Count - 1].Text.Length);
                    break;
                case RtfTable table:
                    ReaderTable mapped = BuildReaderTable(table, tableIndex);
                    mapped.Kind = "rtf-table";
                    mapped.Location = BuildRtfRichLocation(sourcePath, blockIndex, "table", location.BlockAnchor!, tableIndex);
                    ApplyRtfTableLimit(mapped, maxTableRows);
                    projection.Blocks.Add(new OfficeDocumentBlock { Id = location.BlockAnchor!, Kind = "table", Text = BuildRtfTableText(mapped), Location = location });
                    projection.Tables.Add(mapped);
                    foreach (RtfTableRow row in table.Rows) foreach (RtfTableCell cell in row.Cells) foreach (RtfParagraph paragraph in cell.Paragraphs) {
                        // Cell paragraphs are part of the body story, so a list that runs through the table keeps counting.
                        numbering.Next(paragraph);
                        ProjectRtfParagraphContent(paragraph, location, projection, ref linkIndex, ref assetIndex, ref formIndex);
                    }
                    tableIndex++;
                    break;
                case RtfImage { IsDeleted: true }:
                    break;
                case RtfImage image when options.IncludeImagePlaceholders:
                    projection.Blocks.Add(new OfficeDocumentBlock { Id = location.BlockAnchor!, Kind = "image", Text = image.AltText ?? "RTF image", Location = location });
                    AddRtfImage(image, location, projection, ref assetIndex);
                    break;
                case RtfImage:
                    omittedChunks++;
                    break;
                case RtfObject rtfObject:
                    projection.Blocks.Add(new OfficeDocumentBlock { Id = location.BlockAnchor!, Kind = "object", Text = RtfCurrentText.Read(rtfObject), Location = location });
                    ProjectRtfParagraphContent(rtfObject.Result, location, projection, ref linkIndex, ref assetIndex, ref formIndex);
                    AddRtfObject(rtfObject, location, projection, ref assetIndex);
                    break;
                case RtfShape shape:
                    projection.Blocks.Add(new OfficeDocumentBlock { Id = location.BlockAnchor!, Kind = "shape", Text = RtfCurrentText.Read(shape), Location = location });
                    foreach (RtfParagraph paragraph in shape.TextBoxParagraphs) ProjectRtfParagraphContent(paragraph, location, projection, ref linkIndex, ref assetIndex, ref formIndex);
                    break;
            }
            blockIndex++;
        }
        if (options.IncludeHeadersAndFooters) foreach (RtfHeaderFooter headerFooter in document.HeaderFooters) {
            string id = "rtf-header-footer-" + blockIndex.ToString("D4", CultureInfo.InvariantCulture);
            ReaderLocation location = BuildRtfRichLocation(sourcePath, blockIndex, "header-footer", id);
            projection.Blocks.Add(new OfficeDocumentBlock {
                Id = id,
                Kind = "header-footer",
                Text = RtfCurrentText.Read(headerFooter),
                Location = location
            });
            places.ChunkBlock = FindStoryChunk();
            foreach (RtfParagraph paragraph in headerFooter.Paragraphs) {
                ProjectRtfParagraphContent(paragraph, location, projection, ref linkIndex, ref assetIndex, ref formIndex);
            }
            blockIndex++;
        }
        if (options.IncludeNotes) foreach (RtfNote note in document.Notes) {
            string id = "rtf-note-" + blockIndex.ToString("D4", CultureInfo.InvariantCulture);
            ReaderLocation location = BuildRtfRichLocation(sourcePath, blockIndex, "note", id);
            projection.Blocks.Add(new OfficeDocumentBlock {
                Id = id,
                Kind = "note",
                Text = RtfCurrentText.Read(note),
                Location = location
            });
            places.ChunkBlock = FindStoryChunk();
            foreach (RtfParagraph paragraph in note.Paragraphs) {
                ProjectRtfParagraphContent(paragraph, location, projection, ref linkIndex, ref assetIndex, ref formIndex);
            }
            blockIndex++;
        }
        return projection;

        // Headers, footers and notes without text have no chunk.
        int FindStoryChunk() {
            if (!string.IsNullOrWhiteSpace(projection.Blocks[projection.Blocks.Count - 1].Text)) return blockIndex - omittedChunks;
            omittedChunks++;
            return -1;
        }
    }

    private static OfficeDocumentBlock MapRtfParagraphBlock(RtfParagraph paragraph, ReaderLocation location, RtfListMarker? listMarker) {
        bool isList = paragraph.ListKind != RtfListKind.None;
        return new OfficeDocumentBlock {
            Id = location.BlockAnchor!, Kind = isList ? "list-item" : paragraph.OutlineLevel.HasValue ? "heading" : "paragraph",
            Text = RtfCurrentText.Read(paragraph), Level = paragraph.OutlineLevel ?? paragraph.ListLevel,
            // The plain text leaves list numbering out, so a numbered item carries the number its list resolves to.
            // An item whose list cannot be resolved gets no marker rather than a placeholder.
            Marker = paragraph.ListKind == RtfListKind.Bullet ? "-"
                : paragraph.ListKind != RtfListKind.None && !string.IsNullOrWhiteSpace(listMarker?.Text) ? listMarker!.Text : null,
            ListIndex = paragraph.ListKind != RtfListKind.None && paragraph.ListKind != RtfListKind.Bullet && listMarker != null
                && listMarker.Value is >= int.MinValue and <= int.MaxValue ? (int)listMarker.Value : null,
            // One list override is one list across its levels; each level of it is its own nested list.
            ListId = isList && paragraph.ListId is int listId
                ? "rtf-list-" + listId.ToString(CultureInfo.InvariantCulture) + "-level-" + (paragraph.ListLevel ?? 0).ToString(CultureInfo.InvariantCulture)
                : null,
            Location = location
        };
    }

    /// <summary>Projects links, forms and pictures of a paragraph. Its text starts at an offset in that of the block, or -1 when this is unknown.</summary>
    private static void ProjectRtfParagraphContent(RtfParagraph paragraph, ReaderLocation location, RtfRichProjection projection, ref int linkIndex, ref int assetIndex, ref int formIndex,
        int start = -1, int length = 0) {
        Dictionary<IRtfInline, int>? offsets = null;
        if (start >= 0 && ContainsPicture(paragraph)) RtfCurrentText.Read(paragraph, offsets = new());
        foreach (IRtfInline inline in paragraph.Inlines) {
            int offset = offsets == null ? -1 : start + offsets[inline];
            if (inline is RtfRun run && HasCurrentLink(run)) projection.Links.Add(BuildRtfLink(run.Hyperlink!.ToString(), null, run.Text, location, linkIndex++));
            else if (inline is RtfField field) {
                RtfHyperlinkField? hyperlink = field.HyperlinkField;
                if (hyperlink != null && !field.IsDeleted && (hyperlink.Target != null || !string.IsNullOrWhiteSpace(hyperlink.SubAddress))) projection.Links.Add(BuildRtfLink(hyperlink.Target?.ToString(), hyperlink.SubAddress, RtfCurrentText.Read(field), location, linkIndex++));
                if (HasCurrentForm(field)) projection.Forms.Add(BuildRtfForm(field, location, formIndex++));
                // The state of a check box is shown in place of the result, so the result has no place in the text.
                ProjectRtfParagraphContent(field.Result, location, projection, ref linkIndex, ref assetIndex, ref formIndex, field.FormFieldData?.IsChecked == null ? offset : -1, length);
            } else if (inline is RtfImage image) AddRtfImage(image, location, projection, ref assetIndex, offset, length);
            else if (inline is RtfObject rtfObject) AddRtfObject(rtfObject, location, projection, ref assetIndex, offset, length);
        }
    }

    /// <summary>Whether a run is a link that no tracked change deleted, as in the text.</summary>
    private static bool HasCurrentLink(RtfRun run) => run.Hyperlink != null && run.RevisionKind != RtfRevisionKind.Deleted;

    /// <summary>Whether a field is a form field that no tracked change deleted, as in the text.</summary>
    private static bool HasCurrentForm(RtfField field) => field.FormFieldData != null && !field.IsDeleted;

    private static void AddRtfObject(RtfObject value, ReaderLocation owner, RtfRichProjection projection, ref int assetIndex, int offset = -1, int length = 0) {
        if (value.ResultImage != null) AddRtfImage(value.ResultImage, owner, projection, ref assetIndex, offset, length);
        if (!value.IsDeleted && value.Data.Length > 0) projection.Assets.Add(BuildRtfObjectAsset(value, owner, assetIndex++));
    }

    private static void AddRtfImage(RtfImage image, ReaderLocation owner, RtfRichProjection projection, ref int assetIndex, int offset = -1, int length = 0) {
        if (image.IsDeleted) return;
        string id = "rtf-image-" + assetIndex.ToString("D4", CultureInfo.InvariantCulture);
        string? mediaType = GetImageMimeType(image.Format);
        string? extension = GetRtfImageExtension(image.Format);
        ReaderLocation location = BuildRtfRichLocation(owner.Path!, owner.SourceBlockIndex, "image", id);
        ReaderLocation place = BuildRtfRichLocation(owner.Path!, owner.SourceBlockIndex, "image", id);
        projection.Places?.Place(place, offset, length);
        projection.Assets.Add(new OfficeDocumentAsset {
            Id = id, Kind = "image", MediaType = mediaType, Extension = extension,
            FileName = OfficeDocumentAssetNaming.BuildFileName(id, extension), AltText = image.AltText,
            Width = image.SourceWidth, Height = image.SourceHeight, Crop = ReadCrop(image), Length = image.Data.LongLength,
            PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(image.Data), PayloadBytes = image.Data, Location = place
        });
        projection.Visuals.Add(new ReaderVisual {
            Kind = "image", Language = "rtf-image", Content = image.AltText ?? id, PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(image.Data),
            MimeType = mediaType, Width = image.SourceWidth, Height = image.SourceHeight,
            PlacedWidth = image.DesiredWidthTwips, PlacedHeight = image.DesiredHeightTwips,
            PlacementCount = 1, HasGeometry = image.DesiredWidthTwips.HasValue || image.DesiredHeightTwips.HasValue, Location = location
        });
        assetIndex++;
    }

    private static OfficeImageSourceCrop ReadCrop(RtfImage image) {
        if (image.CropLeft == null && image.CropTop == null && image.CropRight == null && image.CropBottom == null) return OfficeImageSourceCrop.None;
        // The crop counts in the size that the picture has before scaling. Pixel sizes use 96 DPI when the picture states none.
        double width = Size(image.DesiredWidthTwips, image.SourceWidth), height = Size(image.DesiredHeightTwips, image.SourceHeight);
        int left = Math.Max(image.CropLeftTwips ?? 0, 0), top = Math.Max(image.CropTopTwips ?? 0, 0);
        int right = Math.Max(image.CropRightTwips ?? 0, 0), bottom = Math.Max(image.CropBottomTwips ?? 0, 0);
        // Without a size it is unknown what an edge hides, so nothing counts as visible.
        if (width == 0D && (left > 0 || right > 0) || height == 0D && (top > 0 || bottom > 0)) return ReaderRecognitionImage.NothingVisible;
        return ReaderRecognitionImage.ReadVisiblePart(Share(left, width), Share(top, height), Share(right, width), Share(bottom, height));

        static double Share(int edge, double size) => edge > 0 ? edge / size : 0D;
        static double Size(int? twips, int? pixels) => twips > 0 ? twips.Value : pixels > 0 ? pixels.Value * 15D : 0D;
    }

    private static OfficeDocumentAsset BuildRtfObjectAsset(RtfObject value, ReaderLocation owner, int index) {
        string id = "rtf-object-" + index.ToString("D4", CultureInfo.InvariantCulture);
        return new OfficeDocumentAsset {
            Id = id, Kind = "embedded-object", FileName = OfficeDocumentAssetNaming.BuildFileName(id, ".bin"),
            Title = value.Name ?? value.ClassName, Length = value.Data.LongLength,
            PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(value.Data), PayloadBytes = value.Data,
            Location = BuildRtfRichLocation(owner.Path!, owner.SourceBlockIndex, "embedded-object", id)
        };
    }

    private static OfficeDocumentLink BuildRtfLink(string? uri, string? destination, string? text, ReaderLocation owner, int index) => new OfficeDocumentLink {
        Id = "rtf-link-" + index.ToString("D4", CultureInfo.InvariantCulture), Kind = string.IsNullOrWhiteSpace(uri) ? "internal" : "uri",
        Uri = uri, DestinationName = destination, Text = text,
        Location = BuildRtfRichLocation(owner.Path!, owner.SourceBlockIndex, "hyperlink", owner.BlockAnchor + "-link-" + index.ToString("D4", CultureInfo.InvariantCulture))
    };

    private static OfficeDocumentFormField BuildRtfForm(RtfField field, ReaderLocation owner, int index) {
        RtfFormFieldData data = field.FormFieldData!;
        return new OfficeDocumentFormField {
            Id = "rtf-form-" + index.ToString("D4", CultureInfo.InvariantCulture), Name = data.Name,
            Kind = data.Kind?.ToString() ?? "unknown", Value = data.IsChecked is bool ticked ? ticked ? "true" : "false" : RtfCurrentText.Read(field), IsReadOnly = data.Protected == true,
            Location = BuildRtfRichLocation(owner.Path!, owner.SourceBlockIndex, "form-field", "rtf-form-" + index.ToString("D4", CultureInfo.InvariantCulture))
        };
    }

    private static void ApplyRtfTableLimit(ReaderTable table, int maxRows) {
        table.ColumnProfiles = ReaderTableProfiler.CreateProfiles(table.Columns, table.Rows);
        if (maxRows <= 0 || table.Rows.Count <= maxRows) return;
        table.Rows = table.Rows.Take(maxRows).ToArray();
        table.MergedCells = ReaderTableMergedCells.Slice(table.MergedCells, 0, maxRows);
        table.Truncated = true;
        table.ColumnProfiles = ReaderTableProfiler.CreateProfiles(table.Columns, table.Rows);
    }

    private static string BuildRtfTableText(ReaderTable table) {
        return string.Join(Environment.NewLine, table.Rows.Select(static row => string.Join(" | ", row)));
    }

    private static IEnumerable<OfficeDocumentDiagnostic> MapRtfDiagnostics(IReadOnlyList<RtfDiagnostic> diagnostics, string path) {
        foreach (RtfDiagnostic diagnostic in diagnostics) yield return new OfficeDocumentDiagnostic {
            Severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error ? OfficeDiagnosticSeverity.Error : diagnostic.Severity == OfficeDiagnosticSeverity.Information ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
            Category = OfficeDocumentDiagnosticCategory.Parsing, Code = diagnostic.Code, Message = diagnostic.Message,
            Source = "officeimo.rtf", IsRecoverable = diagnostic.Severity != OfficeDiagnosticSeverity.Error,
            Location = new ReaderLocation { Path = path, SourceBlockKind = "diagnostic", BlockAnchor = "rtf-position-" + diagnostic.Position.ToString(CultureInfo.InvariantCulture) }
        };
    }

    private static IEnumerable<OfficeDocumentDiagnostic> MapReaderRtfConversionDiagnostics(RtfConversionReport report, string path) {
        foreach (RtfConversionDiagnostic diagnostic in report.NativeDiagnostics) {
            if (!IsReaderConversionDiagnostic(diagnostic)) continue;
            yield return new OfficeDocumentDiagnostic {
                Severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Content,
                Code = diagnostic.Code,
                Message = diagnostic.Message,
                Source = "officeimo.reader.rtf",
                IsRecoverable = diagnostic.Severity != OfficeDiagnosticSeverity.Error,
                Location = new ReaderLocation {
                    Path = diagnostic.SourcePath ?? path,
                    SourceBlockKind = diagnostic.Feature ?? "adapter",
                    BlockAnchor = "rtf-adapter-" + diagnostic.Code
                },
                Attributes = new Dictionary<string, string> {
                    ["action"] = diagnostic.Action.ToString(),
                    ["count"] = diagnostic.Count.ToString(CultureInfo.InvariantCulture),
                    ["detail"] = diagnostic.Detail ?? string.Empty
                }
            };
        }
    }

    private static IReadOnlyList<OfficeDocumentMetadataEntry> BuildRtfMetadata(RtfDocument document, RtfRichProjection projection) {
        var metadata = new List<OfficeDocumentMetadataEntry> {
            RtfMetadata("rtf-font-count", "FontCount", document.Fonts.Count),
            RtfMetadata("rtf-style-count", "StyleCount", document.Styles.Count),
            RtfMetadata("rtf-block-count", "BlockCount", projection.Blocks.Count),
            RtfMetadata("rtf-table-count", "TableCount", projection.Tables.Count),
            RtfMetadata("rtf-link-count", "LinkCount", projection.Links.Count),
            RtfMetadata("rtf-asset-count", "AssetCount", projection.Assets.Count),
            RtfMetadata("rtf-form-count", "FormFieldCount", projection.Forms.Count)
        };
        if (document.Properties.NumberOfPages.HasValue && document.Properties.NumberOfPages.Value > 0) {
            metadata.Add(RtfMetadata("rtf-page-count", "NumberOfPages", document.Properties.NumberOfPages.Value));
        }
        return metadata.AsReadOnly();
    }

    private static OfficeDocumentMetadataEntry RtfMetadata(string id, string name, int count) => new OfficeDocumentMetadataEntry {
        Id = id, Category = "rtf.summary", Name = name, Value = count.ToString(CultureInfo.InvariantCulture), ValueType = "count"
    };

    private static string ResolveRtfBlockKind(IRtfBlock block) => block is RtfParagraph paragraph && paragraph.ListKind != RtfListKind.None ? "list-item" : block switch {
        RtfParagraph => "paragraph", RtfTable => "table", RtfImage => "image", RtfObject => "object", RtfShape => "shape", _ => "block"
    };

    private static string? GetRtfImageExtension(OfficeImageFormat format) => format switch {
        OfficeImageFormat.Png => ".png", OfficeImageFormat.Jpeg => ".jpg", OfficeImageFormat.Emf => ".emf", OfficeImageFormat.Wmf => ".wmf", OfficeImageFormat.Dib => ".dib", _ => null
    };

    private static ReaderLocation BuildRtfRichLocation(string path, int? blockIndex, string kind, string anchor, int? tableIndex = null) => new ReaderLocation {
        Path = path, SourceBlockIndex = blockIndex, SourceBlockKind = kind, BlockAnchor = anchor, TableIndex = tableIndex
    };

    private sealed class RtfRichProjection {
        internal RtfRichProjection(RtfPicturePlaces? places = null) => Places = places;

        internal RtfPicturePlaces? Places { get; }
        internal List<OfficeDocumentBlock> Blocks { get; } = new List<OfficeDocumentBlock>();
        internal List<ReaderTable> Tables { get; } = new List<ReaderTable>();
        internal List<OfficeDocumentAsset> Assets { get; } = new List<OfficeDocumentAsset>();
        internal List<OfficeDocumentLink> Links { get; } = new List<OfficeDocumentLink>();
        internal List<OfficeDocumentFormField> Forms { get; } = new List<OfficeDocumentFormField>();
        internal List<ReaderVisual> Visuals { get; } = new List<ReaderVisual>();
    }
}
