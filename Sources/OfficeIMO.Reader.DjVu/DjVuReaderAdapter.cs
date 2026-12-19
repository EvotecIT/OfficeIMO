using OfficeIMO.DjVu;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reader.DjVu;

internal static class DjVuReaderAdapter {
    internal static OfficeDocumentReadResult Read(string path, ReaderOptions reader, ReaderDjVuOptions options, CancellationToken token) {
        var limits = Limits(reader, options);
        var input = DocumentReaderEngine.ReadAdapterInput(path, reader, token, limits.MaxInputBytes);
        return ReadSnapshot(input, reader, options, limits, token);
    }
    internal static OfficeDocumentReadResult Read(Stream stream, string? name, ReaderOptions reader, ReaderDjVuOptions options, CancellationToken token) {
        var limits = Limits(reader, options);
        var input = DocumentReaderEngine.ReadAdapterInput(stream, name ?? "document.djvu", reader, token, limits.MaxInputBytes);
        return ReadSnapshot(input, reader, options, limits, token);
    }
    private static OfficeDocumentReadResult ReadSnapshot(ReaderAdapterInputSnapshot input, ReaderOptions reader, ReaderDjVuOptions options, DjVuLoadOptions limits, CancellationToken token) {
        var result = Project(DjVuDocument.Load(input.Bytes, limits, token), input.Source, reader, options, token);
        foreach (var chunk in result.Chunks) DocumentReaderEngine.ApplyAdapterSource(chunk, input, reader.ComputeHashes);
        return result;
    }
    /// <summary>
    /// The read's page-image allowance. Only page rendering and PNG encoding are charged; stored-text extraction and
    /// projection between images are not.
    /// </summary>
    private sealed class PageImageTime {
        private readonly TimeSpan _limit;
        private TimeSpan _spent;

        internal PageImageTime(TimeSpan limit) => _limit = limit;

        /// <summary>Returns the allowance left, checking the caller's cancellation first so it is never reported as a timeout.</summary>
        internal TimeSpan Remaining(CancellationToken token) {
            token.ThrowIfCancellationRequested();
            TimeSpan remaining = _limit - _spent;
            if (remaining <= TimeSpan.Zero) throw new OfficeImageExportTimeoutException(_limit);
            return remaining;
        }

        internal T Charge<T>(Func<T> work) {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            try {
                return work();
            } finally {
                _spent += timer.Elapsed;
            }
        }

        /// <summary>Reports the read's limit rather than the share of it that was left for one step.</summary>
        internal OfficeImageExportTimeoutException Exceeded(Exception inner) => new OfficeImageExportTimeoutException(_limit, inner);
    }

    /// <summary>Renders one page within the remaining allowance, keeping a shorter configured render timeout.</summary>
    private static DjVuRenderResult RenderPage(DjVuPage page, DjVuRenderOptions configured, PageImageTime? time, CancellationToken token) {
        if (time == null) return page.Render(configured, token);
        TimeSpan remaining = time.Remaining(token);
        DjVuRenderOptions bounded = configured;
        if (configured.RenderTimeout == Timeout.InfiniteTimeSpan || configured.RenderTimeout > remaining) {
            bounded = configured.Clone();
            bounded.RenderTimeout = remaining;
        }
        try {
            return time.Charge(() => page.Render(bounded, token));
        } catch (OfficeImageExportTimeoutException exception) when (!ReferenceEquals(bounded, configured)) {
            throw time.Exceeded(exception);
        }
    }

    /// <summary>Encodes one page image as PNG within the remaining allowance.</summary>
    private static byte[] EncodePage(OfficeRasterImage image, long maximumBytes, PageImageTime? time, CancellationToken token) {
        var options = new OfficeRasterEncodingOptions { MaxEncodedBytes = maximumBytes };
        if (time == null) return image.ToBytes(OfficeImageExportFormat.Png, options, token);
        TimeSpan remaining = time.Remaining(token);
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(token);
        deadline.CancelAfter(remaining);
        try {
            return time.Charge(() => image.ToBytes(OfficeImageExportFormat.Png, options, deadline.Token));
        } catch (OperationCanceledException exception) when (!token.IsCancellationRequested && deadline.IsCancellationRequested) {
            throw time.Exceeded(exception);
        }
    }

    private static DjVuLoadOptions Limits(ReaderOptions reader, ReaderDjVuOptions options) {
        var limits = options.LoadOptions.Clone();
        if (reader.MaxInputBytes.HasValue) limits.MaxInputBytes = Math.Min(limits.MaxInputBytes, reader.MaxInputBytes.Value);
        return limits;
    }

    internal static OfficeDocumentReadResult Project(DjVuDocument document, OfficeDocumentSource source, ReaderOptions reader, ReaderDjVuOptions options, CancellationToken token) {
        var limits = reader.ResourceLimits?.CloneValidated();
        int maxChars = Math.Max(1, reader.MaxChars);
        var chunks = new List<ReaderChunk>();
        var blocks = new List<OfficeDocumentBlock>();
        var pages = new List<OfficeDocumentPage>();
        var assets = new List<OfficeDocumentAsset>();
        var candidates = new List<OfficeDocumentOcrCandidate>();
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        var metadata = new List<OfficeDocumentMetadataEntry>();
        var links = new List<OfficeDocumentLink>();
        metadata.Add(new OfficeDocumentMetadataEntry { Id = "djvu-page-count", Category = "reader.container", Name = "PageCount",
            Value = document.Pages.Count.ToString(CultureInfo.InvariantCulture), ValueType = "count" });
        long assetBytes = 0, chunkCharacters = 0, blockCharacters = 0;
        var pageImageTime = reader.LayoutTimeout == Timeout.InfiniteTimeSpan ? null : new PageImageTime(reader.LayoutTimeout);
        foreach (var page in DjVuPageSelection.Select(document, options.PageSelector?.Resolve(document.Pages.Count), options.LoadOptions.MaxPages,
            nameof(options.LoadOptions.MaxPages), token)) {
            token.ThrowIfCancellationRequested();
            int pageOrder = pages.Count + 1;
            var location = new ReaderLocation { Path = source.Path, PageNumber = page.Number, LogicalOrder = pageOrder };
            var text = page.GetText(token);
            var pageBlocks = new List<OfficeDocumentBlock>();
            int part = 0;
            foreach (string value in DocumentReaderEngine.EnumerateAdapterProjection(text.Text, maxChars, maxChars)) {
                token.ThrowIfCancellationRequested();
                Check(chunks.Count + 1L, limits?.MaxChunks, nameof(ReaderResourceLimits.MaxChunks));
                Check(chunkCharacters + value.Length * 2L, limits?.MaxChunkCharacters, nameof(ReaderResourceLimits.MaxChunkCharacters));
                chunkCharacters += value.Length * 2L;
                var chunkLocation = new ReaderLocation { Path = source.Path, PageNumber = page.Number, LogicalOrder = pageOrder, BlockIndex = chunks.Count, BlockAnchor = "djvu-page-" + page.Number + "-part-" + part };
                chunks.Add(new ReaderChunk { Id = chunkLocation.BlockAnchor!, Kind = ReaderInputKind.DjVu, Location = chunkLocation,
                    Text = value, Markdown = value, ContinuesPreviousChunk = part++ > 0,
                    SourceId = source.SourceId, SourceHash = source.SourceHash, SourceLength = source.Length,
                    SourceLastWriteUtc = source.LastWriteUtc, TokenEstimate = Math.Max(1, (value.Length + 3) / 4) });
            }
            foreach (var zone in WordZones(text.Zones)) {
                token.ThrowIfCancellationRequested();
                Check(blocks.Count + 1L, limits?.MaxBlocks, nameof(ReaderResourceLimits.MaxBlocks));
                // Sibling zones may overlap. Bound their retained strings before copying,
                // independently of the compact native text layer and chunk projections.
                Check(blockCharacters + zone.CharacterLength, options.LoadOptions.MaxTextCharacters, nameof(DjVuLoadOptions.MaxTextCharacters));
                blockCharacters += zone.CharacterLength;
                var display = page.GetDisplayBounds(zone.Bounds);
                var block = new OfficeDocumentBlock { Id = "djvu-page-" + page.Number + "-word-" + pageBlocks.Count, Kind = "word",
                    Text = text.Text.Substring(zone.CharacterOffset, zone.CharacterLength),
                    Location = new ReaderLocation { Path = source.Path, PageNumber = page.Number, LogicalOrder = pageOrder, SourceBlockKind = "stored-text", SourceBlockIndex = pageBlocks.Count },
                    Region = Points(display, page.Dpi) };
                blocks.Add(block); pageBlocks.Add(block);
            }
            if (pageBlocks.Count == 0 && text.Text.Length != 0) {
                Check(blocks.Count + 1L, limits?.MaxBlocks, nameof(ReaderResourceLimits.MaxBlocks));
                Check(blockCharacters + text.Text.Length, options.LoadOptions.MaxTextCharacters, nameof(DjVuLoadOptions.MaxTextCharacters));
                blockCharacters += text.Text.Length;
                var block = new OfficeDocumentBlock { Id = "djvu-page-" + page.Number + "-text", Kind = "paragraph", Text = text.Text, Location = location };
                blocks.Add(block); pageBlocks.Add(block);
            }
            bool missing = text.Status == DjVuTextStatus.Absent || text.Status == DjVuTextStatus.Empty;
            metadata.Add(new OfficeDocumentMetadataEntry { Id = "djvu-page-" + page.Number + "-text-status", Category = "djvu", Name = "stored-text-status", Value = text.Status.ToString(), ValueType = "string", SourceObjectId = page.Id, Location = location });
            metadata.Add(new OfficeDocumentMetadataEntry { Id = "djvu-page-" + page.Number + "-rotation", Category = "djvu", Name = "source-rotation-degrees", Value = page.Rotation.ToString(CultureInfo.InvariantCulture), ValueType = "number", SourceObjectId = page.Id, Location = location });
            if (text.Status == DjVuTextStatus.Corrupt) diagnostics.Add(new OfficeDocumentDiagnostic {
                Code = "djvu.text.corrupt", Message = text.Diagnostic ?? "Stored DjVu text is corrupt.", Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Parsing, Source = "OfficeIMO.DjVu", IsRecoverable = true, Location = location });
            OfficeDocumentAsset? asset = null;
            if (options.ImageMode == ReaderDjVuImageMode.AllPages || options.ImageMode == ReaderDjVuImageMode.MissingTextPages && missing) {
                Check(assets.Count + 1L, options.MaxPageImages, nameof(ReaderDjVuOptions.MaxPageImages));
                Check(assets.Count + 1L, limits?.MaxAssets, nameof(ReaderResourceLimits.MaxAssets));
                long remaining = options.MaxTotalPageImageBytes - assetBytes;
                string byteLimitName = nameof(ReaderDjVuOptions.MaxTotalPageImageBytes);
                long byteLimit = options.MaxTotalPageImageBytes;
                if (limits?.MaxAssetBytes is long readerBytes && readerBytes - assetBytes < remaining) {
                    remaining = readerBytes - assetBytes;
                    byteLimitName = nameof(ReaderResourceLimits.MaxAssetBytes); byteLimit = readerBytes;
                }
                if (remaining <= 0) throw ReaderLimit.Exceeded(byteLimitName, byteLimit);
                if (options.MaxPageImageBytes < remaining) {
                    remaining = options.MaxPageImageBytes;
                    byteLimitName = nameof(ReaderDjVuOptions.MaxPageImageBytes); byteLimit = options.MaxPageImageBytes;
                }
                var rendered = RenderPage(page, options.RenderOptions, pageImageTime, token);
                byte[] payload;
                try { payload = EncodePage(rendered.Image, remaining, pageImageTime, token); }
                catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ImageExportBatch) { throw ReaderLimit.Exceeded(byteLimitName, byteLimit); }
                assetBytes += payload.LongLength;
                asset = new OfficeDocumentAsset { Id = "djvu-page-" + page.Number + "-image", Kind = "image", MediaType = "image/png", Extension = ".png",
                    FileName = "page-" + page.Number.ToString(CultureInfo.InvariantCulture) + ".png", SourceObjectId = page.Id,
                    Width = rendered.Image.Width, Height = rendered.Image.Height, PayloadBytes = payload, Length = payload.LongLength,
                    PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(payload), Location = location,
                    Region = new OfficeDocumentRegion { Width = page.DisplayWidth * 72.0 / page.Dpi, Height = page.DisplayHeight * 72.0 / page.Dpi } };
                assets.Add(asset);
                foreach (var diagnostic in rendered.Diagnostics) diagnostics.Add(new OfficeDocumentDiagnostic { Code = diagnostic.Code, Message = diagnostic.Message,
                    Severity = OfficeDiagnosticSeverity.Warning, Category = OfficeDocumentDiagnosticCategory.Content, Source = "OfficeIMO.DjVu", IsRecoverable = true, Location = location });
            }
            OfficeDocumentOcrCandidate? candidate = null;
            if (missing) {
                candidate = new OfficeDocumentOcrCandidate { Id = "djvu-page-" + page.Number + "-ocr", Kind = "page", AssetId = asset?.Id,
                    Reason = text.Status == DjVuTextStatus.Absent ? "The page has no stored text layer." : "The stored text layer is empty.",
                    ImageCount = 1, TextBlockCount = 0, Location = location,
                    Region = new OfficeDocumentRegion { Width = page.DisplayWidth * 72.0 / page.Dpi, Height = page.DisplayHeight * 72.0 / page.Dpi } };
                candidates.Add(candidate);
            }
            pages.Add(new OfficeDocumentPage { Number = page.Number, Name = page.Title, Location = location,
                Width = page.DisplayWidth * 72.0 / page.Dpi, Height = page.DisplayHeight * 72.0 / page.Dpi, RotationDegrees = 0,
                Blocks = pageBlocks.AsReadOnly(), Assets = asset == null ? Array.Empty<OfficeDocumentAsset>() : new[] { asset },
                OcrCandidates = candidate == null ? Array.Empty<OfficeDocumentOcrCandidate>() : new[] { candidate } });
        }
        foreach (var bookmark in Bookmarks(document.Bookmarks)) {
            token.ThrowIfCancellationRequested();
            links.Add(new OfficeDocumentLink { Id = "djvu-bookmark-" + links.Count, Text = bookmark.Title,
                Kind = bookmark.PageNumber.HasValue ? "destination" : "uri", Uri = bookmark.Target.Length == 0 ? null : bookmark.Target,
                DestinationPageNumber = bookmark.PageNumber, Location = new ReaderLocation { Path = source.Path, SourceBlockKind = "outline" } });
        }
        if (document.BookmarkDiagnostic != null) diagnostics.Add(new OfficeDocumentDiagnostic { Code = "djvu.outline.corrupt",
            Message = document.BookmarkDiagnostic, Severity = OfficeDiagnosticSeverity.Warning,
            Category = OfficeDocumentDiagnosticCategory.Parsing, Source = "OfficeIMO.DjVu", IsRecoverable = true });
        var result = DocumentReaderEngine.CreateRichDocumentResult(chunks, ReaderInputKind.DjVu, source,
            new[] { "officeimo.djvu.stored-text", "officeimo.djvu.pages", "officeimo.djvu.display-geometry" }, blocks, Array.Empty<ReaderTable>(), pages, assets, links);
        result.OcrCandidates = candidates.AsReadOnly(); result.Diagnostics = diagnostics.AsReadOnly(); result.Metadata = result.Metadata.Concat(metadata).ToArray();
        if (reader.ComputeHashes) foreach (var chunk in chunks) chunk.ChunkHash = DocumentReaderEngine.ComputeChunkHash(chunk);
        if (chunks.Count > 0) chunks[0].Warnings = diagnostics.Select(d => d.Message).ToArray();
        return result;
    }
    private static IEnumerable<DjVuTextZone> WordZones(IEnumerable<DjVuTextZone> zones) {
        foreach (var zone in zones) {
            if (zone.Kind == DjVuTextZoneKind.Word) yield return zone;
            else foreach (var word in WordZones(zone.Children)) yield return word;
        }
    }
    private static IEnumerable<DjVuBookmark> Bookmarks(IEnumerable<DjVuBookmark> bookmarks) {
        foreach (var bookmark in bookmarks) {
            yield return bookmark;
            foreach (var child in Bookmarks(bookmark.Children)) yield return child;
        }
    }
    private static OfficeDocumentRegion Points(DjVuRectangle bounds, int dpi) => new OfficeDocumentRegion {
        X = bounds.X * 72.0 / dpi, Y = bounds.Y * 72.0 / dpi, Width = bounds.Width * 72.0 / dpi, Height = bounds.Height * 72.0 / dpi };
    private static void Check(long value, long? maximum, string name) {
        if (maximum.HasValue && value > maximum.Value) throw ReaderLimit.Exceeded(name, maximum.Value);
    }
}
