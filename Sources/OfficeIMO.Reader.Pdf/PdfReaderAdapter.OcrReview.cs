using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    /// <summary>Finds what to recognize. The visible part of an image that the page shows in part is added to <paramref name="assets"/>.</summary>
    private static IEnumerable<OfficeDocumentOcrCandidate> BuildDocumentOcrCandidates(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source,
        List<OfficeDocumentAsset> assets, ReaderPdfOptions options, CancellationToken cancellationToken) {
        var assetsByPage = ReaderContainers.Group(assets, static asset => asset.Location, bySelection: true, cancellationToken);
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalPage page = pages[pageIndex];
            string? reason = GetOcrReviewReason(page, options, placementsOnly: false, cancellationToken);
            if (reason is null) continue;

            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            int pageNumber = page.PageNumber;
            string idPrefix = "pdf-page-" + pageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture);
            IReadOnlyList<ScanTile> tiles = Array.Empty<ScanTile>();
            string[] assetIds = Array.Empty<string>();
            OfficeDocumentAsset[]? parts = null;
            // The whole image could add text that the page does not show, so several images are left for a review of the page
            // when a part of one cannot be cut out. A single one keeps its candidate, whose missing payload is reported.
            // Strips are treated as separate images when they cannot be joined or the page is not recognized with them joined.
            bool joinStrips = true;
            for (int attempt = 0; attempt < 2 && parts is null; attempt++) {
                tiles = FindScanTiles(page, ref joinStrips, cancellationToken);
                if (joinStrips) joinStrips = false;
                else attempt++;
                assetIds = tiles.Select(tile => idPrefix + "-image-" + tile.ImageIndex.ToString("D4", CultureInfo.InvariantCulture)).ToArray();
                if (tiles.Count > 0) parts = TryBuildVisibleParts(page, tiles, assetIds, source, selectionIndex, cancellationToken);
            }
            if (parts is not null) {
                assets.AddRange(parts);
                for (int tile = 0; tile < tiles.Count; tile++) {
                    PdfVisibleScan visible = tiles[tile].Visible;
                    yield return new OfficeDocumentOcrCandidate {
                        Id = idPrefix + "-ocr-" + tile.ToString("D4", CultureInfo.InvariantCulture),
                        Kind = "image",
                        Reason = reason,
                        Confidence = 0.85D,
                        AssetId = assetIds[tile],
                        ShownOrientation = tiles[tile].Orientation,
                        ImageCount = 1,
                        TextBlockCount = page.TextBlocks.Count,
                        Location = OcrReviewLocation(source, pageNumber, selectionIndex, tile),
                        Region = new OfficeDocumentRegion { X = visible.X, Y = visible.Y, Width = visible.Width, Height = visible.Height }
                    };
                }
                continue;
            }
            PdfLogicalImage? image = page.Images.Count == 1 ? page.Images[0] : null;
            ReaderLocation location = OcrReviewLocation(source, pageNumber, selectionIndex);

            yield return new OfficeDocumentOcrCandidate {
                Id = idPrefix + "-ocr-0000",
                Kind = image == null ? "page" : "image",
                Reason = reason,
                Confidence = 0.85D,
                AssetId = assetsByPage[ReaderContainers.GetKey(location, bySelection: true)].FirstOrDefault()?.Id,
                ImageCount = page.Images.Count,
                TextBlockCount = page.TextBlocks.Count,
                Location = location,
                Region = BuildOcrCandidateRegion(page, image)
            };
        }
    }

    private static IEnumerable<OfficeDocumentDiagnostic> BuildLeanOcrDiagnostics(IReadOnlyList<PdfLogicalPage> pages,
        SourceMetadata source, ReaderPdfOptions options, CancellationToken cancellationToken) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalPage page = pages[pageIndex];
            string? reason = GetOcrReviewReason(page, options, placementsOnly: true, cancellationToken);
            if (reason is not null) {
                yield return BuildOcrDiagnostic(reason, OcrReviewLocation(source, page.PageNumber,
                    GetPageSelectionIndex(source, pageIndex)));
            }
        }
    }

    /// <summary>What is recognized as one picture: an image, a part of one, or a scan stored in strips that start with the image.</summary>
    private readonly struct ScanTile(int order, int imageIndex, PdfVisibleScan visible, OfficeImageOrientation? orientation, PdfScanStrips? strips = null) {
        internal int Order { get; } = order;
        internal int ImageIndex { get; } = imageIndex;
        internal PdfVisibleScan Visible { get; } = visible;
        internal PdfScanStrips? Strips { get; } = strips;

        /// <summary>How the page turns the stored pixels, or null when it shows them as they are or in no right angle.</summary>
        internal OfficeImageOrientation? Orientation { get; } = orientation;
    }

    /// <summary>
    /// Finds the images of a page that was scanned as one or several of them, in reading order. A scan
    /// stored in strips is joined, because a line of text can lie across their edge. A page made mostly of thin images that do not belong
    /// together is left to page recognition. Otherwise the thin remainder of a scan is included, and only images too small
    /// to hold text are not.
    /// </summary>
    /// <param name="page">The page to search.</param>
    /// <param name="joinStrips">Whether to join strips. It is false afterwards when there were none.</param>
    /// <param name="cancellationToken">Cancels the search.</param>
    private static IReadOnlyList<ScanTile> FindScanTiles(PdfLogicalPage page, ref bool joinStrips, CancellationToken cancellationToken) {
        // In points; a page can use a larger unit.
        double minimumTileSide = 36D / (page.UserUnit ?? 1D), minimumTextHeight = 8D / (page.UserUnit ?? 1D);
        // Parts are cut out and kept in memory, and overlapping ones could hold the pixels of an image many times.
        const int maximumParts = 64;
        const double maximumCoverage = 2D;
        bool single = page.Images.Count == 1;
        bool join = joinStrips;
        joinStrips = false;
        if (page.Images.Count == 0 || single && page.Images[0].Placements.Count == 0) return Array.Empty<ScanTile>();
        List<(int ImageIndex, PdfImagePlacement Placement)> placements = (single
            ? page.Images[0].Placements.Select(static placement => (ImageIndex: 0, Placement: placement))
            : PdfLogicalReadingOrderAnalysis.Analyze(page, PdfLogicalReadingOrderScope.PageContent)
                .Where(static item => item.Kind == PdfLogicalReadingOrderKind.Image && item.PlacementIndex >= 0)
                .Select(item => (item.SourceIndex, page.Images[item.SourceIndex].Placements[item.PlacementIndex]))).ToList();
        List<ScanTile> scans = PdfImagePlacementImportPolicy.ResolveVisibleScans(page, placements, cancellationToken)
            .ConvertAll(scan => new ScanTile(scan.Order, scan.ImageIndex, scan.Visible, GetShownOrientation(page, placements[scan.Order - 1].Placement)));
        if (scans.Count > 1 && !single && join) {
            List<PdfScanStrips> joined = PdfImagePlacementImportPolicy.FindScanStrips(page, placements, cancellationToken);
            joinStrips = joined.Count > 0;
            scans = JoinStrips(scans, joined, strips => GetShownOrientation(page, placements[strips.Order - 1].Placement));
        }
        // The pieces of one image can be painted in any order.
        if (single) scans = OrderAsShown(page, scans);
        // The only image of a page is recognized at any size, unless the page shows it in pieces.
        bool anySize = single && scans.Count == 1;
        double visibleArea = 0D, tileArea = 0D;
        var tiles = new List<ScanTile>();
        foreach (ScanTile scan in scans) {
            PdfVisibleScan visible = scan.Visible;
            double area = visible.Width * visible.Height;
            visibleArea += area;
            double shortSide = Math.Min(visible.Width, visible.Height);
            if (!anySize && (Math.Max(visible.Width, visible.Height) < minimumTileSide || shortSide < minimumTextHeight)) continue;
            if (anySize || shortSide >= minimumTileSide) tileArea += area;
            tiles.Add(scan);
        }
        if (tiles.Count > 0 && tileArea * 2D >= visibleArea &&
            tiles.Count(static tile => !tile.Visible.CanPrepare || tile.Visible.Crop is not null) <= maximumParts &&
            tiles.SelectMany(static tile => tile.Strips?.ImageIndexes.Distinct().Select(static index => (Index: index, Crop: (PdfImagePlacementCrop?)null))
                ?? new[] { (Index: tile.ImageIndex, Crop: tile.Visible.Crop) }).GroupBy(static part => part.Index, static part => part.Crop).All(static crops => crops.Sum(static crop =>
                crop is null ? 0D : (1D - crop.SourceLeft - crop.SourceRight) * (1D - crop.SourceTop - crop.SourceBottom)) <= maximumCoverage)) return tiles;
        if (!single) return Array.Empty<ScanTile>();

        // The candidate of a single image must not lead to text that the page hides, so it gets no part to recognize.
        double left = 0D, bottom = 0D, right = 0D, top = 0D;
        if (scans.Count > 0) {
            left = scans.Min(static scan => scan.Visible.X);
            bottom = scans.Min(static scan => scan.Visible.Y);
            right = scans.Max(static scan => scan.Visible.X + scan.Visible.Width);
            top = scans.Max(static scan => scan.Visible.Y + scan.Visible.Height);
        }
        return new[] { new ScanTile(0, 0, new PdfVisibleScan(left, bottom, right - left, top - bottom, canPrepare: false, crop: null), orientation: null) };
    }

    /// <summary>Finds how the matrix of an image and the rotation of its page together turn the stored pixels.</summary>
    private static OfficeImageOrientation? GetShownOrientation(PdfLogicalPage page, PdfImagePlacement placement) {
        // Where the columns and the rows of the pixels lead on the shown page, to the right and down.
        (double columnX, double columnY) = Turn(placement.A, placement.B);
        (double rowX, double rowY) = Turn(-placement.C, -placement.D);
        // A leaning image is closest to one of the right angles, but one that leans far is none of them.
        bool level = Math.Abs(columnX) > Math.Abs(columnY) * 2D && Math.Abs(rowY) > Math.Abs(rowX) * 2D;
        bool turned = Math.Abs(columnY) > Math.Abs(columnX) * 2D && Math.Abs(rowX) > Math.Abs(rowY) * 2D;
        OfficeImageOrientation orientation = level
            ? columnX > 0D ? rowY > 0D ? OfficeImageOrientation.Normal : OfficeImageOrientation.MirrorVertical
                : rowY > 0D ? OfficeImageOrientation.MirrorHorizontal : OfficeImageOrientation.Rotate180
            : !turned ? OfficeImageOrientation.Normal
            : columnY > 0D ? rowX > 0D ? OfficeImageOrientation.Transpose : OfficeImageOrientation.Rotate90Clockwise
                : rowX > 0D ? OfficeImageOrientation.Rotate90CounterClockwise : OfficeImageOrientation.Transverse;
        return orientation == OfficeImageOrientation.Normal ? null : orientation;

        (double X, double Y) Turn(double x, double y) => (((page.RotationDegrees % 360) + 360) % 360) switch {
            90 => (y, x),
            180 => (-x, y),
            270 => (-y, -x),
            _ => (x, -y)
        };
    }

    /// <summary>Puts scans in place of the strips that they are stored in. An image can be a strip of several scans.</summary>
    private static List<ScanTile> JoinStrips(List<ScanTile> scans, List<PdfScanStrips> joined, Func<PdfScanStrips, OfficeImageOrientation?> getOrientation) {
        var owned = new HashSet<int>();
        var found = new HashSet<string>(StringComparer.Ordinal);
        var tiles = new List<ScanTile>();
        foreach (PdfScanStrips strips in joined) {
            owned.UnionWith(strips.ImageIndexes);
            // The page can show the same scan again.
            if (found.Add(string.Join(",", strips.ImageIndexes))) tiles.Add(new ScanTile(strips.Order, strips.ImageIndexes[0], strips.Visible, getOrientation(strips), strips));
        }
        return scans.Where(scan => !owned.Contains(scan.ImageIndex)).Concat(tiles).OrderBy(static tile => tile.Order).ToList();
    }

    /// <summary>Orders parts from top to bottom and from left to right as the page is shown, with its rotation applied.</summary>
    private static List<ScanTile> OrderAsShown(PdfLogicalPage page, List<ScanTile> scans) => scans
        .Select(scan => (Scan: scan, Bounds: page.TransformBoundsToVisual(scan.Visible.X, scan.Visible.Y,
            scan.Visible.X + scan.Visible.Width, scan.Visible.Y + scan.Visible.Height)))
        // Parts next to each other can start a fraction of a point apart.
        .OrderBy(static part => Math.Round(part.Bounds.Top)).ThenBy(static part => part.Bounds.Left)
        .Select(static part => part.Scan).ToList();

    /// <summary>
    /// Cuts out the tiles that are only a part of their image, joins those stored in strips, and puts their ids into
    /// <paramref name="assetIds"/>. Each image is decoded once. Returns null when a page of several images has a part that
    /// cannot be cut out or joined.
    /// </summary>
    private static OfficeDocumentAsset[]? TryBuildVisibleParts(PdfLogicalPage page, IReadOnlyList<ScanTile> tiles,
        string[] assetIds, SourceMetadata source, int selectionIndex, CancellationToken cancellationToken) {
        var parts = new OfficeDocumentAsset?[tiles.Count];
        foreach (IGrouping<int, int> group in Enumerable.Range(0, tiles.Count)
            .Where(index => !tiles[index].Visible.CanPrepare || tiles[index].Visible.Crop is not null).GroupBy(index => tiles[index].ImageIndex)) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalImage image = page.Images[group.Key];
            bool canCut = page.Images.Count == 1 ? group.Any(index => tiles[index].Visible.CanPrepare) : group.All(index => tiles[index].Visible.CanPrepare);
            OfficeRasterImage? raster = canCut ? PdfImagePlacementImportPolicy.DecodeForCrop(image, cancellationToken) : null;
            if (raster is null && page.Images.Count > 1) return null;
            int number = 0;
            foreach (int index in group) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfVisibleScan visible = tiles[index].Visible;
                byte[]? payload = null;
                int width = 0, height = 0;
                if (raster is not null && visible.Crop is not null &&
                    PdfImagePlacementImportPolicy.TryCrop(raster, visible.Crop, out byte[] bytes, out width, out height)) payload = bytes;
                if (payload is null && page.Images.Count > 1) return null;
                string id = assetIds[index] += "-part-" + number++.ToString("D4", CultureInfo.InvariantCulture);
                parts[index] = BuildPart(id, payload, width, height, image, visible);
            }
        }
        // Several scans can start with the same image.
        var joinedIds = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int index = 0; index < tiles.Count; index++) {
            if (tiles[index].Strips is not PdfScanStrips strips) continue;
            if (PdfImagePlacementImportPolicy.TryJoinStrips(page, strips, out bool isJpeg, cancellationToken) is not byte[] payload) return null;
            string id = assetIds[index] + "-joined";
            joinedIds[id] = joinedIds.TryGetValue(id, out int count) ? ++count : count = 1;
            if (count > 1) id += "-" + count.ToString("D4", CultureInfo.InvariantCulture);
            parts[index] = BuildPart(assetIds[index] = id, payload, strips.Width, strips.Height, page.Images[tiles[index].ImageIndex], strips.Visible, isJpeg);
        }
        return parts.OfType<OfficeDocumentAsset>().ToArray();

        OfficeDocumentAsset BuildPart(string id, byte[]? payload, int width, int height, PdfLogicalImage image, PdfVisibleScan visible, bool isJpeg = false) => new() {
            Id = id,
            Kind = "image",
            MediaType = isJpeg ? "image/jpeg" : "image/png",
            Extension = isJpeg ? ".jpg" : ".png",
            FileName = OfficeDocumentAssetNaming.BuildFileName(id, isJpeg ? ".jpg" : ".png"),
            Width = payload is null ? null : width,
            Height = payload is null ? null : height,
            Length = payload?.LongLength,
            PayloadHash = payload is null ? null : OfficeDocumentAssetHash.ComputeSha256Hex(payload),
            PayloadBytes = payload,
            SourceObjectId = image.SourceImage.ObjectNumber > 0 ? image.SourceImage.ObjectNumber.ToString(CultureInfo.InvariantCulture) : image.ResourceName,
            Region = new OfficeDocumentRegion { X = visible.X, Y = visible.Y, Width = visible.Width, Height = visible.Height },
            Location = BuildLocation(source, page.PageNumber, selectionIndex, "image", id)
        };
    }

    private static ReaderLocation OcrReviewLocation(SourceMetadata source, int pageNumber, int selectionIndex, int candidateIndex = 0) =>
        BuildLocation(source, pageNumber, selectionIndex, "ocr-candidate", "page-"
            + pageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-"
            + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-ocr-" + candidateIndex.ToString("D4", CultureInfo.InvariantCulture));

    /// <summary>Finds the pages with native text whose images would be offered for recognition if mixed pages were included.</summary>
    private static IReadOnlyList<int> FindUnreviewedImagePages(IReadOnlyList<PdfLogicalPage> pages, ReaderPdfOptions options, CancellationToken cancellationToken) {
        if (options.IncludeMixedPageOcrCandidates) return Array.Empty<int>();
        return pages.Where(page => page.TextBlocks.Any(static block => !string.IsNullOrWhiteSpace(block.Text)) &&
                HasSubstantialImageContent(page, options.MinMixedPageImageAreaRatio, cancellationToken, FindRecognizedText(page)))
            .Select(static page => page.PageNumber).Distinct().ToArray();
    }

    private static string? GetOcrReviewReason(PdfLogicalPage page, ReaderPdfOptions options, bool placementsOnly,
        CancellationToken cancellationToken) {
        if (!page.TextBlocks.Any(static block => !string.IsNullOrWhiteSpace(block.Text))) {
            bool hasImage = !placementsOnly && page.Images.Count > 0;
            if (hasImage || (placementsOnly || options.IncludeMixedPageOcrCandidates) &&
                HasSubstantialImageContent(page, 0D, cancellationToken)) {
                return "PDF page contains image content but no meaningful native text blocks.";
            }
            return null;
        }

        return options.IncludeMixedPageOcrCandidates &&
            HasSubstantialImageContent(page, options.MinMixedPageImageAreaRatio, cancellationToken, FindRecognizedText(page))
                ? "PDF page contains substantial image content alongside native text; review whether OCR is needed for the image content."
                : null;
    }

    private static bool HasSubstantialImageContent(PdfLogicalPage page, double minimumRatio, CancellationToken cancellationToken,
        (double Left, double Bottom, double Right, double Top)? recognized = null) {
        double pageArea = page.Width * page.Height;
        if (!(pageArea > 0) || double.IsInfinity(pageArea) || page.Geometry.HasEmptyEffectiveBoxIntersection) return false;

        PdfPageBox? box = page.Geometry.EffectiveBox;
        IEnumerable<PdfImagePlacement> placements = page.Analysis.ImagePlacements.Count > 0
            ? page.Analysis.ImagePlacements : page.Images.SelectMany(static image => image.Placements);
        var seen = new HashSet<(double Left, double Bottom, double Right, double Top)>();
        double imageArea = 0;
        foreach (PdfImagePlacement placement in placements) {
            cancellationToken.ThrowIfCancellationRequested();
            if (placement.IsHiddenOptionalContent || placement.EffectiveOpacity <= 0D) continue;

            double left = Math.Max(box?.Left ?? 0D, placement.X);
            double bottom = Math.Max(box?.Bottom ?? 0D, placement.Y);
            double right = Math.Min(box?.Right ?? page.Width, placement.X + placement.Width);
            double top = Math.Min(box?.Top ?? page.Height, placement.Y + placement.Height);
            if (placement.Clip is PdfImageClipInfo clip) {
                double clipTop = page.Height - clip.Y;
                left = Math.Max(left, clip.X);
                bottom = Math.Max(bottom, clipTop - clip.Height);
                right = Math.Min(right, clip.X + clip.Width);
                top = Math.Min(top, clipTop);
            }
            if (!(right > left && top > bottom)) continue;
            double area = (right - left) * (top - bottom);
            if (double.IsInfinity(area) || !seen.Add((left, bottom, right, top))) continue;
            if (recognized is (double Left, double Bottom, double Right, double Top) text &&
                left <= text.Right && right >= text.Left && bottom <= text.Top && top >= text.Bottom) continue;
            imageArea += area;
            if (imageArea / pageArea >= minimumRatio) return true;
        }
        return false;
    }

    /// <summary>
    /// Finds where the file already holds the words of its scans, as the hidden text that recognition software writes over
    /// a picture. Returns null when there is none.
    /// </summary>
    private static (double Left, double Bottom, double Right, double Top)? FindRecognizedText(PdfLogicalPage page) {
        const int hiddenTextMode = 3;
        // A hidden stamp or page number is not the text of a picture.
        const int minimumLetters = 20;
        int letters = 0;
        double left = double.MaxValue, bottom = double.MaxValue, right = double.MinValue, top = double.MinValue;
        foreach (PdfTextSpan run in page.Analysis.DecodedRuns) {
            if (run.TextRenderingMode != hiddenTextMode || !PdfPageInteractionMap.HasReadableText(run)) continue;
            letters += run.Text.Count(char.IsLetterOrDigit);
            left = Math.Min(left, run.X);
            right = Math.Max(right, run.X);
            bottom = Math.Min(bottom, run.Y);
            top = Math.Max(top, run.Y);
        }
        return letters >= minimumLetters ? (left, bottom, right, top) : null;
    }

    private static OfficeDocumentRegion BuildOcrCandidateRegion(PdfLogicalPage page, PdfLogicalImage? image) {
        PdfImagePlacement? placement = image?.Placements.Count > 0 ? image.Placements[0] : null;
        if (placement != null) {
            return new OfficeDocumentRegion {
                X = placement.X,
                Y = placement.Y,
                Width = placement.Width,
                Height = placement.Height
            };
        }

        return new OfficeDocumentRegion {
            X = page.Geometry.EffectiveBox?.Left ?? 0D,
            Y = page.Geometry.EffectiveBox?.Bottom ?? 0D,
            Width = page.Width,
            Height = page.Height
        };
    }
}
