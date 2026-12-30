using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    /// <summary>Finds what to recognize. The visible part of an image that the page shows in part is added to <paramref name="assets"/>.</summary>
    private static IEnumerable<OfficeDocumentOcrCandidate> BuildDocumentOcrCandidates(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source,
        List<OfficeDocumentAsset> assets, ReaderPdfOptions options, CancellationToken cancellationToken) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalPage page = pages[pageIndex];
            string? reason = GetOcrReviewReason(page, options, placementsOnly: false, cancellationToken);
            if (reason is null) continue;

            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            int pageNumber = page.PageNumber;
            string idPrefix = "pdf-page-" + pageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture);
            IReadOnlyList<(int ImageIndex, PdfVisibleScan Visible)> tiles = FindScanTiles(page, cancellationToken);
            var assetIds = new List<string>(tiles.Count);
            var parts = new List<OfficeDocumentAsset>();
            foreach ((int imageIndex, PdfVisibleScan visible) in tiles) {
                cancellationToken.ThrowIfCancellationRequested();
                string assetId = idPrefix + "-image-" + imageIndex.ToString("D4", CultureInfo.InvariantCulture);
                if (visible.CanPrepare && visible.Crop is null) {
                    assetIds.Add(assetId);
                    continue;
                }
                OfficeDocumentAsset part = BuildVisiblePart(page.Images[imageIndex], visible, assetId + "-part-" + parts.Count.ToString("D4", CultureInfo.InvariantCulture),
                    source, pageNumber, selectionIndex);
                // The whole image could add text that the page does not show, so several images are left for a review of
                // the page. A single one keeps its candidate, whose missing payload is reported.
                if (part.PayloadBytes is null && page.Images.Count > 1) {
                    assetIds.Clear();
                    parts.Clear();
                    break;
                }
                parts.Add(part);
                assetIds.Add(part.Id);
            }
            if (assetIds.Count > 0) {
                assets.AddRange(parts);
                for (int tile = 0; tile < tiles.Count; tile++) {
                    PdfVisibleScan visible = tiles[tile].Visible;
                    yield return new OfficeDocumentOcrCandidate {
                        Id = idPrefix + "-ocr-" + tile.ToString("D4", CultureInfo.InvariantCulture),
                        Kind = "image",
                        Reason = reason,
                        Confidence = 0.85D,
                        AssetId = assetIds[tile],
                        ImageCount = 1,
                        TextBlockCount = page.TextBlocks.Count,
                        Location = OcrReviewLocation(source, pageNumber, selectionIndex, tile),
                        Region = new OfficeDocumentRegion { X = visible.X, Y = visible.Y, Width = visible.Width, Height = visible.Height }
                    };
                }
                continue;
            }
            PdfLogicalImage? image = page.Images.Count == 1 ? page.Images[0] : null;
            OfficeDocumentAsset? asset = assets.FirstOrDefault(asset => IsPageSelection(asset.Location, pageNumber, selectionIndex));

            yield return new OfficeDocumentOcrCandidate {
                Id = idPrefix + "-ocr-0000",
                Kind = image == null ? "page" : "image",
                Reason = reason,
                Confidence = 0.85D,
                AssetId = asset?.Id,
                ImageCount = page.Images.Count,
                TextBlockCount = page.TextBlocks.Count,
                Location = OcrReviewLocation(source, pageNumber, selectionIndex),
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

    /// <summary>
    /// Finds the images of a page that was scanned as one or several of them, in reading order. Each is recognized on its
    /// own, so a page made mostly of strips too thin for that is left to page recognition. Otherwise the thin remainder of
    /// a scan is included, and only images too small to hold text are not.
    /// </summary>
    private static IReadOnlyList<(int ImageIndex, PdfVisibleScan Visible)> FindScanTiles(PdfLogicalPage page, CancellationToken cancellationToken) {
        const double minimumTileSide = 36D, minimumTextHeight = 8D;
        bool single = page.Images.Count == 1;
        if (page.Images.Count == 0 || single && page.Images[0].Placements.Count == 0) return Array.Empty<(int, PdfVisibleScan)>();
        IEnumerable<(int ImageIndex, PdfImagePlacement Placement)> placements = single
            ? page.Images[0].Placements.Select(static placement => (0, placement))
            : PdfLogicalReadingOrderAnalysis.Analyze(page, PdfLogicalReadingOrderScope.PageContent)
                .Where(static item => item.Kind == PdfLogicalReadingOrderKind.Image && item.PlacementIndex >= 0)
                .Select(item => (item.SourceIndex, page.Images[item.SourceIndex].Placements[item.PlacementIndex]));
        double visibleArea = 0D, tileArea = 0D;
        var tiles = new List<(int ImageIndex, PdfVisibleScan Visible)>();
        var whole = new HashSet<int>();
        var seen = new HashSet<(int, double, double, double, double)>();
        foreach ((int imageIndex, PdfImagePlacement placement) in placements) {
            cancellationToken.ThrowIfCancellationRequested();
            if (PdfImagePlacementImportPolicy.ResolveVisibleScan(page, placement) is not PdfVisibleScan visible) continue;
            // An image that is painted again adds no text, but its parts can be painted one by one.
            PdfImagePlacementCrop? crop = visible.Crop;
            if (visible.CanPrepare && crop is null ? !whole.Add(imageIndex)
                : crop is not null && !seen.Add((imageIndex, crop.SourceLeft, crop.SourceTop, crop.SourceRight, crop.SourceBottom))) continue;
            double area = visible.Width * visible.Height;
            visibleArea += area;
            double shortSide = Math.Min(visible.Width, visible.Height);
            if (!single && (Math.Max(visible.Width, visible.Height) < minimumTileSide || shortSide < minimumTextHeight)) continue;
            if (single || shortSide >= minimumTileSide) tileArea += area;
            tiles.Add((imageIndex, visible));
        }
        tiles.RemoveAll(tile => whole.Contains(tile.ImageIndex) && !(tile.Visible.CanPrepare && tile.Visible.Crop is null));
        // The candidate of a single image that the page hides completely must not lead to its text either.
        if (single && tiles.Count == 0) return new[] { (0, new PdfVisibleScan(0D, 0D, 0D, 0D, canPrepare: false, crop: null)) };
        return tileArea * 2D >= visibleArea ? tiles : Array.Empty<(int, PdfVisibleScan)>();
    }

    /// <summary>Builds the asset for the visible part of an image, without a payload when that part cannot be cut out.</summary>
    private static OfficeDocumentAsset BuildVisiblePart(PdfLogicalImage image, PdfVisibleScan visible, string id, SourceMetadata source,
        int pageNumber, int selectionIndex) {
        byte[]? payload = null;
        string mimeType = "image/png", extension = ".png";
        (int Width, int Height)? size = null;
        if (visible.CanPrepare) {
            var assessment = new PdfImagePlacementImportAssessment(PdfImagePlacementImportDisposition.Import, 1D, OfficeBlendMode.Normal, visible.Crop);
            if (PdfImagePlacementImportPolicy.TryGetVisibleImagePayload(image, assessment, out byte[] bytes, out mimeType, out extension)) {
                payload = bytes;
                size = PdfImagePlacementImportPolicy.GetVisiblePixelSize(image.Width, image.Height, assessment);
            }
        }
        return new OfficeDocumentAsset {
            Id = id,
            Kind = "image",
            MediaType = mimeType,
            Extension = extension,
            FileName = OfficeDocumentAssetNaming.BuildFileName(id, extension),
            Width = size?.Width,
            Height = size?.Height,
            Length = payload?.LongLength,
            PayloadHash = payload is null ? null : ComputeSha256Hex(payload),
            PayloadBytes = payload,
            SourceObjectId = image.SourceImage.ObjectNumber > 0 ? image.SourceImage.ObjectNumber.ToString(CultureInfo.InvariantCulture) : image.ResourceName,
            Region = new OfficeDocumentRegion { X = visible.X, Y = visible.Y, Width = visible.Width, Height = visible.Height },
            Location = BuildLocation(source, pageNumber, selectionIndex, "image", id)
        };
    }

    private static ReaderLocation OcrReviewLocation(SourceMetadata source, int pageNumber, int selectionIndex, int candidateIndex = 0) =>
        BuildLocation(source, pageNumber, selectionIndex, "ocr-candidate", "page-"
            + pageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-"
            + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-ocr-" + candidateIndex.ToString("D4", CultureInfo.InvariantCulture));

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
            HasSubstantialImageContent(page, options.MinMixedPageImageAreaRatio, cancellationToken)
                ? "PDF page contains substantial image content alongside native text; review whether OCR is needed for the image content."
                : null;
    }

    private static bool HasSubstantialImageContent(PdfLogicalPage page, double minimumRatio, CancellationToken cancellationToken) {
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
            imageArea += area;
            if (imageArea / pageArea >= minimumRatio) return true;
        }
        return false;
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
