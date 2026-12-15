using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    private static IEnumerable<OfficeDocumentOcrCandidate> BuildDocumentOcrCandidates(IReadOnlyList<PdfLogicalPage> pages, SourceMetadata source,
        IReadOnlyList<OfficeDocumentAsset> assets, ReaderPdfOptions options, CancellationToken cancellationToken) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalPage page = pages[pageIndex];
            string? reason = GetOcrReviewReason(page, options, placementsOnly: false, cancellationToken);
            if (reason is null) continue;

            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            int pageNumber = page.PageNumber;
            PdfLogicalImage? image = page.Images.Count == 1 ? page.Images[0] : null;
            OfficeDocumentAsset? asset = assets.FirstOrDefault(asset => IsPageSelection(asset.Location, pageNumber, selectionIndex));

            yield return new OfficeDocumentOcrCandidate {
                Id = "pdf-page-" + pageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-ocr-0000",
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

    private static ReaderLocation OcrReviewLocation(SourceMetadata source, int pageNumber, int selectionIndex) =>
        BuildLocation(source, pageNumber, selectionIndex, "ocr-candidate", "page-"
            + pageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-"
            + selectionIndex.ToString("D4", CultureInfo.InvariantCulture) + "-ocr-0000");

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
