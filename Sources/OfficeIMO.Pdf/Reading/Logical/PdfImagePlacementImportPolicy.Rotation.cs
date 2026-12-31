using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Which turned images an adapter can place.</summary>
internal enum PdfImageRotationSupport {
    None,
    QuarterTurns,
    AnyAngle
}

/// <summary>
/// How an editable picture shows a placement: its size before it is turned, in points, how it is mirrored in that frame,
/// and then how far it is turned clockwise. The rotation of the page is included.
/// </summary>
internal readonly record struct PdfImagePlacementFrame(double Width, double Height, bool FlipHorizontal, bool FlipVertical, double Rotation) {
    /// <summary>Word processors exchange the sides of the frame of a picture that lies rather on its side.</summary>
    internal bool IsOnItsSide => Rotation % 180D is >= 45D and < 135D;
}

internal static partial class PdfImagePlacementImportPolicy {
    /// <summary>A page with more turned images than this is painted from them, letter by letter or in tiles.</summary>
    private const int MaximumTurnedImages = 200;

    /// <summary>Gets the frame of an importable placement.</summary>
    internal static PdfImagePlacementFrame GetFrame(PdfLogicalPage page, PdfImagePlacement placement, PdfImagePlacementImportAssessment assessment) {
        (_, _, double width, double height) = assessment.GetVisibleBounds(placement);
        double unit = page.UserUnit.GetValueOrDefault(1D);
        if (placement.IsAxisAligned) {
            return new PdfImagePlacementFrame(width * unit, height * unit, placement.A < 0D, placement.D < 0D, NormalizeDegrees(page.RotationDegrees));
        }

        double angle = NormalizeDegrees(page.RotationDegrees - Math.Atan2(placement.B, placement.A) * 180D / Math.PI);
        bool mirrored = placement.A * placement.D - placement.B * placement.C < 0D;
        if (IsQuarterTurn(placement)) {
            return new PdfImagePlacementFrame(height * unit, width * unit, false, mirrored, NormalizeDegrees(Math.Round(angle / 90D) * 90D));
        }
        return new PdfImagePlacementFrame(Length(placement.A, placement.B) * unit, Length(placement.C, placement.D) * unit, false, mirrored, Math.Round(angle, 2));
    }

    /// <summary>
    /// Returns the visible pixels of a placement as the page shows them, already turned by quarter turns and mirrored, for
    /// formats whose pictures cannot be turned. A placement that is neither keeps its original file.
    /// </summary>
    internal static bool TryGetUprightImagePayload(PdfLogicalImage image, PdfImagePlacementImportAssessment assessment, PdfImagePlacementFrame frame,
        out byte[] bytes, out string mimeType, CancellationToken cancellationToken) {
        if (!frame.FlipHorizontal && !frame.FlipVertical && frame.Rotation == 0D) {
            return TryGetVisibleImagePayload(image, assessment, out bytes, out mimeType, out _);
        }

        bytes = Array.Empty<byte>();
        mimeType = "image/png";
        if (frame.Rotation % 90D != 0D || DecodeForCrop(image, cancellationToken) is not OfficeRasterImage raster) return false;
        (int left, int top, int right, int bottom) = GetVisibleCropPixels(raster.Width, raster.Height, assessment);
        int width = raster.Width - left - right, height = raster.Height - top - bottom;
        if (width <= 0 || height <= 0) return false;
        // Turning needs a second canvas; an image too large for two is left out instead of ending the conversion.
        if ((long)raster.Width * raster.Height * 4 + (long)width * height * 4 + 65536 > OfficeRasterGuards.MaxDecodedBytes ||
            (long)width * height * 8 + 65536 > OfficeRasterGuards.MaxDecodedBytes) return false;
        if (assessment.Crop != null) raster = OfficeRasterTransforms.Crop(raster, left, top, width, height, cancellationToken);
        if (frame.FlipHorizontal || frame.FlipVertical) raster = OfficeRasterTransforms.Flip(raster, frame.FlipHorizontal, frame.FlipVertical, cancellationToken);
        if (frame.Rotation != 0D) raster = OfficeRasterTransforms.Rotate(raster, frame.Rotation, cancellationToken: cancellationToken);
        bytes = OfficePngWriter.Encode(raster, cancellationToken: cancellationToken);
        return bytes.Length > 0;
    }

    private static bool CanPlaceTurned(PdfLogicalPage page, PdfImagePlacement placement, PdfImageRotationSupport support) {
        if (support == PdfImageRotationSupport.None || !IsFinite(placement.A) || !IsFinite(placement.B) || !IsFinite(placement.C) || !IsFinite(placement.D)) return false;
        double width = Length(placement.A, placement.B), height = Length(placement.C, placement.D);
        // The sides of a sheared image are not at a right angle.
        if (width <= 0D || height <= 0D || Math.Abs(placement.A * placement.C + placement.B * placement.D) > width * height * 0.002D) return false;
        if (support == PdfImageRotationSupport.QuarterTurns && !IsQuarterTurn(placement)) return false;
        int turned = 0;
        for (int index = 0; index < page.Images.Count; index++) {
            IReadOnlyList<PdfImagePlacement> placements = page.Images[index].Placements;
            for (int placementIndex = 0; placementIndex < placements.Count; placementIndex++) {
                if (!placements[placementIndex].IsAxisAligned && ++turned > MaximumTurnedImages) return false;
            }
        }
        return true;
    }

    private static bool IsQuarterTurn(PdfImagePlacement placement) => Math.Abs(placement.A) <= GeometryTolerance && Math.Abs(placement.D) <= GeometryTolerance;

    private static double NormalizeDegrees(double degrees) => (degrees % 360D + 360D) % 360D;
}
