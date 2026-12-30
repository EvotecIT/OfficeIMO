using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Images that lie next to each other on the page as the rows of one scan do, first rows first.</summary>
internal sealed class PdfScanStrips(int order, PdfVisibleScan visible, int width, int height, IReadOnlyList<int> imageIndexes) {
    /// <summary>The place of its first strip among the placements.</summary>
    internal int Order { get; } = order;

    /// <summary>What the page shows of the scan.</summary>
    internal PdfVisibleScan Visible { get; } = visible;

    internal int Width { get; } = width;

    internal int Height { get; } = height;

    internal IReadOnlyList<int> ImageIndexes { get; } = imageIndexes;
}

internal static partial class PdfImagePlacementImportPolicy {
    /// <summary>Limits a joined scan, whose pixels are held decoded, to a letter page at 600 dpi.</summary>
    private const long MaximumJoinedPixels = 40_000_000L;

    private const int MaximumJoinedStrips = 4096;

    /// <summary>JPEG stores the sides of a picture in 16 bits.</summary>
    private const int MaximumJpegSide = 65535;

    /// <summary>
    /// Finds scans that are stored as several images, each holding some of the rows. Only images that the page shows as a
    /// whole and in the same scale are joined. Nothing is decoded. The scans have the order of the placements.
    /// </summary>
    internal static List<PdfScanStrips> FindScanStrips(PdfLogicalPage page,
        IEnumerable<(int ImageIndex, PdfImagePlacement Placement)> placements, CancellationToken cancellationToken) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(placements, nameof(placements));
        // Producers round the position of a strip, some of them to whole points.
        double roundingError = 0.5D / (page.UserUnit ?? 1D);
        var strips = new List<ScanStrip>();
        // An image can be painted again in the same place.
        var seen = new HashSet<(int, double, double, double, double, double, double)>();
        int order = 0;
        foreach ((int imageIndex, PdfImagePlacement placement) in placements) {
            cancellationToken.ThrowIfCancellationRequested();
            order++;
            PdfLogicalImage image = page.Images[imageIndex];
            if (image.Width <= 0 || image.Height <= 0 || image.SourceImage.HasUnresolvedTransparencyMask || !(Length(placement.C, placement.D) > 0D) ||
                ResolveVisibleScan(page, placement) is not { CanPrepare: true, Crop: null } ||
                !seen.Add((imageIndex, placement.A, placement.B, placement.C, placement.D, placement.E, placement.F))) continue;
            strips.Add(new ScanStrip(order, imageIndex, image.Width, image.Height, placement));
        }
        strips.Sort(static (first, second) => {
            int result = first.Width.CompareTo(second.Width);
            if (result == 0) result = first.Direction.X.CompareTo(second.Direction.X);
            if (result == 0) result = first.Direction.Y.CompareTo(second.Direction.Y);
            return result != 0 ? result : first.Position.CompareTo(second.Position);
        });

        // Scans can lie side by side, so a strip continues any of the last ones.
        const int maximumOpen = 64;
        var scans = new List<StripScan>();
        foreach (ScanStrip strip in strips) {
            cancellationToken.ThrowIfCancellationRequested();
            int index = scans.Count - 1;
            for (int last = Math.Max(0, scans.Count - maximumOpen); index >= last && !scans[index].Continues(strip, roundingError);) index--;
            if (index < 0 || !scans[index].Continues(strip, roundingError)) {
                scans.Add(new StripScan(strip));
                continue;
            }
            StripScan scan = scans[index];
            scan.Add(strip);
            scans.RemoveAt(index);
            scans.Add(scan);
        }
        return scans.FindAll(static scan => scan.Strips.Exists(strip => strip.ImageIndex != scan.Strips[0].ImageIndex))
            .ConvertAll(static scan => scan.ToResult()).OrderBy(static scan => scan.Order).ToList();
    }

    /// <summary>
    /// Decodes the images of a scan one after the other and writes them as one picture, or returns null when one cannot be
    /// decoded. A scan stored in JPEG stays JPEG, because PNG would take many times the space, unless it is too long for JPEG.
    /// </summary>
    internal static byte[]? TryJoinStrips(PdfLogicalPage page, PdfScanStrips scan, out bool isJpeg, CancellationToken cancellationToken) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(scan, nameof(scan));
        isJpeg = Math.Max(scan.Width, scan.Height) <= MaximumJpegSide && scan.ImageIndexes.All(index => page.Images[index].SourceImage.ContentType == "image/jpeg");
        OfficeRasterImage? joined = null;
        int offset = 0;
        foreach (int imageIndex in scan.ImageIndexes) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalImage image = page.Images[imageIndex];
            if (DecodeForCrop(image, cancellationToken) is not OfficeRasterImage strip || strip.Width != scan.Width || strip.Height != image.Height) return null;
            joined ??= new OfficeRasterImage(scan.Width, scan.Height);
            Buffer.BlockCopy(strip.PixelBuffer, 0, joined.PixelBuffer, offset, strip.PixelBuffer.Length);
            offset += strip.PixelBuffer.Length;
        }
        return joined?.ToBytes(isJpeg ? OfficeImageExportFormat.Jpeg : OfficeImageExportFormat.Png, cancellationToken: cancellationToken);
    }

    private static double Length(double x, double y) => Math.Sqrt(x * x + y * y);

    /// <summary>The place of an image on the page, from the start of its first row to the start of the row after its last one.</summary>
    private sealed class ScanStrip {
        internal ScanStrip(int order, int imageIndex, int width, int height, PdfImagePlacement placement) {
            Order = order;
            ImageIndex = imageIndex;
            Width = width;
            Height = height;
            Placement = placement;
            double length = Length(placement.C, placement.D);
            Direction = (Math.Round(-placement.C / length, 1), Math.Round(-placement.D / length, 1));
            Position = (placement.C + placement.E) * Direction.X + (placement.D + placement.F) * Direction.Y;
        }

        internal int Order { get; }
        internal int ImageIndex { get; }
        internal int Width { get; }
        internal int Height { get; }
        internal PdfImagePlacement Placement { get; }

        /// <summary>Where the rows proceed to, rounded so that strips of one scan compare equal.</summary>
        internal (double X, double Y) Direction { get; }

        /// <summary>The distance of the first row along <see cref="Direction"/>.</summary>
        internal double Position { get; }
    }

    private sealed class StripScan {
        private int _height;

        internal StripScan(ScanStrip first) => Add(first);

        internal List<ScanStrip> Strips { get; } = new();

        internal void Add(ScanStrip strip) {
            Strips.Add(strip);
            _height += strip.Height;
        }

        /// <summary>Whether a strip starts where this scan ends, with the same width, direction and scale.</summary>
        internal bool Continues(ScanStrip strip, double roundingError) {
            ScanStrip first = Strips[0];
            if (strip.Width != first.Width || Strips.Count >= MaximumJoinedStrips || (long)first.Width * (_height + (long)strip.Height) > MaximumJoinedPixels) return false;
            PdfImagePlacement start = first.Placement, end = Strips[Strips.Count - 1].Placement, next = strip.Placement;
            // What one row takes up on the page, on average over the strips so far.
            double rowX = (end.E - start.C - start.E) / _height, rowY = (end.F - start.D - start.F) / _height;
            double row = Length(rowX, rowY), tolerance = Math.Max(row, roundingError);
            return Length(next.A - start.A, next.B - start.B) <= tolerance &&
                Length(next.C + next.E - end.E, next.D + next.F - end.F) <= tolerance &&
                Length(-next.C / strip.Height - rowX, -next.D / strip.Height - rowY) <= Math.Max(row * 0.1D, roundingError / Math.Min(_height, strip.Height));
        }

        internal PdfScanStrips ToResult() {
            double left = Strips.Min(static strip => strip.Placement.X), bottom = Strips.Min(static strip => strip.Placement.Y);
            double right = Strips.Max(static strip => strip.Placement.X + strip.Placement.Width), top = Strips.Max(static strip => strip.Placement.Y + strip.Placement.Height);
            return new PdfScanStrips(Strips.Min(static strip => strip.Order), new PdfVisibleScan(left, bottom, right - left, top - bottom, canPrepare: true, crop: null),
                Strips[0].Width, _height, Strips.ConvertAll(static strip => strip.ImageIndex));
        }
    }
}
