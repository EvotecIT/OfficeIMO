using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>What the page shows of an image whose text is recognized, with its bounds in page user space.</summary>
internal readonly struct PdfVisibleScan(double x, double y, double width, double height, bool canPrepare, PdfImagePlacementCrop? crop) {
    internal double X { get; } = x;

    internal double Y { get; } = y;

    internal double Width { get; } = width;

    internal double Height { get; } = height;

    /// <summary>False when the page hides a part of the image that cannot be cut off.</summary>
    internal bool CanPrepare { get; } = canPrepare;

    /// <summary>The visible part of the image, or null when no hidden part could hold text.</summary>
    internal PdfImagePlacementCrop? Crop { get; } = crop;
}

internal static partial class PdfImagePlacementImportPolicy {
    /// <summary>
    /// Finds what the page shows of its images whose text is recognized, in the order of the placements. Parts of one image
    /// that together show a rectangle of it are joined, so a scan painted in strips is one scan again. Pixels that no part
    /// shows are never included.
    /// </summary>
    internal static List<(int ImageIndex, PdfVisibleScan Visible)> ResolveVisibleScans(PdfLogicalPage page,
        IEnumerable<(int ImageIndex, PdfImagePlacement Placement)> placements, CancellationToken cancellationToken) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(placements, nameof(placements));
        var scans = new List<(int Order, int ImageIndex, PdfVisibleScan Visible)>();
        var whole = new HashSet<int>();
        // Only parts painted with the same matrix lie next to each other on the page as they do in the image.
        var groups = new Dictionary<(int, double, double, double, double, double, double), (PdfImagePlacement Placement, List<ScanPart> Parts)>();
        int order = 0;
        foreach ((int imageIndex, PdfImagePlacement placement) in placements) {
            cancellationToken.ThrowIfCancellationRequested();
            order++;
            if (whole.Contains(imageIndex) || ResolveVisibleScan(page, placement) is not PdfVisibleScan visible) continue;
            if (visible.Crop is not PdfImagePlacementCrop crop) {
                scans.Add((order, imageIndex, visible));
                if (visible.CanPrepare) whole.Add(imageIndex);
                continue;
            }
            var key = (imageIndex, Math.Round(placement.A, 3), Math.Round(placement.B, 3), Math.Round(placement.C, 3),
                Math.Round(placement.D, 3), Math.Round(placement.E, 3), Math.Round(placement.F, 3));
            if (!groups.TryGetValue(key, out (PdfImagePlacement Placement, List<ScanPart> Parts) group)) groups.Add(key, group = (placement, new List<ScanPart>()));
            PdfLogicalImage image = page.Images[imageIndex];
            group.Parts.Add(new ScanPart(order,
                crop.SourceLeft * image.Width, crop.SourceTop * image.Height,
                (1D - crop.SourceRight) * image.Width, (1D - crop.SourceBottom) * image.Height,
                visible.X, visible.Y, visible.X + visible.Width, visible.Y + visible.Height));
        }

        // The same pixels painted at another place add no text.
        var seen = new HashSet<(int, int, int, int, int)>();
        foreach (KeyValuePair<(int, double, double, double, double, double, double), (PdfImagePlacement Placement, List<ScanPart> Parts)> group in groups) {
            cancellationToken.ThrowIfCancellationRequested();
            int imageIndex = group.Key.Item1;
            if (whole.Contains(imageIndex)) continue;
            PdfLogicalImage image = page.Images[imageIndex];
            PdfImagePlacement placement = group.Value.Placement;
            List<ScanPart> parts = JoinParts(group.Value.Parts);
            int before = scans.Count;
            foreach (ScanPart part in parts) {
                double width = part.X2 - part.X1, height = part.Y2 - part.Y1;
                var crop = new PdfImagePlacementCrop(part.X1, part.Y1, width, height,
                    sourceLeft: part.Left / image.Width, sourceTop: part.Top / image.Height,
                    sourceRight: 1D - part.Right / image.Width, sourceBottom: 1D - part.Bottom / image.Height);
                int left = ToPixels(crop.SourceLeft, image.Width), top = ToPixels(crop.SourceTop, image.Height);
                int right = ToPixels(crop.SourceRight, image.Width), bottom = ToPixels(crop.SourceBottom, image.Height);
                if (left + top + right + bottom == 0 || IsNearlyWhole(page, placement, part.X1, part.Y1, part.X2, part.Y2)) {
                    whole.Add(imageIndex);
                    scans.Add((part.Order, imageIndex, new PdfVisibleScan(placement.X, placement.Y, placement.Width, placement.Height, canPrepare: true, crop: null)));
                    break;
                }
                if (left + right >= image.Width || top + bottom >= image.Height) continue;
                if (seen.Add((imageIndex, left, top, right, bottom)))
                    scans.Add((part.Order, imageIndex, new PdfVisibleScan(part.X1, part.Y1, width, height, canPrepare: true, crop)));
                else before = -1;
            }
            // Everything visible is thinner than one pixel.
            if (scans.Count == before) {
                ScanPart part = parts[0];
                scans.Add((part.Order, imageIndex, new PdfVisibleScan(part.X1, part.Y1, part.X2 - part.X1, part.Y2 - part.Y1, canPrepare: false, crop: null)));
            }
        }
        scans.RemoveAll(scan => whole.Contains(scan.ImageIndex) && !(scan.Visible.CanPrepare && scan.Visible.Crop is null));
        scans.Sort(static (first, second) => first.Order.CompareTo(second.Order));
        return scans.ConvertAll(static scan => (scan.ImageIndex, scan.Visible));
    }

    /// <summary>
    /// Joins parts that touch or overlap along a whole shared edge until nothing changes, in columns and in rows, and drops
    /// parts that lie inside another one. Sorting keeps this fast for thousands of parts.
    /// </summary>
    private static List<ScanPart> JoinParts(List<ScanPart> parts) {
        const int maximumRounds = 8, maximumCompared = 64;
        int count;
        int round = 0;
        do {
            count = parts.Count;
            parts = JoinNeighbours(parts, columns: true);
            parts = JoinNeighbours(parts, columns: false);
        } while (parts.Count < count && ++round < maximumRounds);
        if (parts.Count > maximumCompared) return parts;

        parts.Sort(static (a, b) => b.Area.CompareTo(a.Area));
        var kept = new List<ScanPart>();
        foreach (ScanPart part in parts) {
            if (!kept.Exists(other => other.Left <= part.Left + JoinTolerance && other.Top <= part.Top + JoinTolerance &&
                other.Right >= part.Right - JoinTolerance && other.Bottom >= part.Bottom - JoinTolerance)) kept.Add(part);
        }
        return kept;
    }

    /// <summary>Rounded clip coordinates leave gaps of a fraction of an image pixel between parts that touch.</summary>
    private const double JoinTolerance = 0.25D;

    /// <summary>Limits such a gap for thin parts, so that hairlines do not add up to an image that the page hardly shows.</summary>
    private const double MaximumGapShare = 0.1D;

    private static List<ScanPart> JoinNeighbours(List<ScanPart> parts, bool columns) {
        // Low and high are the edges that the parts must share, start and end the ones where they are joined.
        var sorted = parts.ConvertAll(part => columns
            ? (Low: part.Left, High: part.Right, Start: part.Top, End: part.Bottom, Part: part)
            : (Low: part.Top, High: part.Bottom, Start: part.Left, End: part.Right, Part: part));
        sorted.Sort(static (a, b) => {
            int order = Math.Round(a.Low / JoinTolerance).CompareTo(Math.Round(b.Low / JoinTolerance));
            if (order == 0) order = Math.Round(a.High / JoinTolerance).CompareTo(Math.Round(b.High / JoinTolerance));
            return order != 0 ? order : a.Start.CompareTo(b.Start);
        });
        var result = new List<ScanPart>();
        for (int index = 0; index < sorted.Count;) {
            (double low, double high, double start, double end, ScanPart joined) = sorted[index++];
            for (; index < sorted.Count; index++) {
                (double nextLow, double nextHigh, double nextStart, double nextEnd, ScanPart next) = sorted[index];
                double edgeTolerance = Tolerance(nextHigh - nextLow);
                if (Math.Abs(nextLow - low) > edgeTolerance || Math.Abs(nextHigh - high) > edgeTolerance ||
                    nextStart > end + Tolerance(nextEnd - nextStart) || start > nextEnd + Tolerance(nextEnd - nextStart)) break;
                joined = joined.Union(next);
                // Parts whose shared edges differ by a fraction of a pixel are not sorted by their start.
                start = Math.Min(start, nextStart);
                end = Math.Max(end, nextEnd);
            }
            result.Add(joined);
        }
        return result;
    }

    private static double Tolerance(double extent) => Math.Min(JoinTolerance, extent * MaximumGapShare);

    /// <summary>
    /// Whether a matrix value that is close to zero still moves the far edge of the image noticeably. Its size alone does
    /// not tell, because a page can use a large unit.
    /// </summary>
    private static bool IsSlanted(double slant, double extent) => Math.Abs(slant) > Math.Abs(extent) * 0.001D;

    private static bool IsNearlyWhole(PdfLogicalPage page, PdfImagePlacement placement, double left, double bottom, double right, double top) {
        double thinEdge = 2D / (page.UserUnit ?? 1D);
        return left - placement.X < thinEdge && placement.X + placement.Width - right < thinEdge &&
            bottom - placement.Y < thinEdge && placement.Y + placement.Height - top < thinEdge;
    }

    /// <summary>
    /// Finds what the clip and the page box leave visible of an image whose text is recognized, or null when that is
    /// nothing. Images that are mirrored or turned by a right angle can be cut; edges too thin to hold text stay.
    /// </summary>
    private static PdfVisibleScan? ResolveVisibleScan(PdfLogicalPage page, PdfImagePlacement placement) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(placement, nameof(placement));
        if (placement.IsHiddenOptionalContent || placement.EffectiveOpacity <= 0D) return null;

        PdfPageBox? box = page.Geometry.EffectiveBox;
        double left = Math.Max(placement.X, box?.Left ?? 0D);
        double bottom = Math.Max(placement.Y, box?.Bottom ?? 0D);
        double right = Math.Min(placement.X + placement.Width, box?.Right ?? page.Width);
        double top = Math.Min(placement.Y + placement.Height, box?.Top ?? page.Height);
        PdfImageClipInfo? clip = placement.Clip;
        if (clip != null) {
            double clipTop = page.Height - clip.Y;
            left = Math.Max(left, clip.X);
            bottom = Math.Max(bottom, clipTop - clip.Height);
            right = Math.Min(right, clip.X + clip.Width);
            top = Math.Min(top, clipTop);
        }
        if (!(right > left && top > bottom)) return null;
        // A soft mask can hide any part of the image, which its own pixels do not tell.
        if (placement.HasSoftMask || clip != null && (!clip.IsExact || !clip.IsRectangle || clip.ContainsTextClipping)) {
            return new PdfVisibleScan(left, bottom, right - left, top - bottom, canPrepare: false, crop: null);
        }
        if (IsNearlyWhole(page, placement, left, bottom, right, top)) {
            return new PdfVisibleScan(placement.X, placement.Y, placement.Width, placement.Height, canPrepare: true, crop: null);
        }

        // The image fills the unit square of its matrix, with its first row at the top.
        double u1, u2, v1, v2;
        if (placement.IsAxisAligned && !IsSlanted(placement.B, placement.D) && !IsSlanted(placement.C, placement.A)) {
            (u1, u2) = ((left - placement.E) / placement.A, (right - placement.E) / placement.A);
            (v1, v2) = ((bottom - placement.F) / placement.D, (top - placement.F) / placement.D);
        } else if (Math.Abs(placement.A) <= GeometryTolerance && Math.Abs(placement.D) <= GeometryTolerance &&
            !IsSlanted(placement.A, placement.C) && !IsSlanted(placement.D, placement.B)) {
            (u1, u2) = ((bottom - placement.F) / placement.B, (top - placement.F) / placement.B);
            (v1, v2) = ((left - placement.E) / placement.C, (right - placement.E) / placement.C);
        } else {
            return new PdfVisibleScan(left, bottom, right - left, top - bottom, canPrepare: false, crop: null);
        }
        return new PdfVisibleScan(left, bottom, right - left, top - bottom, canPrepare: true, new PdfImagePlacementCrop(
            left, bottom, right - left, top - bottom,
            sourceLeft: Math.Min(u1, u2), sourceTop: 1D - Math.Max(v1, v2),
            sourceRight: 1D - Math.Max(u1, u2), sourceBottom: Math.Min(v1, v2)));
    }

    /// <summary>The image pixels that a placement shows, with their bounds in page user space.</summary>
    private readonly struct ScanPart(int order, double left, double top, double right, double bottom, double x1, double y1, double x2, double y2) {
        internal int Order { get; } = order;
        internal double Left { get; } = left;
        internal double Top { get; } = top;
        internal double Right { get; } = right;
        internal double Bottom { get; } = bottom;
        internal double X1 { get; } = x1;
        internal double Y1 { get; } = y1;
        internal double X2 { get; } = x2;
        internal double Y2 { get; } = y2;
        internal double Area => (Right - Left) * (Bottom - Top);

        internal ScanPart Union(ScanPart other) => new(Math.Min(Order, other.Order),
            Math.Min(Left, other.Left), Math.Min(Top, other.Top), Math.Max(Right, other.Right), Math.Max(Bottom, other.Bottom),
            Math.Min(X1, other.X1), Math.Min(Y1, other.Y1), Math.Max(X2, other.X2), Math.Max(Y2, other.Y2));
    }
}
