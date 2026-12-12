using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>A record supplies a canonical Base64 bitmap or null. No file or URL resolution.</summary>
internal sealed class CrystalRecordPicture(ReportRectangle rectangle, string field, int widthTwips, int heightTwips,
    CrystalPrintResources.PictureAllowance allowance) : ReportItem(rectangle) {
    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (scope.CurrentRecordField(field) is not { } value) yield break;
        // Keep the accepted page image payload within one Excel text cell.
        int maxBytes = allowance.Bytes;
        if (value is not string encoded || encoded.Length is 0 or > 32767 || encoded.Length % 4 != 0
            || encoded.Length / 4 * 3 - 2 > maxBytes) throw InvalidPicture();
        scope.SpendWork(encoded.Length);
        byte[] bytes;
        try {
            bytes = Convert.FromBase64String(encoded);
        } catch (FormatException) {
            throw InvalidPicture();
        }
        if (bytes.Length > maxBytes || Convert.ToBase64String(bytes) != encoded
            || !OfficeImageReader.TryIdentifyByContent(bytes, null, cancellationToken, out var info)
            || info.Format != OfficeImageFormat.Bmp || info.Width < 1 || info.Height < 1
            || !Matches(widthTwips, info.Width, info.DpiX) || !Matches(heightTwips, info.Height, info.DpiY)) throw InvalidPicture();
        long pixels = (long)info.Width * info.Height;
        if (pixels > (maxBytes - bytes.Length) / 4
            || !scope.TrySpendPicture(bytes.Length + pixels * 4, pixels, maxBytes, allowance.Pixels)) throw InvalidPicture();
        scope.SpendWork(pixels);
        if (!OfficeBmpReader.TryDecode(bytes, cancellationToken, out _)) throw InvalidPicture();
        var image = new ReportImageItem(Rectangle, bytes);
        foreach (var band in image.Measure(scope, availableWidth, availableBandHeight, cancellationToken)) yield return band;
    }

    private static bool Matches(int twips, int pixels, double dpi) =>
        dpi > 0 && Math.Abs(twips - pixels * 1440d / dpi) <= 1;

    private ReportException InvalidPicture() => new("CRYSTAL_RECORD_PICTURE", field,
        "Expected a bounded Base64 BMP matching the report picture dimensions, or null.");
}
