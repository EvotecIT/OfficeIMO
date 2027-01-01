using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingSvgExporter {
    /// <summary>Writes an image that the drawing shows many times. Its bytes are stored at its first use, and the later ones refer to them.</summary>
    private static void AppendRepeatedImage(StringBuilder sb, OfficeDrawingImage image, IOfficeRasterImageCodec? imageCodec, string idPrefix,
        SvgTilingExpansionBudget shared, CancellationToken cancellationToken) {
        if (image.Opacity == 0D) return;
        if (!shared.Images.TryGetValue((image.EncodedBytes, image.Interpolate), out string? id)) {
            id = idPrefix + "officeimo-image-" + (shared.Images.Count + 1).ToString(CultureInfo.InvariantCulture);
            shared.Images.Add((image.EncodedBytes, image.Interpolate), id);
            sb.Append("<defs><g").AppendAttribute("id", id).Append('>');
            AppendImage(sb, new OfficeDrawingImage(image.EncodedBytes, image.ContentType, new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 1D, 1D)), null, 1D,
                image.Interpolate, useDataSnapshot: true), null, imageCodec, shared.Payloads, cancellationToken);
            sb.Append("</g></defs>");
        }
        OfficeImageProjection place = image.Projection;
        sb.Append("<use").AppendAttribute("href", "#" + id);
        if (image.Opacity < 1D) sb.AppendNumberAttribute("opacity", image.Opacity);
        sb.Append(BuildMatrixTransformAttribute(new OfficeTransform(place.Width, 0D, 0D, place.Height, place.X, place.Y), 0D, 0D)).Append("/>");
    }

    /// <summary>Compares images by the array that holds their bytes.</summary>
    private sealed class RepeatedImageComparer : IEqualityComparer<(byte[] Bytes, bool Interpolate)> {
        public bool Equals((byte[] Bytes, bool Interpolate) x, (byte[] Bytes, bool Interpolate) y) => ReferenceEquals(x.Bytes, y.Bytes) && x.Interpolate == y.Interpolate;
        public int GetHashCode((byte[] Bytes, bool Interpolate) obj) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj.Bytes) * 2 + (obj.Interpolate ? 1 : 0);
    }
}
