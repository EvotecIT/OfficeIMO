using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOpenDocumentConversionExtensions {
    // Read the authored source rectangle before the PowerPoint ratio getters clamp negative offsets.
    private static int ApplyPowerPointCrop(PowerPointImage picture, byte[] imageBytes, string fileName, OdpImage target) {
        OfficeXmlNode source = picture.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "blipFill")
            .Child(OfficeXmlNamespaces.DrawingML, "srcRect");
        if (source.IsNone || !picture.Id.HasValue) return 0;
        if (!TryReadPowerPointCropEdge(source, "l", out double left) || !TryReadPowerPointCropEdge(source, "t", out double top) ||
            !TryReadPowerPointCropEdge(source, "r", out double right) || !TryReadPowerPointCropEdge(source, "b", out double bottom)) return 1;
        if (left == 0 && top == 0 && right == 0 && bottom == 0) return 0;
        if (!OfficeImageReader.TryIdentifyByContent(imageBytes, fileName, out OfficeImageInfo image)) return 1;
        try {
            target.Crop = OdfImageCropCodec.FromSourceFractions(image, left, top, right, bottom);
            return 0;
        } catch (NotSupportedException) {
            return 1;
        }
    }

    private static bool TryReadPowerPointCropEdge(OfficeXmlNode source, string edge, out double value) {
        string? attribute = source.Attribute(edge);
        value = 0;
        if (attribute == null) return true;
        if (!int.TryParse(attribute, NumberStyles.Integer, CultureInfo.InvariantCulture, out int stored)) return false;
        value = stored / 100000D;
        return true;
    }

    private static int ApplyOdpCrop(OdpImage source, OfficeImageInfo image, PowerPointImage target) {
        try {
            if (!source.Crop.HasValue) return 0;
            OfficeImageSourceCrop crop = OdfImageCropCodec.ToSourceFractions(source.Crop.Value, image);
            // PowerPoint stores thousandths of a percent. Do not write an empty source window after rounding.
            if (Math.Round(crop.Left * 100000D) + Math.Round(crop.Right * 100000D) >= 100000D ||
                Math.Round(crop.Top * 100000D) + Math.Round(crop.Bottom * 100000D) >= 100000D) return 1;
            target.Crop(crop.Left * 100D, crop.Top * 100D, crop.Right * 100D, crop.Bottom * 100D);
            return 0;
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException) {
            return 1;
        }
    }
}
