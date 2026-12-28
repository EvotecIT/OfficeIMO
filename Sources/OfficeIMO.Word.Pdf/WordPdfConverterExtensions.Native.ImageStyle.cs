using OfficeIMO.Drawing;
using OfficeIMO.Word.OpenXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Maps DrawingML source-image settings onto the shared PDF image placement contract.</summary>
    private static PdfCore.PdfImageStyle CreateNativeImageStyle(WordImage? image = null,
        WordPdfExportOptions? options = null, string source = "Word image") {
        var style = new PdfCore.PdfImageStyle { ScaleDownToFit = true, Fit = OfficeImageFit.Stretch };
        if (image == null) return style;
        // DrawingML percentages use 100000 for 100%; they are not EMU lengths.
        double left = ((image.CropLeftRatio is double cropRatio2 ? (int?)System.Math.Round(cropRatio2 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000D;
        double top = ((image.CropTopRatio is double cropRatio4 ? (int?)System.Math.Round(cropRatio4 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000D;
        double right = ((image.CropRightRatio is double cropRatio6 ? (int?)System.Math.Round(cropRatio6 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000D;
        double bottom = ((image.CropBottomRatio is double cropRatio8 ? (int?)System.Math.Round(cropRatio8 * 100000D, System.MidpointRounding.AwayFromZero) : null) ?? 0) / 100000D;
        if (image.VmlShapeNode().Child(WordXml.V, "imagedata") is { IsNone: false } legacy) {
            double Crop(string name) => ParseNativeVmlFraction(GetNativeOpenXmlAttribute(legacy, name)) ?? 0D;
            (left, top, right, bottom) = (Crop("cropleft"), Crop("croptop"), Crop("cropright"), Crop("cropbottom"));
        }
        bool outset = left < 0D || top < 0D || right < 0D || bottom < 0D;
        // A side that reaches outside the picture does not undo the crop on the other sides.
        left = Math.Max(0D, left); top = Math.Max(0D, top); right = Math.Max(0D, right); bottom = Math.Max(0D, bottom);
        bool collapsed = left + right >= 1D || top + bottom >= 1D;
        if (!collapsed && (left != 0D || top != 0D || right != 0D || bottom != 0D))
            style.Crop = new global::OfficeIMO.OfficeImageSourceCrop(left, top, right, bottom);
        if ((outset || collapsed) && options != null) {
            AddNativeExportWarning(options, "native-image-crop-approximated", source,
                "Image crop outsets or a collapsed source rectangle are outside the supported crop profile; the source image is fitted to its authored frame.");
        }
        // Word uses a top-left coordinate system; PDF image paint uses bottom-left axes.
        style.Rotation = -(image.Rotation ?? 0);
        style.HorizontalFlip = image.HorizontalFlip ?? false;
        style.VerticalFlip = image.VerticalFlip ?? false;
        style.AltText = string.IsNullOrWhiteSpace(image.AltText) ? null : image.AltText;
        ApplyNativePictureLine(style, image.DrawingNode(), options, source);
        return style;
    }

    /// <summary>Reads the line and the shadow around a DrawingML picture. Word draws the line outside the picture's frame.</summary>
    private static void ApplyNativePictureLine(PdfCore.PdfImageStyle style, OfficeXmlNode drawing, WordPdfExportOptions? options, string source) {
        OfficeXmlNode properties = drawing.IsNone ? default : drawing.Descendants(WordXml.Pic, "spPr").FirstOrDefault();
        if (properties.IsNone) return;
        OfficeXmlNode line = properties.Child(WordXml.A, "ln"), effects = properties.Child(WordXml.A, "effectLst");
        bool lined = line.Exists && line.Elements().Any(child => child.LocalName.EndsWith("Fill", StringComparison.Ordinal) && !child.Is(WordXml.A, "noFill"));
        if (!lined && effects.IsNone) return;
        IReadOnlyDictionary<string, OfficeColor> themeColors = GetNativeDrawingThemeColors(properties);
        OfficeColor color = default;
        if (lined && TryGetNativeDrawingSolidFillColor(line, out color, themeColors) && color.A > 0) {
            // Every width up to that of the widest line Word sets, and at least a hairline.
            double width = Math.Min(1584D, Math.Max(NativePictureHairline, line.Int64Attr("w") is long value ? value / 12700D : DefaultNativeOutlineWidth));
            style.Outline = new PdfCore.PdfImageOutline(OfficeColor.FromRgb(color.R, color.G, color.B), width,
                MapNativeDrawingPresetDash(line), line.Child(WordXml.A, "miter").Exists);
        }
        if (lined && options != null && (style.Outline == null || color.A < 255 || line.Child(WordXml.A, "custDash").Exists || line.Attr("cmpd") is not (null or "sng")))
            AddNativeExportWarning(options, "native-image-outline-approximated", source,
                style.Outline == null ? "The line around the picture is not a single colour and was left out."
                    : "The line around the picture is drawn as one solid, opaque line.");
        var frame = OfficeShape.Rectangle(1D, 1D);
        ApplyNativeDrawingShadow(frame, properties, themeColors);
        style.Shadow = frame.Shadow;
        style.ShadowNeedsOpaquePicture = true;
    }

    private const double NativePictureHairline = .14D;
}
