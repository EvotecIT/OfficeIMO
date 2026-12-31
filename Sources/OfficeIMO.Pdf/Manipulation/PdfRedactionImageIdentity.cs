using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Builds a stable fingerprint of the rendering semantics for an image placement.</summary>
internal static class PdfRedactionImageIdentity {
    private const int MaxDepth = 64;
    private const int MaxNodes = 16384;

    internal static void Append(
        StringBuilder identity,
        PdfImagePlacement placement,
        PdfStream? imageStream,
        Dictionary<int, PdfIndirectObject> objects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        identity.Append(":render:")
            .AppendIdentityNumber(placement.EffectiveOpacity)
            .Append(':').Append((int)placement.EffectiveBlendMode)
            .Append(':').Append(placement.HasUnsupportedBlendMode ? '1' : '0')
            .Append(':').Append(placement.HasUnsupportedPaintState ? '1' : '0')
            .Append(':').Append(placement.HasUnsupportedImagePaintEffect ? '1' : '0')
            .Append(':').Append(placement.HasSoftMask ? '1' : '0')
            .Append(':').Append((int)placement.RenderingIntent)
            .Append(':').Append(placement.HasAuthoredRenderingIntent ? '1' : '0')
            .Append(':').Append(placement.RequireExactProjection ? '1' : '0');
        AppendColor(identity, placement.ImageMaskColor);
        AppendClip(identity, placement.ClipPath);
        AppendEffectiveColorSpace(identity, placement, imageStream, objects, includeEntry);
        AppendFillPattern(identity, placement, objects, includeEntry);

        identity.Append(":stream:");
        if (imageStream is null) {
            identity.Append("none");
            return;
        }

        AppendHashedObjectGraph(identity, imageStream, objects, includeEntry);
    }

    internal static void AppendClip(StringBuilder identity, PdfPageClipPath? clipPath) {
        if (!clipPath.HasValue) {
            identity.Append(":clip:none");
            return;
        }

        PdfPageClipPath clip = clipPath.Value;
        identity.Append(":clip:")
            .AppendIdentityNumber(clip.X).Append(',')
            .AppendIdentityNumber(clip.Y).Append(',')
            .AppendIdentityNumber(clip.Width).Append(',')
            .AppendIdentityNumber(clip.Height).Append(',')
            .Append(clip.IsRectangle ? '1' : '0').Append(',')
            .Append((int)clip.FillRule).Append(',')
            .Append(clip.IsExact ? '1' : '0').Append(',')
            .Append(clip.ContainsTextClipping ? '1' : '0').Append(',')
            .Append(clip.Commands.Count);
        for (int i = 0; i < clip.Commands.Count; i++) {
            OfficePathCommand command = clip.Commands[i];
            identity.Append(';').Append((int)command.Kind).Append(',')
                .AppendIdentityNumber(command.Point.X).Append(',')
                .AppendIdentityNumber(command.Point.Y).Append(',')
                .AppendIdentityNumber(command.ControlPoint1.X).Append(',')
                .AppendIdentityNumber(command.ControlPoint1.Y).Append(',')
                .AppendIdentityNumber(command.ControlPoint2.X).Append(',')
                .AppendIdentityNumber(command.ControlPoint2.Y);
        }
    }

    internal static void AppendObjectGraph(
        StringBuilder identity,
        PdfObject? value,
        Dictionary<int, PdfIndirectObject> objects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        if (value is null) {
            identity.Append("none");
            return;
        }

        AppendHashedObjectGraph(identity, value, objects, includeEntry);
    }

    private static void AppendColor(StringBuilder identity, OfficeColor color) =>
        identity.Append(":mask-color:").Append(color.R).Append(',').Append(color.G).Append(',').Append(color.B).Append(',').Append(color.A);

    private static void AppendHashedObjectGraph(
        StringBuilder identity,
        PdfObject value,
        Dictionary<int, PdfIndirectObject> objects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        using var fingerprint = new PdfObjectGraphFingerprint(
            objects,
            MaxDepth,
            MaxNodes,
            includeDictionaryKey: static key => !string.Equals(key, "Length", StringComparison.Ordinal),
            includeDictionaryEntry: includeEntry);
        fingerprint.AppendRoot(value);
        AppendText(identity, 'H', Convert.ToBase64String(fingerprint.Complete()));
    }

    private static void AppendEffectiveColorSpace(
        StringBuilder identity,
        PdfImagePlacement placement,
        PdfStream? imageStream,
        Dictionary<int, PdfIndirectObject> objects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        if (imageStream is null) return;
        PdfObject? declaration = imageStream.Dictionary.Items.TryGetValue("ColorSpace", out PdfObject? colorSpace)
            ? colorSpace
            : imageStream.Dictionary.Items.TryGetValue("CS", out PdfObject? abbreviatedColorSpace)
                ? abbreviatedColorSpace
                : null;
        if (PdfObjectLookup.ResolveChain(objects, declaration) is not PdfName name || IsBuiltInColorSpace(name.Name)) return;

        PdfDictionary? resources = placement.InlineImageResources ?? placement.EffectiveResources;
        if (!TryGetResource(resources, "ColorSpace", name.Name, objects, out PdfObject? resource)) return;
        identity.Append(":effective-color-space:");
        AppendHashedObjectGraph(identity, resource, objects, includeEntry);
    }

    private static void AppendFillPattern(
        StringBuilder identity,
        PdfImagePlacement placement,
        Dictionary<int, PdfIndirectObject> objects, Func<PdfDictionary, string, bool>? includeEntry = null) {
        if (!placement.FillPattern.HasValue) return;
        PdfPagePatternSelection pattern = placement.FillPattern.Value;
        identity.Append(":fill-pattern:");
        AppendText(identity, 'N', pattern.Name);
        identity.Append(':').Append(pattern.ComponentCount)
            .Append(':').Append((int)pattern.RenderingIntent)
            .Append(':').Append(pattern.BaseColorSpace.HasValue ? (int)pattern.BaseColorSpace.Value.Kind : -1);
        if (pattern.Tint.HasValue) AppendColor(identity, pattern.Tint.Value);
        Matrix2D transform = pattern.PaintTransform;
        identity.Append(':').AppendIdentityNumber(transform.A).Append(',')
            .AppendIdentityNumber(transform.B).Append(',')
            .AppendIdentityNumber(transform.C).Append(',')
            .AppendIdentityNumber(transform.D).Append(',')
            .AppendIdentityNumber(transform.E).Append(',')
            .AppendIdentityNumber(transform.F);

        if (!TryGetResource(placement.EffectiveResources, "Pattern", pattern.Name, objects, out PdfObject? resource)) return;
        AppendHashedObjectGraph(identity, resource, objects, includeEntry);
    }

    private static bool TryGetResource(
        PdfDictionary? resources,
        string category,
        string name,
        Dictionary<int, PdfIndirectObject> objects,
        out PdfObject resource) {
        resource = null!;
        if (resources is null ||
            !resources.Items.TryGetValue(category, out PdfObject? categoryObject) ||
            PdfObjectLookup.ResolveChain(objects, categoryObject) is not PdfDictionary categoryDictionary ||
            !categoryDictionary.Items.TryGetValue(name, out PdfObject? value)) return false;
        resource = value;
        return true;
    }

    private static bool IsBuiltInColorSpace(string name) =>
        name is "DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "Pattern" or "G" or "RGB" or "CMYK" or "I";

    /// <summary>Appends a number so that equal values give equal text. Identities are only compared, so the text need not be readable.</summary>
    internal static StringBuilder AppendIdentityNumber(this StringBuilder identity, double value) =>
        value >= 0D && value < 1E9D && value == (int)value
            ? identity.Append((int)value)
            : identity.Append('#').Append((ulong)BitConverter.DoubleToInt64Bits(value));

    internal static StringBuilder AppendIdentityNumber(this StringBuilder identity, double? value) =>
        value is double number ? identity.AppendIdentityNumber(number) : identity.Append("null");

    private static void AppendText(StringBuilder identity, char prefix, string value) =>
        identity.Append(prefix).Append(value.Length).Append(':').Append(value);

}
