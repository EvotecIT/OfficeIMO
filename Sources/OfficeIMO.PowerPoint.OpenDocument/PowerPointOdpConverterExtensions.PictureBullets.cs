using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    /// <summary>A picture in front of a paragraph, as tall as the label is large.</summary>
    private sealed record OdpListPicture(string Path, double Width, double Height);

    private static OdpListPicture? StorePictureBullet(PowerPointEffectiveParagraphStyle style, PowerPointParagraph paragraph, double fontSize, PowerPointToOdpTextConversionState state) {
        OfficeXmlNode picture = style.PictureBullet;
        if (picture.IsNone || picture.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "embed") is not { Length: > 0 } id) return null;
        // The picture belongs to the part that chose it, which can be the layout or the master.
        PowerPointPartRef layout = state.Slide.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
        PowerPointPartRef owner = new[] { paragraph.OwnerPartRef, state.Slide, layout, layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType) }
            .FirstOrDefault(part => !part.IsNone && ReferenceEquals(part.Root.Tree, picture.Tree));
        if (owner.IsNone || !owner.TryGetRelationship(id, out PowerPointRelationship relationship) || relationship.TargetPart.IsNone) return null;
        try {
            byte[] bytes = relationship.TargetPart.ReadBytes();
            string name = FileNameForContentType(relationship.TargetPart.ContentType);
            if (!state.Document.ImageChecks.TryResolveFileName(bytes, name, out string storedName) ||
                !OfficeImageReader.TryIdentifyByContent(bytes, storedName, out OfficeImageInfo info)) return null;
            double height = style.BulletFontSize(fontSize), width = info.Width > 0 && info.Height > 0 ? height * info.Width / info.Height : height;
            return new OdpListPicture(OdfImageStore.Add(state.Document, bytes, storedName), width, height);
        } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or ArgumentException) { return null; }
    }

    /// <summary>Puts the picture of an image list in front of a paragraph, or returns false when it cannot be used.</summary>
    private static bool TryApplyOdpPictureBullet(OdpDocument source, XElement level, double fontSize, PowerPointParagraph target, Dictionary<string, string> stored) {
        string href = ((string?)level.Attribute(OdfNamespaces.XLink + "href") ?? string.Empty).Trim();
        string path = href.StartsWith("./", StringComparison.Ordinal) ? href.Substring(2) : href;
        string? inline = (string?)level.Element(OdfNamespaces.Office + "binary-data");
        string key = target.OwnerPartRef.Name + "|" + (inline ?? path);
        try {
            if (!stored.TryGetValue(key, out string? id)) {
                byte[] bytes;
                if (inline != null) bytes = Convert.FromBase64String(inline);
                else if (path.Length > 0 && source.Package.ContainsEntry(path)) bytes = source.GetPackageEntryBytes(path);
                else return false;
                if (!OfficeImageReader.TryIdentifyByContent(bytes, path, out OfficeImageInfo info)) return false;
                using var stream = new MemoryStream(bytes, writable: false);
                string extension = FileNameForContentType(PowerPointImageContentTypes.For(info.Format)).Substring("image".Length);
                stored[key] = id = PowerPointSlide.AddImagePayload(target.OwnerPartRef, stream, info.Format, extension);
            }
            target.SetPictureBullet(id);
        } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or ArgumentException or FormatException or InvalidDataException) { return false; }
        if (fontSize > 0D && OdfLength.ParseOfficeLength((string?)level.Element(OdfNamespaces.Style + "list-level-properties")?.Attribute(OdfNamespaces.Fo + "height"))?.ToPoints() is > 0D and double height &&
            (int)Math.Round(height / fontSize * 100D) is var percent && percent != 100) target.BulletSizePercent = Math.Min(400, Math.Max(25, percent));
        return true;
    }

    private static XElement CreateOdpPictureLevel(OdpListPicture picture, int level, double width) => new(OdfNamespaces.Text + "list-level-style-image",
        new XAttribute(OdfNamespaces.Text + "level", level.ToString(CultureInfo.InvariantCulture)), new XAttribute(OdfNamespaces.XLink + "href", picture.Path),
        new XAttribute(OdfNamespaces.XLink + "type", "simple"), new XAttribute(OdfNamespaces.XLink + "show", "embed"), new XAttribute(OdfNamespaces.XLink + "actuate", "onLoad"),
        new XElement(OdfNamespaces.Style + "list-level-properties",
            new XAttribute(OdfNamespaces.Text + "space-before", "0pt"),
            new XAttribute(OdfNamespaces.Text + "min-label-width", OdfLength.From(OfficeLength.Points(width)).ToString()!),
            new XAttribute(OdfNamespaces.Style + "vertical-pos", "middle"), new XAttribute(OdfNamespaces.Style + "vertical-rel", "line"),
            new XAttribute(OdfNamespaces.Fo + "width", OdfLength.From(OfficeLength.Points(picture.Width)).ToString()!),
            new XAttribute(OdfNamespaces.Fo + "height", OdfLength.From(OfficeLength.Points(picture.Height)).ToString()!)));
}
