using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointImage {
        internal const string SvgBlipNamespace = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
        private OfficeXmlNode PictureBlipFill => XmlElement.Child(OfficeXmlNamespaces.PresentationML, "blipFill");
        private OfficeXmlNode ImageBlip => PictureBlipFill.Child(OfficeXmlNamespaces.DrawingML, "blip");

        internal bool HasImage => !GetImagePartRef().IsNone;

        /// <summary>Returns a copy of the embedded image bytes; for an SVG picture, the SVG source.</summary>
        public byte[] ToBytes() => GetImageBytes(maximumBytes: null);

        /// <summary>Opens a read-only stream over a copy of the embedded image bytes.</summary>
        public Stream OpenRead() => new MemoryStream(ToBytes(), writable: false);

        /// <summary>Gets the size of the image payload in bytes.</summary>
        public long Length => ToBytes().LongLength;

        /// <summary>Returns the raster fallback of an SVG picture, for renderers that cannot draw its SVG.</summary>
        internal bool TryGetRasterFallback(Func<PowerPointPartRef, byte[]> read, out byte[] bytes) {
            PowerPointPartRef fallback = GetSvgRelationshipId() == null ? default : GetFallbackImagePartRef();
            bytes = fallback.IsNone ? Array.Empty<byte>() : read(fallback);
            return bytes.Length > 0;
        }

        /// <summary>Returns a bounded snapshot of the embedded image bytes.</summary>
        internal byte[] GetImageBytes(int? maximumBytes) => GetImageBytes(part => part.ReadBytes(maximumBytes));

        internal byte[] GetImageBytes(Func<PowerPointPartRef, byte[]> read) {
            PowerPointPartRef image = GetImagePartRef();
            if (image.IsNone) throw new InvalidOperationException("Picture has no embedded image part.");
            return read(image);
        }

        // A picture with an SVG source draws that source. Its ordinary blip is the raster fallback.
        internal PowerPointPartRef GetImagePartRef() {
            PowerPointPartRef svg = ResolveImagePart(GetSvgRelationshipId());
            return svg.IsNone ? GetFallbackImagePartRef() : svg;
        }

        private PowerPointPartRef GetFallbackImagePartRef() =>
            ResolveImagePart(ImageBlip.Attribute(OfficeXmlNamespaces.Relationships, "embed"));

        private string? GetSvgRelationshipId() {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            foreach (OfficeXmlNode extension in ImageBlip.Child(drawing, "extLst").Children(drawing, "ext")) {
                string? id = extension.Child(SvgBlipNamespace, "svgBlip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
                if (!string.IsNullOrEmpty(id)) return id;
            }
            return null;
        }

        private PowerPointPartRef ResolveImagePart(string? relationshipId) =>
            relationshipId != null && OwnerPartRef.TryGetRelationship(relationshipId, out PowerPointRelationship relationship)
                && OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type) == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image"
                ? relationship.TargetPart : default;
    }
}
