using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using System.Text;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointEmbeddedObject {
        /// <summary>The picture shown for the object. Older files keep it in the VML drawing of the slide.</summary>
        internal PowerPointImage? PreviewPicture {
            get {
                OfficeXmlNode ole = OleElement, picture = ole.Child(OfficeXmlNamespaces.PresentationML, "pic");
                PowerPointImage? preview = picture.Exists ? new PowerPointImage(OwnerPartRef, picture)
                    : ole.Attribute("spid") is { Length: > 0 } shape ? OwnerSlide?.FindVmlPicture(shape) : null;
                return preview?.HasImage == true ? preview : null;
            }
        }
    }

    public partial class PowerPointSlide {
        private const string VmlDrawingRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "vmlDrawing";
        private Dictionary<string, (PowerPointPartRef Part, OfficeVmlPicture Picture)>? _vmlPictures;

        internal PowerPointImage? FindVmlPicture(string shapeId) {
            if (!(_vmlPictures ??= ReadVmlPictures()).TryGetValue(shapeId, out (PowerPointPartRef Part, OfficeVmlPicture Picture) found)) return null;
            OfficeImageSourceCrop crop = found.Picture.Crop;
            static int Unit(double fraction) => (int)Math.Round(fraction * 100000D);
            byte[] markup = Encoding.UTF8.GetBytes(FormattableString.Invariant($@"<p:pic xmlns:p=""http://schemas.openxmlformats.org/presentationml/2006/main"" xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""><p:blipFill><a:blip r:embed=""{System.Security.SecurityElement.Escape(found.Picture.RelationshipId)}""/><a:srcRect l=""{Unit(crop.Left)}"" t=""{Unit(crop.Top)}"" r=""{Unit(crop.Right)}"" b=""{Unit(crop.Bottom)}""/></p:blipFill><p:spPr/></p:pic>"));
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            return new PowerPointImage(found.Part, new OfficeXmlNode(tree, tree.Root));
        }

        private Dictionary<string, (PowerPointPartRef, OfficeVmlPicture)> ReadVmlPictures() {
            var pictures = new Dictionary<string, (PowerPointPartRef, OfficeVmlPicture)>(StringComparer.Ordinal);
            foreach (PowerPointPartRef part in PartRef.RelatedParts(VmlDrawingRelationship)) {
                byte[] markup;
                try {
                    markup = part.ReadBytes(OfficeVmlPictures.MaximumPartBytes);
                } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
                    continue;
                }
                foreach (KeyValuePair<string, OfficeVmlPicture> picture in OfficeVmlPictures.Read(markup))
                    if (!pictures.ContainsKey(picture.Key)) pictures.Add(picture.Key, (part, picture.Value));
            }
            return pictures;
        }
    }
}
