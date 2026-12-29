using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using System.Text;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointEmbeddedObject {
        /// <summary>A document icon with the kind of the content, in the shape of the frame.</summary>
        internal static byte[] CreateDefaultPreview(string progId, long width, long height) {
            // The longer side has 240 points; the drawing is stretched to the frame.
            double longest = Math.Max(width, height), pageWidth = Math.Max(24D, 240D * width / longest), pageHeight = Math.Max(24D, 240D * height / longest);
            OfficeColor gray = OfficeColor.Parse("7F7F7F");
            var drawing = new OfficeDrawing(pageWidth, pageHeight);
            OfficeShape frame = OfficeShape.Rectangle(pageWidth - 1D, pageHeight - 1D);
            (frame.FillColor, frame.StrokeColor, frame.StrokeWidth) = (OfficeColor.White, OfficeColor.Parse("BFBFBF"), 1D);
            drawing.AddShape(frame, 0.5D, 0.5D);
            double icon = Math.Min(pageWidth / 2D, pageHeight * 0.45D), text = Math.Min(16D, pageHeight * 0.12D), left = (pageWidth - icon * 0.75D) / 2D, top = (pageHeight - icon - text * 1.8D) / 2D;
            OfficeShape page = OfficeShape.Polygon(new OfficePoint(0D, 0D), new OfficePoint(icon * 0.5D, 0D), new OfficePoint(icon * 0.75D, icon * 0.25D),
                new OfficePoint(icon * 0.75D, icon), new OfficePoint(0D, icon));
            (page.FillColor, page.StrokeColor, page.StrokeWidth) = (OfficeColor.Parse("F2F2F2"), gray, 1.5D);
            drawing.AddShape(page, left, top);
            for (int line = 0; line < 3; line++) {
                OfficeShape rule = OfficeShape.Rectangle(icon * 0.45D, icon * 0.05D);
                rule.FillColor = gray;
                drawing.AddShape(rule, left + icon * 0.15D, top + icon * (0.42D + line * 0.17D));
            }
            drawing.AddText(ContentName(progId), 4D, top + icon + text * 0.5D, pageWidth - 8D, text * 1.3D, new OfficeFontInfo("Arial", text), OfficeColor.Parse("404040"),
                OfficeAlignment.Center, shrinkToFit: true);
            return OfficeDrawingRasterRenderer.ToPng(drawing, 2D);
        }

        private static string ContentName(string progId) => progId.Split('.')[0].ToUpperInvariant() switch {
            "EXCEL" => "Excel workbook",
            "WORD" => "Word document",
            "POWERPOINT" => "PowerPoint presentation",
            "VISIO" => "Visio drawing",
            "ACROEXCH" => "PDF document",
            "PACKAGE" => "File",
            _ => progId
        };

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
