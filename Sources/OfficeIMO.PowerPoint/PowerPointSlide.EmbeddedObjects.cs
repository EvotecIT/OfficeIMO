using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const string OleGraphicDataUri =
            "http://schemas.openxmlformats.org/presentationml/2006/ole";

        /// <summary>Adds an embedded OLE compound storage to the slide.</summary>
        public PowerPointEmbeddedObject AddEmbeddedObject(Stream storage, string progId,
            OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null,
            string contentType = PowerPointEmbeddedObject.DefaultContentType) {
            long nativeLeft = (left ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeTop = (top ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeWidth = (width ?? OfficeLength.Emus(2743200L)).ToEmus();
            long nativeHeight = (height ?? OfficeLength.Emus(1828800L)).ToEmus();
            ArgumentNullException.ThrowIfNull(storage);
            if (!storage.CanRead) {
                throw new ArgumentException(
                    "OLE storage stream must be readable.", nameof(storage));
            }
            if (string.IsNullOrWhiteSpace(progId)) {
                throw new ArgumentException(
                    "An OLE ProgID is required.", nameof(progId));
            }
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeWidth, nameof(width));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeHeight, nameof(height));
            if (string.IsNullOrWhiteSpace(contentType)) {
                throw new ArgumentException(
                    "An embedded-part content type is required.",
                    nameof(contentType));
            }
            ValidateOleContentType(contentType);

            byte[] storageBytes = ReadOleStorage(storage);
            if (!PowerPointEmbeddedObject.TryValidateStorage(storageBytes,
                    out string? reason)) {
                throw new InvalidDataException(reason
                    ?? "The embedded object is not an OLE compound storage.");
            }

            uint shapeId = AllocateShapeIds(2);
            PowerPointPartRef owner = PartRef;
            string relationshipId = owner.Document?.TryAddPackageOlePart(owner.Name, contentType, storageBytes)
                ?? throw new InvalidOperationException("The OLE object could not be added to the slide.");
            return AppendOleFrame(shapeId, relationshipId, progId, null, nativeLeft, nativeTop, nativeWidth, nativeHeight);
        }

        /// <summary>Adds a linked OLE object while retaining the external payload URI.</summary>
        public PowerPointEmbeddedObject AddLinkedObject(Uri source, string progId,
            bool autoUpdate = false, OfficeLength? left = null, OfficeLength? top = null,
            OfficeLength? width = null, OfficeLength? height = null) {
            long nativeLeft = (left ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeTop = (top ?? OfficeLength.Emus(0L)).ToEmus();
            long nativeWidth = (width ?? OfficeLength.Emus(2743200L)).ToEmus();
            long nativeHeight = (height ?? OfficeLength.Emus(1828800L)).ToEmus();
            ArgumentNullException.ThrowIfNull(source);
            if (!source.IsAbsoluteUri) throw new ArgumentException("A linked OLE URI must be absolute.", nameof(source));
            ArgumentException.ThrowIfNullOrWhiteSpace(progId);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeWidth, nameof(width));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeHeight, nameof(height));

            uint shapeId = AllocateShapeIds(2);
            PowerPointPartRef owner = PartRef;
            string relationshipId = owner.Document?.TryAddPackageOleLink(owner.Name, source)
                ?? throw new InvalidOperationException("The linked OLE object could not be added to the slide.");
            PowerPointEmbeddedObject linked = AppendOleFrame(shapeId, relationshipId, progId, autoUpdate, nativeLeft, nativeTop, nativeWidth, nativeHeight);
            linked.AuthoredLinkTarget = source;
            return linked;
        }

        private static void ValidateOleContentType(string contentType) {
            try {
                if (!HasSimpleMediaContentType(contentType)) _ = new System.Net.Mime.ContentType(contentType);
            } catch (FormatException exception) {
                throw new ArgumentException("ContentType string is not valid. Expected format is type/subtype.", nameof(contentType), exception);
            }
        }

        private PowerPointEmbeddedObject AppendOleFrame(uint shapeId, string relationshipId, string progId, bool? autoUpdate,
            long left, long top, long width, long height) {
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            PowerPointPartRef part = PartRef;
            OfficeXmlNode tree = EnsureCommonSlideData(part).GetOrAddChild(p, "spTree", PCommonSlideDataView.Order);
            OfficeXmlNode frame = tree.CreateElement(p, "graphicFrame");
            string name = GenerateUniqueName(autoUpdate.HasValue ? "Linked Object" : "Object");

            OfficeXmlNode nonVisual = AppendOleChild(frame, p, "nvGraphicFramePr");
            SetOleDrawingProperties(AppendOleChild(nonVisual, p, "cNvPr"), shapeId, name);
            AppendOleChild(nonVisual, p, "cNvGraphicFramePr");
            AppendOleChild(nonVisual, p, "nvPr");
            WriteOleTransform(AppendOleChild(frame, p, "xfrm"), left, top, width, height);

            OfficeXmlNode data = AppendOleChild(AppendOleChild(frame, a, "graphic"), a, "graphicData");
            data.SetAttribute("uri", OleGraphicDataUri);
            OfficeXmlNode ole = AppendOleChild(data, p, "oleObj");
            // No spid: PowerPoint refuses a spid that names no shape in a VML legacy drawing.
            ole.SetAttribute("name", name);
            ole.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
            ole.SetAttribute("progId", progId);
            ole.SetInt32Attribute("imgW", (int)Math.Min(width, int.MaxValue));
            ole.SetInt32Attribute("imgH", (int)Math.Min(height, int.MaxValue));
            if (autoUpdate.HasValue) {
                AppendOleChild(ole, p, "link").SetBooleanAttribute("updateAutomatic", autoUpdate.Value);
            } else {
                AppendOleChild(ole, p, "embed").SetAttribute("followColorScheme", "none");
            }

            AppendOlePicture(ole, shapeId + 1U, name, left, top, width, height);
            frame = tree.InsertBefore(frame, FindTerminalPresentationExtension(tree));
            part.MarkEdited();
            var added = TrackShape((PowerPointEmbeddedObject)WrapSlideShape(frame, part)!);
            // PowerPoint shows an empty frame until the object is opened, so it gets a picture that names the content.
            added.SetPreview(PowerPointEmbeddedObject.CreateDefaultPreview(progId, width, height), PowerPointImageContentTypes.For(OfficeImageFormat.Png), ".png");
            return added;
        }

        /// <summary>Adds the picture element of an object, without an image yet.</summary>
        internal static OfficeXmlNode AppendOlePicture(OfficeXmlNode ole, uint shapeId, string name, long left, long top, long width, long height) {
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode picture = AppendOleChild(ole, p, "pic");
            OfficeXmlNode pictureNonVisual = AppendOleChild(picture, p, "nvPicPr");
            SetOleDrawingProperties(AppendOleChild(pictureNonVisual, p, "cNvPr"), shapeId, name);
            OfficeXmlNode drawingProperties = AppendOleChild(pictureNonVisual, p, "cNvPicPr");
            AppendOleChild(drawingProperties, a, "picLocks").SetBooleanAttribute("noChangeAspect", true);
            AppendOleChild(pictureNonVisual, p, "nvPr");
            AppendOleChild(picture, p, "blipFill");
            OfficeXmlNode properties = AppendOleChild(picture, p, "spPr");
            WriteOleTransform(AppendOleChild(properties, a, "xfrm"), left, top, width, height);
            OfficeXmlNode geometry = AppendOleChild(properties, a, "prstGeom");
            geometry.SetAttribute("prst", "rect");
            AppendOleChild(geometry, a, "avLst");
            return picture;
        }

        private static OfficeXmlNode AppendOleChild(OfficeXmlNode node, int namespaceId, string localName) =>
            node.Append(node.CreateElement(namespaceId, localName));

        private static void SetOleDrawingProperties(OfficeXmlNode properties, uint id, string name) {
            properties.SetUInt32Attribute("id", id);
            properties.SetAttribute("name", name);
        }

        private static void WriteOleTransform(OfficeXmlNode transform, long left, long top, long width, long height) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode offset = AppendOleChild(transform, drawing, "off");
            offset.SetInt64Attribute("x", left);
            offset.SetInt64Attribute("y", top);
            OfficeXmlNode size = AppendOleChild(transform, drawing, "ext");
            size.SetInt64Attribute("cx", width);
            size.SetInt64Attribute("cy", height);
        }

        private static byte[] ReadOleStorage(Stream storage) {
            if (storage.CanSeek) storage.Position = 0;
            byte[] bytes = OfficeStreamReader.ReadAllBytes(storage,
                PowerPointEmbeddedObject.MaximumStorageBytes);
            if (bytes.Length == 0) {
                throw new InvalidDataException(
                    "The embedded OLE storage is empty.");
            }
            return bytes;
        }
    }
}
