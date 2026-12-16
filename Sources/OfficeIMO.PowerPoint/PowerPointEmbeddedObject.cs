using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents an embedded OLE object placed on a slide.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class PowerPointEmbeddedObject : PowerPointShape {
        internal const string DefaultContentType =
            "application/vnd.openxmlformats-officedocument.oleObject";
        internal const int MaximumStorageBytes = 64 * 1024 * 1024;

        internal PowerPointEmbeddedObject(PowerPointSlide slide, OfficeXmlTree tree, int node) : base(slide, tree, node) {
        }

        internal PowerPointEmbeddedObject(PowerPointPartRef part, OfficeXmlNode element) : base(part, element) {
        }

        /// <summary>Gets or sets the OLE programmatic class identifier.</summary>
        public string? ProgId {
            get => OleElement.Attribute("progId");
            set {
                OleElement.SetAttribute("progId", string.IsNullOrWhiteSpace(value) ? null : value);
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>Gets or sets whether the object is displayed as an icon.</summary>
        public bool ShowAsIcon {
            get => OleElement.BooleanAttribute("showAsIcon") == true;
            set {
                OleElement.SetBooleanAttribute("showAsIcon", value ? true : null);
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>Gets or sets how the object follows the presentation color scheme.</summary>
        public PowerPointOleFollowColorScheme FollowColorScheme {
            get {
                string? token = OleEmbedElement.Attribute("followColorScheme");
                if (token == null) return PowerPointOleFollowColorScheme.None;
                if (PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointOleFollowColorScheme value)) {
                    return value;
                }
                throw new ArgumentOutOfRangeException(nameof(token), token, "Unsupported PowerPointOleFollowColorScheme token.");
            }
            set {
                OfficeXmlNode embed = OleEmbedElement;
                if (embed.IsNone) {
                    throw new InvalidOperationException("The OLE object is linked rather than embedded.");
                }
                embed.SetAttribute("followColorScheme", value.ToOpenXmlToken());
                OwnerPartRef.MarkEdited();
            }
        }

        private OfficeXmlNode OleElement {
            get {
                const int drawing = OfficeXmlNamespaces.DrawingML;
                OfficeXmlNode ole = XmlElement.Child(drawing, "graphic").Child(drawing, "graphicData")
                    .Child(OfficeXmlNamespaces.PresentationML, "oleObj");
                return ole.Exists ? ole : throw new InvalidOperationException("The graphic frame has no OLE object definition.");
            }
        }

        private OfficeXmlNode OleEmbedElement => OleElement.Child(OfficeXmlNamespaces.PresentationML, "embed");

        internal PowerPointPartRef EmbeddedPartRef {
            get {
                string id = OleElement.Attribute(OfficeXmlNamespaces.Relationships, "id") ??
                    throw new InvalidOperationException("The OLE object has no embedded-part relationship.");
                const string oleObject = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "oleObject";
                if (OwnerPartRef.TryGetRelationship(id, out PowerPointRelationship edge) && !edge.TargetPart.IsNone &&
                    OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type) == oleObject) return edge.TargetPart;
                throw new InvalidOperationException("The OLE relationship does not target an embedded-object part.");
            }
        }

        /// <summary>The picture PowerPoint shows for the object until it's opened, or null when it has none.</summary>
        public byte[]? PreviewImage {
            get {
                string? id = PreviewBlip.Attribute(OfficeXmlNamespaces.Relationships, "embed");
                if (string.IsNullOrEmpty(id) || !OwnerPartRef.TryGetRelationship(id!, out PowerPointRelationship image)
                    || image.TargetPart.IsNone) return null;
                return image.TargetPart.ReadBytes();
            }
        }

        /// <summary>Replaces the picture PowerPoint shows for the object; the previous picture goes when nothing else uses it.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetPreviewImage(byte[] image, OfficeImageFormat format) {
            ArgumentNullException.ThrowIfNull(image);
            if (image.Length == 0) throw new ArgumentException("The preview image is empty.", nameof(image));
            PowerPointPartRef part = OwnerPartRef;
            if (part.Document is not { CanEditPackage: true } document) throw new InvalidOperationException("The presentation can't be edited.");
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode picture = OleElement.Child(p, "pic");
            if (picture.IsNone) throw new InvalidOperationException("The OLE object has no preview picture element.");
            OfficeXmlNode fill = picture.Child(p, "blipFill");
            if (fill.IsNone) fill = picture.InsertBefore(picture.CreateElement(p, "blipFill"), picture.Child(p, "spPr"));
            string? previous = fill.Child(a, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            if (!document.TryAddPackageImagePart(part.Name, (byte[])image.Clone(), PowerPointImageContentTypes.For(format), PowerPointImageContentTypes.GetExtension(format),
                    out string id, out _, out _, reuse: true, rootedTarget: false)) {
                throw new InvalidOperationException("The preview image could not be added.");
            }
            foreach (OfficeXmlNode child in fill.Children().ToList()) child.Remove();
            fill.Append(fill.CreateElement(a, "blip")).SetAttribute(OfficeXmlNamespaces.Relationships, "embed", id);
            fill.Append(fill.CreateElement(a, "stretch")).Append(fill.CreateElement(a, "fillRect"));
            if (previous != null && previous != id) part.RemoveRelationshipIfUnused(previous, default);
            part.MarkEdited();
        }

        private OfficeXmlNode PreviewBlip => OleElement.Child(OfficeXmlNamespaces.PresentationML, "pic")
            .Child(OfficeXmlNamespaces.PresentationML, "blipFill").Child(OfficeXmlNamespaces.DrawingML, "blip");

        /// <summary>Gets the MIME content type of the embedded object part.</summary>
        public string ContentType => EmbeddedPartRef.ContentType
            ?? throw new InvalidOperationException("The OLE part has no content type.");

        /// <summary>Copies the complete embedded OLE compound storage to a stream.</summary>
        public void CopyDataTo(Stream destination) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) {
                throw new ArgumentException(
                    "Destination stream must be writable.", nameof(destination));
            }
            using Stream source = EmbeddedPartRef.OpenContentStream(CancellationToken.None);
            source.CopyTo(destination);
        }

        /// <summary>Returns the complete embedded OLE compound storage.</summary>
        public byte[] GetData() => EmbeddedPartRef.ReadBytes();

        /// <summary>
        ///     Replaces the embedded storage while retaining its relationship and content type.
        /// </summary>
        public void UpdateData(Stream storage) {
            ArgumentNullException.ThrowIfNull(storage);
            if (!storage.CanRead) {
                throw new ArgumentException(
                    "OLE storage stream must be readable.", nameof(storage));
            }
            byte[] storageBytes = ReadStorage(storage);
            if (!TryValidateStorage(storageBytes, out string? reason)) {
                throw new InvalidDataException(reason
                    ?? "The embedded object is not an OLE compound storage.");
            }
            PowerPointPartRef owner = OwnerPartRef;
            if (owner.Document?.TryUpdatePackageOleStorage(owner, EmbeddedPartRef, OleElement, storageBytes) != true) {
                throw new InvalidOperationException("The embedded OLE object could not be edited.");
            }
        }

        internal static bool TryValidateStorage(byte[] storageBytes,
            out string? reason) {
            var limits = new OfficeCompoundReadOptions(
                maxStreamBytes: MaximumStorageBytes,
                maxTotalStreamBytes: MaximumStorageBytes);
            return OfficeCompoundFileReader.TryRead(storageBytes, limits,
                out OfficeCompoundFile? compound, out reason)
                && compound != null;
        }

        private static byte[] ReadStorage(Stream storage) {
            if (storage.CanSeek) storage.Position = 0;
            byte[] bytes = OfficeStreamReader.ReadAllBytes(storage,
                MaximumStorageBytes);
            if (bytes.Length == 0) {
                throw new InvalidDataException(
                    "The embedded OLE storage is empty.");
            }
            return bytes;
        }
    }
}
