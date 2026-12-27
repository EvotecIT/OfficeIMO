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
                OleElementForEdit.SetAttribute("progId", string.IsNullOrWhiteSpace(value) ? null : value);
                OwnerPartRef.MarkEdited();
            }
        }

        /// <summary>Gets or sets whether the object is displayed as an icon.</summary>
        public bool ShowAsIcon {
            get => OleElement.BooleanAttribute("showAsIcon") == true;
            set {
                OleElementForEdit.SetBooleanAttribute("showAsIcon", value ? true : null);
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
                OfficeXmlNode embed = OleElementForEdit.Child(OfficeXmlNamespaces.PresentationML, "embed");
                if (embed.IsNone) {
                    throw new InvalidOperationException("The OLE object is linked rather than embedded.");
                }
                embed.SetAttribute("followColorScheme", value.ToOpenXmlToken());
                OwnerPartRef.MarkEdited();
            }
        }

        private OfficeXmlNode OleElement {
            get {
                OfficeXmlNode ole = PowerPointOleMarkup.Find(XmlElement);
                return ole.Exists ? ole : throw new InvalidOperationException("The graphic frame has no OLE object definition.");
            }
        }

        private OfficeXmlNode OleElementForEdit => PowerPointOleMarkup.FindForEdit(XmlElement);

        private OfficeXmlNode OleEmbedElement => OleElement.Child(OfficeXmlNamespaces.PresentationML, "embed");

        private const string OleObjectRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "oleObject";

        // An Office document is embedded as it is, through a package relationship; other objects are OLE storages.
        internal PowerPointPartRef EmbeddedPartRef {
            get {
                string id = OleElement.Attribute(OfficeXmlNamespaces.Relationships, "id") ??
                    throw new InvalidOperationException("The OLE object has no embedded-part relationship.");
                if (OwnerPartRef.TryGetRelationship(id, out PowerPointRelationship edge) && !edge.TargetPart.IsNone &&
                    OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type) is OleObjectRelationship or PowerPointChartPart.PackageRelationshipType) return edge.TargetPart;
                throw new InvalidOperationException("The OLE relationship does not target an embedded-object part.");
            }
        }

        /// <summary>The picture PowerPoint shows for the object until it's opened, or null when it has none.</summary>
        public byte[]? PreviewImage => PreviewPicture?.ToBytes();

        /// <summary>Replaces the picture PowerPoint shows for the object; the previous picture goes when nothing else uses it.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetPreviewImage(byte[] image, OfficeImageFormat format) {
            ArgumentNullException.ThrowIfNull(image);
            if (image.Length == 0) throw new ArgumentException("The preview image is empty.", nameof(image));
            SetPreview((byte[])image.Clone(), PowerPointImageContentTypes.For(format), PowerPointImageContentTypes.GetExtension(format));
        }

        /// <summary>Stores the picture beside the object, also where the file had it only in its VML drawing.</summary>
        internal void SetPreview(byte[] image, string contentType, string extension, OfficeImageSourceCrop crop = default, uint? pictureId = null) {
            PowerPointPartRef part = OwnerPartRef;
            if (part.Document is not { CanEditPackage: true } document) throw new InvalidOperationException("The presentation can't be edited.");
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode picture = OleElementForEdit.Child(p, "pic");
            if (picture.IsNone) {
                PowerPointSlide slide = OwnerSlide ?? throw new InvalidOperationException("The OLE object has no preview picture element.");
                picture = PowerPointSlide.AppendOlePicture(OleElementForEdit, pictureId ?? slide.AllocateOlePictureId(), Name ?? "Object",
                    Left.ToEmus(), Top.ToEmus(), Width.ToEmus(), Height.ToEmus());
            }
            OfficeXmlNode fill = picture.Child(p, "blipFill");
            if (fill.IsNone) fill = picture.InsertBefore(picture.CreateElement(p, "blipFill"), picture.Child(p, "spPr"));
            string? previous = fill.Child(a, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            if (!document.TryAddPackageImagePart(part.Name, image, contentType, extension,
                    out string id, out _, out _, reuse: true, rootedTarget: false)) {
                throw new InvalidOperationException("The preview image could not be added.");
            }
            foreach (OfficeXmlNode child in fill.Children().ToList()) child.Remove();
            fill.Append(fill.CreateElement(a, "blip")).SetAttribute(OfficeXmlNamespaces.Relationships, "embed", id);
            if (crop.HasCrop) {
                OfficeXmlNode source = fill.Append(fill.CreateElement(a, "srcRect"));
                foreach ((string side, double value) in new[] { ("l", crop.Left), ("t", crop.Top), ("r", crop.Right), ("b", crop.Bottom) })
                    source.SetInt32Attribute(side, (int)Math.Round(value * 100000D));
            }
            fill.Append(fill.CreateElement(a, "stretch")).Append(fill.CreateElement(a, "fillRect"));
            if (previous != null && previous != id) part.RemoveRelationshipIfUnused(previous, default);
            part.MarkEdited();
        }

        /// <summary>Gets the MIME content type of the embedded object part.</summary>
        public string ContentType => EmbeddedPartRef.ContentType
            ?? throw new InvalidOperationException("The OLE part has no content type.");

        /// <summary>Returns a copy of the complete embedded OLE compound storage.</summary>
        public byte[] ToBytes() => EmbeddedPartRef.ReadBytes();

        /// <summary>Opens a read-only stream over the complete embedded OLE compound storage.</summary>
        public Stream OpenRead() => EmbeddedPartRef.OpenContentStream(CancellationToken.None);

        /// <summary>Gets the size of the embedded OLE compound storage in bytes.</summary>
        public long Length {
            get {
                using Stream source = OpenRead();
                if (source.CanSeek) return source.Length;
                long length = 0;
                byte[] buffer = new byte[81920];
                int read;
                while ((read = source.Read(buffer, 0, buffer.Length)) > 0) length += read;
                return length;
            }
        }

        /// <summary>
        ///     Replaces the embedded storage while retaining its relationship and content type.
        /// </summary>
        /// <param name="data">Complete OLE compound storage.</param>
        public void ReplaceData(byte[] data) {
            ArgumentNullException.ThrowIfNull(data);
            if (data.Length == 0) throw new InvalidDataException("The embedded OLE storage is empty.");
            if (data.LongLength > MaximumStorageBytes) throw new InvalidDataException("The embedded OLE storage exceeds its size limit.");
            byte[] storageBytes = (byte[])data.Clone();
            if (!TryValidateStorage(storageBytes, out string? reason)) {
                throw new InvalidDataException(reason
                    ?? "The embedded object is not an OLE compound storage.");
            }
            PowerPointPartRef owner = OwnerPartRef;
            OfficeXmlNode ole = OleElementForEdit;
            if (owner.TryGetRelationship(ole.Attribute(OfficeXmlNamespaces.Relationships, "id") ?? string.Empty, out PowerPointRelationship edge) &&
                OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type) == PowerPointChartPart.PackageRelationshipType) {
                throw new InvalidOperationException("The object is an embedded Office document, which an OLE storage cannot replace.");
            }
            if (owner.Document?.TryUpdatePackageOleStorage(owner, EmbeddedPartRef, ole, storageBytes) != true) {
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

    }
}
