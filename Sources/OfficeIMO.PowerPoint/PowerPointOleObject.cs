using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents an embedded OLE object placed on a slide.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class PowerPointOleObject : PowerPointShape {
        internal const string DefaultContentType =
            "application/vnd.openxmlformats-officedocument.oleObject";
        internal const int MaximumStorageBytes = 64 * 1024 * 1024;

        internal PowerPointOleObject(PowerPointSlide slide, OfficeXmlTree tree, int node) : base(slide, tree, node) {
        }

        internal PowerPointOleObject(PowerPointPartRef part, OfficeXmlNode element) : base(part, element) {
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
