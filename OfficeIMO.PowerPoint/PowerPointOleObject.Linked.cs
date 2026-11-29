using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointOleObject {
        internal Uri? AuthoredLinkTarget { get; set; }

        /// <summary>Gets whether this OLE frame references an external object.</summary>
        public bool IsLinked => OleLinkElement.Exists;

        /// <summary>Gets whether this OLE frame owns a package payload.</summary>
        public bool IsEmbedded => OleEmbedElement.Exists;

        /// <summary>Gets the external object URI when linked.</summary>
        public Uri? LinkUri {
            get {
                if (!IsLinked) return null;
                string? id = OleElement.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (id == null || !OwnerPartRef.TryGetRelationship(id, out PowerPointRelationship relation) ||
                    !relation.IsExternal) return null;
                if (relation.Uri == null && AuthoredLinkTarget is { } authored && authored.OriginalString == relation.Target) return authored;
                return relation.Uri ?? (Uri.TryCreate(relation.Target, UriKind.RelativeOrAbsolute, out Uri? parsed) ? parsed : null);
            }
        }

        /// <summary>Gets or sets whether PowerPoint automatically refreshes the linked object.</summary>
        public bool AutoUpdate {
            get => OleLinkElement.BooleanAttribute("updateAutomatic") == true;
            set {
                OfficeXmlNode link = OleLinkElement;
                if (link.IsNone) throw new InvalidOperationException("The OLE object is embedded rather than linked.");
                link.SetBooleanAttribute("updateAutomatic", value);
                OwnerPartRef.MarkEdited();
            }
        }

        private OfficeXmlNode OleLinkElement => OleElement.Child(OfficeXmlNamespaces.PresentationML, "link");

        /// <summary>Gets the embedded MIME type, or null for linked objects.</summary>
        public string? EmbeddedContentType => IsEmbedded ? ContentType : null;

        /// <summary>Updates the external target without replacing preview or OLE metadata.</summary>
        public PowerPointOleObject UpdateLink(Uri uri) {
            ArgumentNullException.ThrowIfNull(uri);
            if (!uri.IsAbsoluteUri) throw new ArgumentException("A linked OLE URI must be absolute.", nameof(uri));
            string id = OleElement.Attribute(OfficeXmlNamespaces.Relationships, "id")
                ?? throw new InvalidOperationException("The OLE object has no relationship.");
            PowerPointPartRef owner = OwnerPartRef;
            if (!owner.IsSdk && owner.Document?.TryUpdatePackageOleLink(owner.Name, id, uri) == true) {
                AuthoredLinkTarget = uri;
                return this;
            }
            ExternalRelationship relationship = _slidePart.ExternalRelationships
                .FirstOrDefault(item => item.Id == id)
                ?? throw new InvalidOperationException("The OLE object is embedded rather than linked.");
            _slidePart.DeleteExternalRelationship(id);
            _slidePart.AddExternalRelationship(relationship.RelationshipType, uri, id);
            AuthoredLinkTarget = uri;
            return this;
        }
    }
}
