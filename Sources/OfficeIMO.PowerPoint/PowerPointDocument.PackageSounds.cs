using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private Dictionary<string, int>? _packageMediaSequence;

        internal bool TryAddPackageTransitionSound(string slide, Stream audio, string contentType,
            string extension, out string relationshipId) {
            relationshipId = string.Empty;
            if (GetPackage(edit: true) is not { } package) return false;
            string suffix = PowerPointEmbeddedSound.ValidateSource(audio, contentType, extension);
            if (contentType != contentType.Trim()) {
                throw new ArgumentException("An audio content type cannot have leading or trailing whitespace.", nameof(contentType));
            }

            OfficeXmlTree relationships = package.GetRelationships(slide);
            long nextRelationship = 1;
            string id = ReserveSlideRelationshipId(ReadPackageRelationshipIds(relationships), ref nextRelationship);
            string part = NextPackageMediaPart(package, contentType, suffix);

            StoreMediaPayload(package, part, contentType, audio);
            try {
                package.AddRelationship(slide, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio", part, id: id);
            } catch {
                package.DeletePart(part);
                throw;
            }

            InvalidatePackageRelationships();
            MarkPackageEdited();
            relationshipId = id;
            return true;
        }

        private string NextPackageMediaPart(OfficeOpcEditablePackage package, string contentType, string suffix) {
            _packageMediaSequence ??= new Dictionary<string, int>(StringComparer.Ordinal);
            _packageMediaSequence.TryGetValue(contentType, out int last);
            string part;
            do {
                last++;
                // An absolute media part name, with the supplied suffix appended as given (no dot added).
                part = "/media/mediadata" + (last == 1 ? string.Empty : last.ToString(CultureInfo.InvariantCulture)) + suffix;
            } while (package.PartExists(part));
            _packageMediaSequence[contentType] = last;
            return part;
        }
    }
}
