using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        // Owned parts retain their data until the presentation is saved or closed.
        internal const int MaximumBufferedTransitionSoundBytes = 16 * 1024 * 1024;
        private Dictionary<string, int>? _packageSoundSequence;

        internal bool TryAddPackageTransitionSound(string slide, Stream audio, string contentType,
            string extension, out string relationshipId) {
            relationshipId = string.Empty;
            if (GetPackage(edit: true) is not { } package) return false;
            string suffix = PowerPointEmbeddedSound.ValidateSource(audio, contentType, extension);
            // The SDK accepts arbitrary suffixes. Standard WAV and AIFF suffixes use the owned part writer.
            if (suffix.ToLowerInvariant() is not ("wav" or "aif" or "aiff") || contentType != contentType.Trim()) return false;

            if (!audio.CanSeek || audio.Length > MaximumBufferedTransitionSoundBytes) return false;

            audio.Position = 0;
            byte[] data = OfficeStreamReader.ReadRemainingBytes(audio, MaximumBufferedTransitionSoundBytes);
            OfficeXmlTree relationships = package.GetRelationships(slide);
            long nextRelationship = 1;
            string id = ReserveSlideRelationshipId(ReadPackageRelationshipIds(relationships), ref nextRelationship);
            string part = NextPackageSoundPart(package, contentType, suffix);

            package.CreateBinaryPart(part, contentType, data);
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

        private string NextPackageSoundPart(OfficeOpcEditablePackage package, string contentType, string suffix) {
            _packageSoundSequence ??= new Dictionary<string, int>(StringComparer.Ordinal);
            _packageSoundSequence.TryGetValue(contentType, out int last);
            string part;
            do {
                last++;
                // The SDK uses an absolute media part name and writes the supplied suffix without a dot.
                part = "/media/mediadata" + (last == 1 ? string.Empty : last.ToString(CultureInfo.InvariantCulture)) + suffix;
            } while (package.PartExists(part));
            _packageSoundSequence[contentType] = last;
            return part;
        }
    }
}
