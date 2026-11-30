using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    internal static class PowerPointEmbeddedSound {
        private const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";

        internal static string AddToPackage(PowerPointPartRef owner, Stream audio, string contentType, string extension) {
            if (owner.Document is not { } document ||
                !document.TryAddPackageTransitionSound(owner.Name, audio, contentType, extension, out string id)) {
                throw new InvalidOperationException("The owning part is not attached to an editable presentation.");
            }
            return id;
        }

        internal static byte[]? ReadFromPart(PowerPointPartRef owner, string? id) {
            if (id == null || !owner.TryGetRelationship(id, out PowerPointRelationship edge) || edge.IsExternal ||
                OfficeXmlNamespaces.NormalizeRelationshipType(edge.Type) != RelationshipType) return null;
            if (edge.TargetPart.IsNone) return owner.Current.SdkPart is OpenXmlPart sdk ? Read(sdk, id) : null;
            using Stream source = edge.TargetPart.OpenContentStream(CancellationToken.None);
            return OfficeStreamReader.ReadAllBytes(source);
        }

        internal static void WriteInteractionSound(OfficeXmlNode hyperlink, string? relationshipId, string? name) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            foreach (OfficeXmlNode sound in hyperlink.Children(drawing, "snd").ToList()) {
                if (sound.Tree is { } tree) tree.RemoveKeepingAdjacentMarkup(sound.Node);
                else sound.Remove();
            }
            if (relationshipId == null) return;
            OfficeXmlNode replacement = hyperlink.CreateElement(drawing, "snd");
            replacement.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", relationshipId);
            replacement.SetAttribute("name", name);
            hyperlink.InsertBefore(replacement, hyperlink.Child(drawing, "extLst"));
        }

        internal static string ValidateSource(Stream audio, string contentType, string extension) {
            ArgumentNullException.ThrowIfNull(audio);
            if (!audio.CanRead) {
                throw new ArgumentException("Audio stream must be readable.",
                    nameof(audio));
            }
            if (string.IsNullOrWhiteSpace(contentType)) {
                throw new ArgumentException("An audio content type is required.",
                    nameof(contentType));
            }
            string normalizedContentType = contentType.Trim().ToLowerInvariant();
            if (normalizedContentType != "audio/wav"
                && normalizedContentType != "audio/x-wav"
                && normalizedContentType != "audio/aiff"
                && normalizedContentType != "audio/x-aiff") {
                throw new NotSupportedException(
                    "Transition, action, and animation sounds require embedded WAV or AIFF audio.");
            }
            string normalizedExtension = extension?.Trim().TrimStart('.')
                ?? string.Empty;
            if (normalizedExtension.Length == 0) {
                throw new ArgumentException("An audio file extension is required.",
                    nameof(extension));
            }
            return normalizedExtension;
        }

        internal static MediaDataPart? Find(OpenXmlPart ownerPart,
            string? relationshipId) {
            if (string.IsNullOrEmpty(relationshipId)) return null;
            return ownerPart.DataPartReferenceRelationships
                .OfType<AudioReferenceRelationship>()
                .FirstOrDefault(relationship => string.Equals(relationship.Id,
                    relationshipId, StringComparison.Ordinal))?
                .DataPart as MediaDataPart;
        }

        internal static byte[]? Read(OpenXmlPart ownerPart,
            string? relationshipId) {
            MediaDataPart? mediaPart = Find(ownerPart, relationshipId);
            if (mediaPart == null) return null;
            using Stream input = mediaPart.GetStream(FileMode.Open, FileAccess.Read);
            using var output = new MemoryStream();
            input.CopyTo(output);
            return output.ToArray();
        }
    }
}
