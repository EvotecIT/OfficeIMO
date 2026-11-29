using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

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

        internal static void RemoveIfUnused(OpenXmlPart ownerPart,
            string? relationshipId) {
            ArgumentNullException.ThrowIfNull(ownerPart);
            string id = relationshipId ?? string.Empty;
            if (id.Length == 0) return;
            if (ReferencesRelationship(ownerPart.RootElement,
                    id)) return;
            AudioReferenceRelationship? relationship = ownerPart
                .DataPartReferenceRelationships
                .OfType<AudioReferenceRelationship>()
                .FirstOrDefault(candidate => string.Equals(candidate.Id,
                    id, StringComparison.Ordinal));
            if (relationship == null) return;
            MediaDataPart? mediaPart = relationship.DataPart
                as MediaDataPart;
            ownerPart.DeleteReferenceRelationship(relationship);
            if (mediaPart != null
                && !mediaPart.GetDataPartReferenceRelationships().Any()
                && ownerPart.OpenXmlPackage is PresentationDocument document) {
                document.DeletePart(mediaPart);
            }
        }

        internal static string[] GetRelationshipIds(
            DocumentFormat.OpenXml.OpenXmlElement container) {
            ArgumentNullException.ThrowIfNull(container);
            List<string>? ids = null;
            HashSet<string>? seen = null;
            foreach (A.HyperlinkSound sound in container.Descendants<A.HyperlinkSound>()) {
                string? id = sound.Embed?.Value;
                if (string.IsNullOrEmpty(id)) continue;
                seen ??= new HashSet<string>(StringComparer.Ordinal);
                if (!seen.Add(id!)) continue;
                (ids ??= new List<string>()).Add(id!);
            }
            return ids == null ? Array.Empty<string>() : ids.ToArray();
        }

        internal static void RemoveIfUnused(OpenXmlPart? ownerPart,
            IEnumerable<string> relationshipIds) {
            if (ownerPart == null) return;
            ArgumentNullException.ThrowIfNull(relationshipIds);
            foreach (string relationshipId in relationshipIds.Distinct(
                         StringComparer.Ordinal)) {
                RemoveIfUnused(ownerPart, relationshipId);
            }
        }

        /// <summary>
        /// Collects package-level media data referenced by an Open XML part
        /// subtree so callers can clean payloads whose owning parts are deleted.
        /// </summary>
        internal static MediaDataPart[] GetReferencedMediaDataParts(
            OpenXmlPart rootPart) {
            ArgumentNullException.ThrowIfNull(rootPart);
            var mediaParts = new HashSet<MediaDataPart>();
            var visited = new HashSet<OpenXmlPart>();
            var pending = new Stack<OpenXmlPart>();
            pending.Push(rootPart);
            while (pending.Count > 0) {
                OpenXmlPart part = pending.Pop();
                if (!visited.Add(part)) continue;
                foreach (IdPartPair child in part.Parts) {
                    pending.Push(child.OpenXmlPart);
                }
                foreach (MediaDataPart mediaPart in part
                             .DataPartReferenceRelationships
                             .Select(relationship => relationship.DataPart)
                             .OfType<MediaDataPart>()) {
                    mediaParts.Add(mediaPart);
                }
            }
            return mediaParts.ToArray();
        }

        /// <summary>
        /// Deletes collected media payloads after their final package
        /// reference has been removed.
        /// </summary>
        internal static void RemoveUnreferencedMediaDataParts(
            PresentationDocument document,
            IEnumerable<MediaDataPart> mediaParts) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(mediaParts);
            foreach (MediaDataPart mediaPart in mediaParts.Distinct()) {
                if (mediaPart.GetDataPartReferenceRelationships().Any()) {
                    continue;
                }
                if (document.DataParts.Any(part =>
                        ReferenceEquals(part, mediaPart))) {
                    document.DeletePart(mediaPart);
                }
            }
        }

        private static bool ReferencesRelationship(
            OpenXmlPartRootElement? root, string relationshipId) =>
            root != null && (root.GetAttributes().Any(attribute =>
                string.Equals(attribute.NamespaceUri,
                    PowerPointUtils.RelationshipIdNamespace,
                    StringComparison.Ordinal)
                && string.Equals(attribute.Value, relationshipId,
                    StringComparison.Ordinal))
                || root.Descendants().Any(element => element.GetAttributes()
                    .Any(attribute => string.Equals(attribute.NamespaceUri,
                            PowerPointUtils.RelationshipIdNamespace,
                            StringComparison.Ordinal)
                        && string.Equals(attribute.Value, relationshipId,
                            StringComparison.Ordinal))));
    }
}
