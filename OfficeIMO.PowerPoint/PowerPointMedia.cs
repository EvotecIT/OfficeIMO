using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents an embedded audio or video media frame on a slide.
    /// </summary>
    public partial class PowerPointMedia : PowerPointImage {
        private const string PlaybackMediaNamespace = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        internal const string PlaybackMediaRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/media";
        internal const string MediaExtensionUri = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}";
        internal const long MaximumBufferedPayloadBytes = 8L * 1024 * 1024;

        internal PowerPointMedia(PowerPointSlide slide, OfficeXmlTree tree, int node, PowerPointMediaKind kind) : base(slide, tree, node) {
            Kind = kind;
        }

        internal PowerPointMedia(Picture picture, SlidePart slidePart, PowerPointMediaKind kind) : base(picture, slidePart) {
            Kind = kind;
        }

        /// <summary>
        ///     Gets the media kind represented by this shape.
        /// </summary>
        public PowerPointMediaKind Kind { get; }

        /// <summary>
        ///     Gets the MIME content type of the embedded media part.
        /// </summary>
        public string? MediaContentType {
            get {
                if (TryGetPackageElement(out _, out _)) return GetPackageMediaPart().ContentType;
                MediaDataPart? mediaPart = GetMediaDataPart();
                return mediaPart?.ContentType;
            }
        }

        /// <summary>
        ///     Gets the relationship id used by the audio/video file reference.
        /// </summary>
        public string? MediaReferenceId {
            get {
                if (TryGetPackageElement(out _, out _)) {
                    string element = Kind == PowerPointMediaKind.Audio ? "audioFile" : "videoFile";
                    return MediaApplicationProperties.Child(OfficeXmlNamespaces.DrawingML, element).Attribute(OfficeXmlNamespaces.Relationships, "link");
                }
                Picture picture = (Picture)Element;
                ApplicationNonVisualDrawingProperties? properties =
                    picture.NonVisualPictureProperties?.ApplicationNonVisualDrawingProperties;
                return Kind == PowerPointMediaKind.Audio
                    ? properties?.GetFirstChild<A.AudioFromFile>()?.Link?.Value
                    : properties?.GetFirstChild<A.VideoFromFile>()?.Link?.Value;
            }
        }

        /// <summary>
        ///     Gets the p14 media relationship id used by PowerPoint playback metadata.
        /// </summary>
        public string? PlaybackReferenceId {
            get {
                OfficeXmlNode metadata = PlaybackMetadata;
                return metadata.Attribute(OfficeXmlNamespaces.Relationships, "embed") ?? metadata.Attribute(OfficeXmlNamespaces.Relationships, "link");
            }
        }

        private OfficeXmlNode PlaybackMetadata {
            get {
                const int p = OfficeXmlNamespaces.PresentationML;
                foreach (OfficeXmlNode extension in MediaApplicationProperties.Child(p, "extLst").Children(p, "ext")) {
                    if (!string.Equals(extension.Attribute("uri"), MediaExtensionUri, StringComparison.OrdinalIgnoreCase)) continue;
                    foreach (OfficeXmlNode child in extension.Children()) {
                        if (child.Is(PlaybackMediaNamespace, "media")) return child;
                        if (!child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) continue;
                        OfficeXmlNode metadata = child.IsSdk ? FindCompatiblePlaybackMetadata(child) : FindOwnedPlaybackMetadata(child);
                        if (metadata.Exists) return metadata;
                    }
                }
                return default;
            }
        }

        private static OfficeXmlNode FindOwnedPlaybackMetadata(OfficeXmlNode alternate) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(alternate);
            while (pending.Count > 0) {
                OfficeXmlNode current = pending.Pop();
                OfficeXmlNode branch = current.Child(mc, "Fallback");
                foreach (OfficeXmlNode choice in current.Children(mc, "Choice")) {
                    string[] required = choice.Attribute("Requires")?.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries) ?? Array.Empty<string>();
                    if (required.Length == 0 || !required.All(prefix => UnderstandsPlaybackNamespace(choice, prefix))) continue;
                    branch = choice;
                    break;
                }
                for (OfficeXmlNode node = branch.FirstChild; node.Exists; node = node.NextSibling) {
                    if (node.Is(PlaybackMediaNamespace, "media")) return node;
                }
                for (OfficeXmlNode node = branch.LastChild; node.Exists; node = node.PreviousSibling) {
                    if (node.Is(mc, "AlternateContent")) pending.Push(node);
                }
            }
            return default;
        }

        private static bool UnderstandsPlaybackNamespace(OfficeXmlNode element, string prefix) {
            for (OfficeXmlNode scope = element; scope.Exists; scope = scope.Parent) {
                string? uri = scope.Attribute(OfficeXmlNamespaces.Xmlns, prefix);
                if (uri == null) continue;
                return uri == PlaybackMediaNamespace || OfficeXmlNamespaces.TryGetKnownId(uri, out _);
            }
            return false;
        }

        private static OfficeXmlNode FindCompatiblePlaybackMetadata(OfficeXmlNode alternate) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(alternate);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                if (node.Is(PlaybackMediaNamespace, "media")) return node;
                if (node.NamespaceId != mc || node.LocalName is not ("AlternateContent" or "Choice" or "Fallback")) continue;
                bool isAlternate = node.LocalName == "AlternateContent";
                for (OfficeXmlNode child = node.LastChild; child.Exists; child = child.PreviousSibling) {
                    // Under the known extension, only the compatibility wrapper and its branch nodes are transparent.
                    if (!isAlternate || child.NamespaceId == mc && child.LocalName is ("Choice" or "Fallback")) pending.Push(child);
                }
            }
            return default;
        }

        /// <summary>Returns the exact embedded audio or video payload.</summary>
        public byte[] GetData() {
            if (TryGetPackageElement(out _, out _)) {
                PowerPointPartRef part = GetPackageMediaPart();
                if (part.IsNone) throw new InvalidOperationException("The media shape has no embedded data relationship.");
                if (part.Document?.ReadablePackage is { } package && package.TryGetBinaryLength(part.Name, out long length) &&
                    length <= MaximumBufferedPayloadBytes) {
                    using OfficePooledBytes content = package.ReadPart(part.Name);
                    byte[] payload = new byte[content.Length];
                    Buffer.BlockCopy(content.Array, 0, payload, 0, payload.Length);
                    return payload;
                }
                using Stream contentStream = part.OpenContentStream(CancellationToken.None);
                return OfficeStreamReader.ReadAllBytes(contentStream);
            }
            MediaDataPart mediaPart = GetMediaDataPart()
                ?? throw new InvalidOperationException(
                    "The media shape has no embedded data relationship.");
            using Stream stream = mediaPart.GetStream(FileMode.Open,
                FileAccess.Read);
            return OfficeStreamReader.ReadAllBytes(stream);
        }

        private OfficeXmlNode MediaApplicationProperties => XmlElement.Child(OfficeXmlNamespaces.PresentationML, "nvPicPr")
            .Child(OfficeXmlNamespaces.PresentationML, "nvPr");

        private PowerPointPartRef GetPackageMediaPart() {
            if (MediaReferenceId is not { Length: > 0 } id || !SlidePartRef.TryGetRelationship(id, out PowerPointRelationship relationship)
                || relationship.IsExternal) return default;
            return OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type) is PlaybackMediaRelationshipType
                or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio"
                or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "video" ? relationship.TargetPart : default;
        }

        private PowerPointMediaSourceKind GetSdkMediaSourceKind(string id) {
            if (GetMediaDataPart() != null) return PowerPointMediaSourceKind.Embedded;
            return GetSdkLinkedMediaUri(id) != null ? PowerPointMediaSourceKind.Linked : PowerPointMediaSourceKind.Broken;
        }

        private Uri? GetSdkLinkedMediaUri(string? id) =>
            SlidePart.ExternalRelationships.FirstOrDefault(relationship => relationship.Id == id)?.Uri;

        private void UpdateSdkMediaLink(string id, Uri uri) {
            SlidePart part = SlidePart;
            ExternalRelationship relationship = part.ExternalRelationships.FirstOrDefault(item => item.Id == id)
                ?? throw new InvalidOperationException("The media frame is embedded rather than linked.");
            part.DeleteExternalRelationship(id);
            part.AddExternalRelationship(relationship.RelationshipType, uri, id);
        }

        /// <summary>Replaces the embedded audio or video payload.</summary>
        public void UpdateData(Stream media) {
            ArgumentNullException.ThrowIfNull(media);
            if (!media.CanRead) {
                throw new ArgumentException("Media stream must be readable.",
                    nameof(media));
            }
            if (TryGetPackageElement(out _, out _) && SlidePartRef.Document is { } document) {
                PowerPointPartRef part = GetPackageMediaPart();
                if (part.IsNone) throw new InvalidOperationException("The media shape has no embedded data relationship.");
                if (document.TryUpdatePackageMedia(SlidePartRef, part, media, PackageMediaReferences())) return;
            }
            MediaDataPart mediaPart = GetMediaDataPart()
                ?? throw new InvalidOperationException(
                    "The media shape has no embedded data relationship.");
            if (media.CanSeek) media.Position = 0;
            byte[] replacement = OfficeStreamReader.ReadAllBytes(media);
            byte[] original;
            using (Stream current = mediaPart.GetStream(FileMode.Open,
                       FileAccess.Read)) {
                original = OfficeStreamReader.ReadAllBytes(current);
            }
            if (IsSharedOutsideThisFrame(mediaPart)) {
                ReplaceSharedDataPart(mediaPart, replacement);
                return;
            }
            try {
                using var input = new MemoryStream(replacement,
                    writable: false);
                mediaPart.FeedData(input);
            } catch {
                using var rollback = new MemoryStream(original,
                    writable: false);
                mediaPart.FeedData(rollback);
                throw;
            }
        }

        private List<(OfficeXmlNode Element, string Attribute, string Id)> PackageMediaReferences() {
            const int a = OfficeXmlNamespaces.DrawingML;
            const int r = OfficeXmlNamespaces.Relationships;
            var result = new List<(OfficeXmlNode, string, string)>(2);
            OfficeXmlNode file = MediaApplicationProperties.Child(a, Kind == PowerPointMediaKind.Audio ? "audioFile" : "videoFile");
            if (file.Attribute(r, "link") is { Length: > 0 } fileId) result.Add((file, "link", fileId));
            OfficeXmlNode playback = PlaybackMetadata;
            if (playback.Attribute(r, "embed") is { Length: > 0 } playbackId) result.Add((playback, "embed", playbackId));
            else if (playback.Attribute(r, "link") is { Length: > 0 } linkId) result.Add((playback, "link", linkId));
            return result;
        }

        private bool IsSharedOutsideThisFrame(MediaDataPart mediaPart) {
            SlidePart owner = SlidePart;
            if (owner.OpenXmlPackage is not PresentationDocument) {
                return true;
            }
            var localRelationshipIds = new HashSet<string>(new[] {
                MediaReferenceId, PlaybackReferenceId
            }.Where(id => !string.IsNullOrEmpty(id)).Cast<string>(),
                StringComparer.Ordinal);
            foreach (string relationshipId in localRelationshipIds) {
                if (CountRelationshipReferences(owner.RootElement,
                        relationshipId)
                    > CountRelationshipReferences(Element,
                        relationshipId)) {
                    return true;
                }
            }
            int currentFrameRelationshipCount = owner
                .DataPartReferenceRelationships.Count(relationship =>
                    ReferenceEquals(relationship.DataPart, mediaPart)
                    && localRelationshipIds.Contains(relationship.Id));
            if (mediaPart.GetDataPartReferenceRelationships().Count()
                > currentFrameRelationshipCount) {
                return true;
            }
            return false;
        }

        private static int CountRelationshipReferences(
            OpenXmlElement? root, string relationshipId) {
            if (root == null) return 0;
            int count = root.GetAttributes().Count(attribute =>
                IsRelationshipAttribute(attribute)
                && string.Equals(attribute.Value, relationshipId,
                    StringComparison.Ordinal));
            return count + root.Descendants().Sum(element => element
                .GetAttributes().Count(attribute =>
                    IsRelationshipAttribute(attribute)
                    && string.Equals(attribute.Value, relationshipId,
                    StringComparison.Ordinal)));
        }

        private void ReplaceSharedDataPart(MediaDataPart original,
            byte[] replacement) {
            SlidePart owner = SlidePart;
            if (owner.OpenXmlPackage is not PresentationDocument document) {
                throw new InvalidOperationException(
                    "The media shape is not attached to a presentation document.");
            }
            string[] localRelationshipIds = new[] {
                MediaReferenceId, PlaybackReferenceId
            }.Where(id => !string.IsNullOrEmpty(id)).Cast<string>()
                .Distinct(StringComparer.Ordinal).ToArray();
            DataPartReferenceRelationship[] relationships = owner
                .DataPartReferenceRelationships.Where(relationship =>
                    localRelationshipIds.Contains(relationship.Id,
                        StringComparer.Ordinal)
                    && ReferenceEquals(relationship.DataPart, original))
                .ToArray();
            if (relationships.Length == 0) {
                throw new InvalidOperationException(
                    "The media shape has no replaceable data relationships.");
            }
            string extension = Path.GetExtension(original.Uri.OriginalString)
                .TrimStart('.');
            MediaDataPart detached = extension.Length == 0
                ? document.CreateMediaDataPart(original.ContentType)
                : document.CreateMediaDataPart(original.ContentType,
                    extension);
            var replacements = new List<(DataPartReferenceRelationship
                Source, string TargetId)>();
            var deletedOriginals = new List<
                DataPartReferenceRelationship>();
            try {
                using (var input = new MemoryStream(replacement,
                           writable: false)) {
                    detached.FeedData(input);
                }
                foreach (DataPartReferenceRelationship relationship in
                         relationships) {
                    string targetId = GetNextMediaRelationshipId(owner);
                    AddMediaRelationship(detached, relationship, targetId);
                    replacements.Add((relationship, targetId));
                }
                foreach ((DataPartReferenceRelationship source,
                             string targetId) in replacements) {
                    ReplaceRelationshipReferences(Element, source.Id,
                        targetId);
                }
                foreach (DataPartReferenceRelationship relationship in
                         relationships) {
                    if (CountRelationshipReferences(owner.RootElement,
                            relationship.Id) == 0) {
                        owner.DeleteReferenceRelationship(relationship);
                        deletedOriginals.Add(relationship);
                    }
                }
            } catch {
                foreach ((DataPartReferenceRelationship source,
                             string targetId) in replacements) {
                    ReplaceRelationshipReferences(Element, targetId,
                        source.Id);
                }
                foreach (DataPartReferenceRelationship relationship in
                         owner.DataPartReferenceRelationships.Where(
                             relationship => ReferenceEquals(
                                 relationship.DataPart, detached)).ToArray()) {
                    owner.DeleteReferenceRelationship(relationship);
                }
                foreach (DataPartReferenceRelationship relationship in
                         deletedOriginals) {
                    if (!owner.DataPartReferenceRelationships.Any(
                            candidate => string.Equals(candidate.Id,
                                relationship.Id,
                                StringComparison.Ordinal))) {
                        AddMediaRelationship(original, relationship,
                            relationship.Id);
                    }
                }
                if (!detached.GetDataPartReferenceRelationships().Any()) {
                    document.DeletePart(detached);
                }
                throw;
            }
        }

        private void AddMediaRelationship(MediaDataPart mediaPart,
            DataPartReferenceRelationship source, string relationshipId) {
            SlidePart owner = SlidePart;
            if (source is AudioReferenceRelationship) {
                owner.AddAudioReferenceRelationship(mediaPart,
                    relationshipId);
            } else if (source is VideoReferenceRelationship) {
                owner.AddVideoReferenceRelationship(mediaPart,
                    relationshipId);
            } else {
                owner.AddMediaReferenceRelationship(mediaPart,
                    relationshipId);
            }
        }

        private static void ReplaceRelationshipReferences(
            OpenXmlElement root, string oldValue, string newValue) {
            foreach (OpenXmlElement element in new[] { root }
                         .Concat(root.Descendants())) {
                foreach (OpenXmlAttribute attribute in element
                             .GetAttributes().Where(attribute =>
                                 IsRelationshipAttribute(attribute)
                                 && string.Equals(attribute.Value, oldValue,
                                     StringComparison.Ordinal)).ToArray()) {
                    element.SetAttribute(new OpenXmlAttribute(
                        attribute.Prefix, attribute.LocalName,
                        attribute.NamespaceUri, newValue));
                }
            }
        }

        private static bool IsRelationshipAttribute(
            OpenXmlAttribute attribute) => string.Equals(
            attribute.NamespaceUri,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            StringComparison.Ordinal);

        private static string GetNextMediaRelationshipId(
            SlidePart owner) {
            var used = new HashSet<string>(owner.Parts.Select(pair =>
                    pair.RelationshipId)
                .Concat(owner.ExternalRelationships.Select(item => item.Id))
                .Concat(owner.HyperlinkRelationships.Select(item => item.Id))
                .Concat(owner.DataPartReferenceRelationships.Select(item =>
                    item.Id)), StringComparer.Ordinal);
            int next = 1;
            string relationshipId;
            do {
                relationshipId = "rId" + next++;
            } while (!used.Add(relationshipId));
            return relationshipId;
        }

        internal static PowerPointMediaKind? ReadKind(OfficeXmlNode picture) {
            OfficeXmlNode properties = picture.Child(OfficeXmlNamespaces.PresentationML, "nvPicPr")
                .Child(OfficeXmlNamespaces.PresentationML, "nvPr");
            if (properties.Child(OfficeXmlNamespaces.DrawingML, "audioFile").Exists) return PowerPointMediaKind.Audio;
            return properties.Child(OfficeXmlNamespaces.DrawingML, "videoFile").Exists ? PowerPointMediaKind.Video : null;
        }

        internal static bool TryGetMediaKind(Picture picture, out PowerPointMediaKind kind) {
            PowerPointMediaKind? value = ReadKind(OfficeXmlNode.FromSdk(picture));
            kind = value.GetValueOrDefault();
            return value.HasValue;
        }

        private MediaDataPart? GetMediaDataPart() {
            string? relationshipId = MediaReferenceId;
            if (string.IsNullOrWhiteSpace(relationshipId)) {
                return null;
            }

            return SlidePart.DataPartReferenceRelationships
                .FirstOrDefault(rel => rel.Id == relationshipId)?
                .DataPart as MediaDataPart;
        }
    }
}
