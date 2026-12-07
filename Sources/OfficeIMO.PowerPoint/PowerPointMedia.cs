using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents an embedded audio or video media frame on a slide.
    /// </summary>
    public sealed partial class PowerPointMedia : PowerPointImage {
        private const string PlaybackMediaNamespace = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        internal const string PlaybackMediaRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/media";
        internal const string MediaExtensionUri = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}";
        internal const long MaximumBufferedPayloadBytes = 8L * 1024 * 1024;

        internal PowerPointMedia(PowerPointSlide slide, OfficeXmlTree tree, int node, PowerPointMediaKind kind) : base(slide, tree, node) {
            Kind = kind;
        }

        internal PowerPointMedia(PowerPointPartRef part, OfficeXmlNode element, PowerPointMediaKind kind) : base(part, element) {
            Kind = kind;
        }

        /// <summary>
        ///     Gets the media kind represented by this shape.
        /// </summary>
        public PowerPointMediaKind Kind { get; }

        /// <summary>
        ///     Gets the MIME content type of the embedded media part.
        /// </summary>
        public string? MediaContentType => EmbeddedMediaPart.ContentType;

        /// <summary>
        ///     Gets the relationship id used by the audio/video file reference.
        /// </summary>
        public string? MediaReferenceId {
            get {
                string element = Kind == PowerPointMediaKind.Audio ? "audioFile" : "videoFile";
                return MediaApplicationProperties.Child(OfficeXmlNamespaces.DrawingML, element).Attribute(OfficeXmlNamespaces.Relationships, "link");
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
                        OfficeXmlNode metadata = FindPlaybackMetadata(child);
                        if (metadata.Exists) return metadata;
                    }
                }
                return default;
            }
        }

        private static OfficeXmlNode FindPlaybackMetadata(OfficeXmlNode alternate) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(alternate);
            while (pending.Count > 0) {
                OfficeXmlNode current = pending.Pop();
                OfficeXmlNode branch = PowerPointMarkupCompatibility.SelectBranch(current, PlaybackMediaNamespace);
                for (OfficeXmlNode node = branch.FirstChild; node.Exists; node = node.NextSibling) {
                    if (node.Is(PlaybackMediaNamespace, "media")) return node;
                }
                for (OfficeXmlNode node = branch.LastChild; node.Exists; node = node.PreviousSibling) {
                    if (node.Is(mc, "AlternateContent")) pending.Push(node);
                }
            }
            return default;
        }

        /// <summary>Returns the exact embedded audio or video payload.</summary>
        public byte[] GetData() {
            PowerPointPartRef part = EmbeddedMediaPart;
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

        private OfficeXmlNode MediaApplicationProperties => XmlElement.Child(OfficeXmlNamespaces.PresentationML, "nvPicPr")
            .Child(OfficeXmlNamespaces.PresentationML, "nvPr");

        private PowerPointPartRef EmbeddedMediaPart {
            get {
                if (MediaReferenceId is not { Length: > 0 } id || !SlidePartRef.TryGetRelationship(id, out PowerPointRelationship relationship)
                    || relationship.IsExternal) return default;
                return OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type) is PlaybackMediaRelationshipType
                    or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio"
                    or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "video" ? relationship.TargetPart : default;
            }
        }

        /// <summary>Replaces the embedded audio or video payload.</summary>
        public void UpdateData(Stream media) {
            ArgumentNullException.ThrowIfNull(media);
            if (!media.CanRead) {
                throw new ArgumentException("Media stream must be readable.",
                    nameof(media));
            }
            PowerPointPartRef part = EmbeddedMediaPart;
            if (part.IsNone) throw new InvalidOperationException("The media shape has no embedded data relationship.");
            PowerPointPartRef slide = SlidePartRef;
            if (slide.Document?.TryUpdatePackageMedia(slide, part, media, PackageMediaReferences()) != true) {
                throw new InvalidOperationException("The media payload could not be edited.");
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

        internal static PowerPointMediaKind? ReadKind(OfficeXmlNode picture) {
            OfficeXmlNode properties = picture.Child(OfficeXmlNamespaces.PresentationML, "nvPicPr")
                .Child(OfficeXmlNamespaces.PresentationML, "nvPr");
            if (properties.Child(OfficeXmlNamespaces.DrawingML, "audioFile").Exists) return PowerPointMediaKind.Audio;
            return properties.Child(OfficeXmlNamespaces.DrawingML, "videoFile").Exists ? PowerPointMediaKind.Video : null;
        }
    }
}
