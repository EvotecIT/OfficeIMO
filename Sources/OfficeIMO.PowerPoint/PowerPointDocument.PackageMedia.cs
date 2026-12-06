using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        // OPC stores a file path verbatim. While editing, keep the Uri supplied by the caller as an absolute file URI.
        private Dictionary<(string Part, string Id), Uri>? _authoredMediaFileUris;

        internal static bool IsImplicitMediaFileUri(Uri uri) =>
            uri.IsFile && !uri.OriginalString.StartsWith("file:", StringComparison.OrdinalIgnoreCase);

        internal Uri? GetAuthoredMediaFileUri(string part, string id, string target) =>
            _authoredMediaFileUris != null && _authoredMediaFileUris.TryGetValue((part, id), out Uri? uri)
                && string.Equals(uri.OriginalString, target, StringComparison.Ordinal) ? uri : null;

        internal void RecordAuthoredMediaUri(string part, string id, Uri? uri) {
            if (uri != null && IsImplicitMediaFileUri(uri)) {
                (_authoredMediaFileUris ??= new())[(part, id)] = uri;
            } else {
                _authoredMediaFileUris?.Remove((part, id));
            }
        }

        /// <summary>Creates the playback references and the poster of a media frame.</summary>
        internal (string File, string Playback, string Poster) AddPackageMediaParts(OpenXml.PowerPointPartRef slide,
            string fileReferenceType, Uri? source, Stream? media, string? contentType, string? suffix,
            byte[] poster, string posterContentType, string posterExtension, bool rootedPoster) {
            OfficeOpcEditablePackage package = GetPackage(edit: true) ?? throw new InvalidOperationException("The presentation can't be edited.");
            string slidePart = slide.Name;
            OfficeXmlTree relationships = package.GetRelationships(slidePart);
            long nextRelationship = 1;
            HashSet<string> used = ReadPackageRelationshipIds(relationships);
            string fileId = ReserveSlideRelationshipId(used, ref nextRelationship);
            string playbackId = source != null ? fileId : ReserveSlideRelationshipId(used, ref nextRelationship);
            string? mediaPart = source == null ? NextPackageMediaPart(package, contentType!, suffix!) : null;
            string target = mediaPart ?? PowerPointHyperlinkResolver.TargetText(source!);
            if (mediaPart != null) StoreMediaPayload(package, mediaPart, contentType!, media!);
            try {
                package.AddRelationship(slidePart, fileReferenceType, target, external: source != null, id: fileId);
                if (mediaPart != null) package.AddRelationship(slidePart, PowerPointMedia.PlaybackMediaRelationshipType, target, id: playbackId);
                if (!TryAddPackageImagePart(slidePart, poster, posterContentType, posterExtension, out string posterId, out _, out _, reuse: false, rootedTarget: rootedPoster))
                    throw new InvalidOperationException("The presentation can't store the media poster.");
                _rootedAuthoringTargets |= rootedPoster;
                RecordAuthoredMediaUri(slidePart, fileId, source);
                InvalidatePackageRelationships();
                MarkPackageEdited();
                return (fileId, playbackId, posterId);
            } catch {
                int file = FindRelationship(relationships, fileId);
                if (file != OfficeXmlTree.NoNode) relationships.Remove(file);
                if (mediaPart != null) {
                    int playback = FindRelationship(relationships, playbackId);
                    if (playback != OfficeXmlTree.NoNode) relationships.Remove(playback);
                    package.DeletePart(mediaPart);
                }
                InvalidatePackageRelationships();
                throw;
            }
        }

        private static void StoreMediaPayload(OfficeOpcEditablePackage package, string part, string contentType, Stream media) {
            if (media.CanSeek) {
                media.Position = 0;
                if (media.Length <= PowerPointMedia.MaximumBufferedPayloadBytes) {
                    package.CreateBinaryPart(part, contentType, OfficeStreamReader.ReadRemainingBytes(media, PowerPointMedia.MaximumBufferedPayloadBytes));
                    return;
                }
            }
            package.CreateStagedBinaryPart(part, contentType, media);
        }
    }
}
