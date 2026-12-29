using System.Collections.ObjectModel;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        private const ushort RecordBlipCollection9ForWrite = 0x07F8;
        private const ushort RecordBlipEntity9AtomForWrite = 0x07F9;
        private const int MaximumPictureBulletBytes = 64 * 1024 * 1024;

        internal static bool TryRewriteDocumentPictureBullets(
            LegacyPptRecord document,
            LegacyPptWriterPictureBulletCatalog catalog, IReadOnlyCollection<ushort> removed, out byte[] bytes) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(catalog);
            bytes = document.CopyRecordBytes();
            if (document.Version != 0x0F) return false;
            LegacyPptRecord[] infoLists = document.Children.Where(record =>
                record.Type == RecordDocumentInfoList).ToArray();
            if (infoLists.Length > 1) return false;
            byte[]? collection = catalog.BuildCollectionRecord();
            byte[]? rewrittenInfo = null;
            if (infoLists.Length == 1) {
                if (!TryRewritePictureBulletInfoList(infoLists[0],
                        collection, removed, out rewrittenInfo)) return false;
            } else if (collection != null) {
                rewrittenInfo = BuildContainer(RecordDocumentInfoList,
                    instance: 0, new[] {
                        BuildContainer(RecordProgTags, instance: 0,
                            new[] {
                                BuildPictureBulletPpt9BinaryTag(collection)
                            })
                    });
            }
            if (rewrittenInfo == null) return true;

            var children = new List<byte[]>(document.Children.Count
                + (infoLists.Length == 0 ? 1 : 0));
            bool inserted = false;
            foreach (LegacyPptRecord child in document.Children) {
                if (infoLists.Length == 1
                    && ReferenceEquals(child, infoLists[0])) {
                    children.Add(rewrittenInfo);
                    inserted = true;
                    continue;
                }
                if (infoLists.Length == 0 && !inserted
                    && (child.Type == RecordHeadersFooters
                        || child.Type == RecordSlideListWithText
                            && child.Instance != 1
                        || child.Type == RecordEndDocumentAtom)) {
                    children.Add(rewrittenInfo);
                    inserted = true;
                }
                children.Add(child.CopyRecordBytes());
            }
            if (!inserted) children.Add(rewrittenInfo);
            bytes = BuildRecord(document.Version, document.Instance,
                document.Type, Concat(children));
            return true;
        }

        private static bool TryRewritePictureBulletInfoList(
            LegacyPptRecord infoList, byte[]? collection, IReadOnlyCollection<ushort> removed, out byte[] bytes) {
            bytes = infoList.CopyRecordBytes();
            if (infoList.Version != 0x0F || infoList.Instance != 0) {
                return false;
            }
            LegacyPptRecord[] tagLists = infoList.Children.Where(record =>
                record.Type == RecordProgTags).ToArray();
            if (tagLists.Length > 1) return false;
            byte[]? rewrittenTags = null;
            if (tagLists.Length == 1) {
                if (!TryRewritePictureBulletProgTags(tagLists[0],
                        collection, removed, out rewrittenTags)) return false;
            } else if (collection != null) {
                rewrittenTags = BuildContainer(RecordProgTags, instance: 0,
                    new[] {
                        BuildPictureBulletPpt9BinaryTag(collection)
                    });
            }
            if (rewrittenTags == null) return true;
            var children = new List<byte[]>(infoList.Children.Count
                + (tagLists.Length == 0 ? 1 : 0));
            foreach (LegacyPptRecord child in infoList.Children) {
                children.Add(tagLists.Length == 1
                    && ReferenceEquals(child, tagLists[0])
                        ? rewrittenTags
                        : child.CopyRecordBytes());
            }
            if (tagLists.Length == 0) children.Add(rewrittenTags);
            bytes = BuildRecord(infoList.Version, infoList.Instance,
                infoList.Type, Concat(children));
            return true;
        }

        private static bool TryRewritePictureBulletProgTags(
            LegacyPptRecord progTags, byte[]? collection, IReadOnlyCollection<ushort> removed, out byte[] bytes) {
            bytes = progTags.CopyRecordBytes();
            if (progTags.Version != 0x0F || progTags.Instance != 0) {
                return false;
            }
            LegacyPptRecord[] ppt9Tags = progTags.Children
                .Where(IsPpt9BinaryTag).ToArray();
            if (ppt9Tags.Length > 1) return false;
            byte[]? rewrittenPpt9 = null;
            if (ppt9Tags.Length == 1) {
                if (!TryRewritePictureBulletBinaryTag(ppt9Tags[0],
                        collection, removed, out rewrittenPpt9)) return false;
            } else if (collection != null) {
                rewrittenPpt9 = BuildPictureBulletPpt9BinaryTag(collection);
            }
            if (rewrittenPpt9 == null) return true;
            var children = new List<byte[]>(progTags.Children.Count
                + (ppt9Tags.Length == 0 ? 1 : 0));
            foreach (LegacyPptRecord child in progTags.Children) {
                children.Add(ppt9Tags.Length == 1
                    && ReferenceEquals(child, ppt9Tags[0])
                        ? rewrittenPpt9
                        : child.CopyRecordBytes());
            }
            if (ppt9Tags.Length == 0) children.Add(rewrittenPpt9);
            bytes = BuildRecord(progTags.Version, progTags.Instance,
                progTags.Type, Concat(children));
            return true;
        }

        private static bool TryRewritePictureBulletBinaryTag(
            LegacyPptRecord binaryTag, byte[]? collection, IReadOnlyCollection<ushort> removed, out byte[] bytes) {
            bytes = binaryTag.CopyRecordBytes();
            LegacyPptRecord[] blobs = binaryTag.Children.Where(record =>
                record.Type == RecordBinaryTagDataBlob).ToArray();
            if (binaryTag.Version != 0x0F || binaryTag.Instance != 0
                || blobs.Length != 1 || blobs[0].Version != 0
                || blobs[0].Instance != 0) return false;
            IReadOnlyList<LegacyPptRecord> records;
            try {
                byte[] source = blobs[0].CopyRecordBytes();
                records = LegacyPptRecordReader.ReadSequence(source, 8,
                    blobs[0].PayloadLength,
                    new LegacyPptImportOptions());
            } catch (Exception exception) when (exception
                is OfficeLimitExceededException or InvalidDataException or OverflowException
                    or ArgumentOutOfRangeException) {
                return false;
            }
            if (records.Count(record =>
                    record.Type == RecordBlipCollection9ForWrite) > 1) {
                return false;
            }
            var rewritten = new List<byte[]>(records.Count
                + (collection == null ? 0 : 1));
            LegacyPptRecord? existing = records.FirstOrDefault(record =>
                record.Type == RecordBlipCollection9ForWrite);
            if (collection != null && existing == null) rewritten.Add(collection);
            foreach (LegacyPptRecord record in records) {
                // Paragraphs refer to pictures by number, so the pictures of an existing collection stay ahead of new ones.
                if (!ReferenceEquals(record, existing)) {
                    rewritten.Add(record.CopyRecordBytes());
                    continue;
                }
                List<byte[]> pictures = record.Children
                    .Where(picture => !removed.Contains(picture.Instance))
                    .Select(picture => picture.CopyRecordBytes()).ToList();
                if (collection != null) pictures.Add(collection.Skip(8).ToArray());
                if (pictures.Count != 0) {
                    rewritten.Add(BuildRecord(record.Version, record.Instance, record.Type, Concat(pictures)));
                }
            }
            byte[] blob = BuildRecord(blobs[0].Version,
                blobs[0].Instance, blobs[0].Type, Concat(rewritten));
            var children = new List<byte[]>(binaryTag.Children.Count);
            foreach (LegacyPptRecord child in binaryTag.Children) {
                children.Add(ReferenceEquals(child, blobs[0])
                    ? blob
                    : child.CopyRecordBytes());
            }
            bytes = BuildRecord(binaryTag.Version, binaryTag.Instance,
                binaryTag.Type, Concat(children));
            return true;
        }

        private static byte[] BuildPictureBulletPpt9BinaryTag(
            byte[] collection) {
            byte[] name = BuildRecord(version: 0, instance: 0,
                RecordCString,
                System.Text.Encoding.Unicode.GetBytes(Ppt9TagName));
            byte[] data = BuildRecord(version: 0, instance: 0,
                RecordBinaryTagDataBlob, collection);
            return BuildContainer(RecordProgBinaryTag, instance: 0,
                new[] { name, data });
        }


        /// <summary>Reads the picture-bullet catalog of the presentation captured for the write.</summary>
        internal static bool TryReadPictureBulletCatalog(
            LegacyPptPackageView view,
            out LegacyPptWriterPictureBulletCatalog catalog,
            out string? reason) => TryReadPictureBulletCatalog(view, null,
                out catalog, out reason);

        /// <summary>
        /// Reads the picture-bullet catalog of the presentation captured for the write; with <paramref name="liveDocument"/>,
        /// its bullets are also found by the live document's elements.
        /// </summary>
        internal static bool TryReadPictureBulletCatalog(
            LegacyPptPackageView view, PowerPointDocument? liveDocument,
            out LegacyPptWriterPictureBulletCatalog catalog,
            out string? reason) => TryReadPictureBulletCatalog(view, liveDocument, omitUnsupported: false,
                out catalog, out reason);

        /// <summary>
        /// Reads the picture-bullet catalog; with <paramref name="omitUnsupported"/>, a bullet the format can't carry is
        /// recorded as omitted, so its paragraph keeps a plain bullet, and <paramref name="reason"/> names the first one.
        /// The pictures in <paramref name="existing"/> are in the presentation file already and keep their numbers.
        /// </summary>
        internal static bool TryReadPictureBulletCatalog(
            LegacyPptPackageView view, PowerPointDocument? liveDocument, bool omitUnsupported,
            out LegacyPptWriterPictureBulletCatalog catalog,
            out string? reason, IReadOnlyList<LegacyPptPictureBullet>? existing = null) {
            ArgumentNullException.ThrowIfNull(view);
            if (view.Presentation.IsNone) {
                catalog = LegacyPptWriterPictureBulletCatalog.Empty;
                reason = "The Open XML presentation has no presentation part.";
                return false;
            }
            var entries = new List<LegacyPptWriterPictureBulletEntry>();
            var byElement = new Dictionary<OfficeXmlNode,
                LegacyPptWriterPictureBulletEntry>();
            var byHash = new Dictionary<string,
                List<LegacyPptWriterPictureBulletEntry>>(
                StringComparer.Ordinal);
            foreach (LegacyPptPictureBullet picture in existing ?? Array.Empty<LegacyPptPictureBullet>()) {
                byte[] imageBytes = picture.ImageBytes;
                var entry = new LegacyPptWriterPictureBulletEntry(picture.Index, picture.PreferredBlipType,
                    picture.ContentType ?? string.Empty, imageBytes, blipRecord: null);
                entries.Add(entry);
                string key = PictureBulletKey(entry.ContentType, imageBytes);
                if (!byHash.TryGetValue(key, out List<LegacyPptWriterPictureBulletEntry>? matches)) {
                    byHash.Add(key, matches = new List<LegacyPptWriterPictureBulletEntry>());
                }
                matches.Add(entry);
            }
            var omitted = new HashSet<OfficeXmlNode>();
            string? omissionReason = null;
            foreach (LegacyPptPackageParts.Part part in view.PresentationParts) {
                LegacyPptPartView ownerPart = part.View;
                OfficeXmlNode root = part.ReadRoot();
                if (root.IsNone) continue;
                OfficeXmlNode liveRoot = default;
                foreach (OfficeXmlNode bullet in root.SchemaDescendants(A, "buBlip")) {
                    if (!IsTypedPictureBullet(bullet, root)) continue;
                    if (!TryReadPictureBullet(ownerPart, bullet,
                            entries, byHash,
                            out LegacyPptWriterPictureBulletEntry? entry,
                            out reason) || entry == null) {
                        if (!omitUnsupported) {
                            catalog = new LegacyPptWriterPictureBulletCatalog(
                                entries, byElement, view);
                            return false;
                        }
                        omissionReason ??= reason;
                        omitted.Add(bullet);
                    } else {
                        byElement.Add(bullet, entry);
                    }
                    if (liveDocument == null) continue;
                    if (liveRoot.IsNone) liveRoot = PowerPointPartRef.Package(liveDocument, ownerPart.Name).Root;
                    OfficeXmlNode live = FindAtSamePlace(root, bullet, liveRoot);
                    if (live.IsNone) continue;
                    if (entry == null) omitted.Add(live);
                    else if (!byElement.ContainsKey(live)) byElement.Add(live, entry);
                }
            }
            catalog = new LegacyPptWriterPictureBulletCatalog(entries,
                byElement, view, omitted);
            reason = omissionReason;
            return true;
        }

        // The element under otherRoot at the same child positions as element under root, or none.
        private static OfficeXmlNode FindAtSamePlace(OfficeXmlNode root,
            OfficeXmlNode element, OfficeXmlNode otherRoot) {
            if (otherRoot.IsNone) return default;
            var path = new Stack<int>();
            for (OfficeXmlNode current = element; current != root; current = current.Parent) {
                if (current.IsNone) return default;
                int index = 0;
                for (OfficeXmlNode sibling = current.PreviousSibling; !sibling.IsNone; sibling = sibling.PreviousSibling) index++;
                path.Push(index);
            }
            OfficeXmlNode found = otherRoot;
            while (path.Count > 0) {
                int index = path.Pop();
                OfficeXmlNode child = found.FirstChild;
                for (int position = 0; position < index && !child.IsNone; position++) child = child.NextSibling;
                if (child.IsNone) return default;
                found = child;
            }
            return found.Is(A, "buBlip") ? found : default;
        }

        private static bool IsTypedPictureBullet(OfficeXmlNode bullet, OfficeXmlNode root) {
            OfficeXmlNode properties = bullet.Parent;
            if (properties.NamespaceId != A) return false;
            OfficeXmlNode container = properties.Parent;
            if (properties.LocalName == "pPr") {
                if (!container.Is(A, "p")) return false;
                container = container.Parent;
                if (container.LocalName is not ("txBody" or "txPr" or "rich" or "t")) return false;
            } else {
                if (properties.LocalName is not ("defPPr" or "lvl1pPr" or "lvl2pPr" or "lvl3pPr" or
                    "lvl4pPr" or "lvl5pPr" or "lvl6pPr" or "lvl7pPr" or "lvl8pPr" or "lvl9pPr")) return false;
                if (!container.Is(A, "lstStyle") && !(container.NamespaceId == P && container.LocalName is
                    ("titleStyle" or "bodyStyle" or "otherStyle" or "defaultTextStyle"))) return false;
            }

            for (OfficeXmlNode ancestor = container; ancestor != root; ancestor = ancestor.Parent) {
                // NoProcess leaves compatibility branches and unknown markup in the part. These elements
                // are not schema paths to drawing text bodies and paragraph styles.
                if (ancestor.NamespaceId == P) {
                    if (ancestor.LocalName is not ("cSld" or "spTree" or "sp" or "grpSp" or "txBody" or "txStyles" or
                        "titleStyle" or "bodyStyle" or "otherStyle" or "defaultTextStyle" or "graphicFrame")) return false;
                } else if (ancestor.NamespaceId is not (A or OfficeXmlNamespaces.Chart or OfficeXmlNamespaces.ChartDrawing
                    or OfficeXmlNamespaces.Diagram or OfficeXmlNamespaces.SpreadsheetDrawing) &&
                    (ancestor.IsNone || !string.Equals(ancestor.NamespaceUri, root.NamespaceUri, StringComparison.Ordinal))) {
                    return false;
                }
            }
            return true;
        }

        private static bool TryReadPictureBullet(LegacyPptPartView ownerPart,
            OfficeXmlNode bullet,
            ICollection<LegacyPptWriterPictureBulletEntry> entries,
            IDictionary<string, List<LegacyPptWriterPictureBulletEntry>>
                byHash,
            out LegacyPptWriterPictureBulletEntry? entry,
            out string? reason) {
            entry = null;
            reason = null;
            OfficeXmlNode blip = bullet.Child(A, "blip");
            string? relationshipId = blip.IsNone ? null : blip.Attribute(R, "embed");
            if (HasAnyAttribute(bullet)
                || bullet.Children().Count != 1
                || blip.IsNone
                || !HasOnlyAttributes(blip, "embed")
                || HasChildElements(blip)
                || string.IsNullOrWhiteSpace(relationshipId)) {
                reason = "A picture bullet must contain exactly one unmodified embedded DrawingML blip.";
                return false;
            }
            LegacyPptPartView imagePart = default;
            if (ownerPart.TryGetRelationship(relationshipId, out LegacyPptRelationshipView relationship)
                && relationship.IsType(LegacyPptPackageView.ImageRelationshipType)) {
                imagePart = relationship.TargetPart;
            }
            if (imagePart.IsNone) {
                reason = "A picture bullet references a missing or non-image package part.";
                return false;
            }
            string contentType = imagePart.ContentType ?? string.Empty;
            if (!TryGetPictureBulletBlipType(contentType,
                    out byte preferredType)) {
                reason = $"Picture bullets do not support image content type '{contentType}' in classic binary PowerPoint.";
                return false;
            }
            byte[] imageBytes;
            try {
                imageBytes = imagePart.ReadBytes(MaximumPictureBulletBytes);
            } catch (InvalidDataException) {
                imageBytes = Array.Empty<byte>();
            }
            if (imageBytes.Length <= 0
                || imageBytes.Length > MaximumPictureBulletBytes) {
                reason = "A picture-bullet image is empty or exceeds the 64 MiB bounded binary-writing limit.";
                return false;
            }
            byte[] blipRecord;
            try {
                blipRecord = OfficeArtBlipStoreEntryWriter
                    .CreateBlipRecord(imageBytes, contentType);
            } catch (Exception exception) when (exception
                is NotSupportedException or ArgumentException
                    or InvalidDataException or OverflowException) {
                reason = exception.Message;
                return false;
            }
            string key = PictureBulletKey(contentType, imageBytes);
            if (byHash.TryGetValue(key,
                    out List<LegacyPptWriterPictureBulletEntry>? matches)) {
                entry = matches.FirstOrDefault(candidate => candidate
                    .ImageBytes.SequenceEqual(imageBytes));
            }
            if (entry != null) {
                entry.IsUsed = true;
                return true;
            }
            int index = 0;
            while (entries.Any(candidate => candidate.Index == index)) index++;
            if (index >= 0x81) {
                reason = "Classic binary PowerPoint supports at most 129 distinct PPT9 picture bullets.";
                return false;
            }
            entry = new LegacyPptWriterPictureBulletEntry(
                checked((ushort)index), preferredType,
                contentType, imageBytes, blipRecord) { IsUsed = true };
            entries.Add(entry);
            if (matches == null) {
                matches = new List<LegacyPptWriterPictureBulletEntry>();
                byHash.Add(key, matches);
            }
            matches.Add(entry);
            return true;
        }

        private static bool TryGetPictureBulletBlipType(
            string contentType, out byte value) {
            string normalized = contentType.Trim().ToLowerInvariant();
            if (normalized is "image/png" or "image/x-png") value = 0x06;
            else if (normalized is "image/jpeg" or "image/jpg") value = 0x05;
            else if (normalized is "image/x-emf" or "image/emf") value = 0x02;
            else if (normalized is "image/x-wmf" or "image/wmf") value = 0x03;
            else {
                value = 0;
                return false;
            }
            return true;
        }

        private static string PictureBulletKey(string contentType, byte[] imageBytes) =>
            contentType.ToLowerInvariant() + ":" + ComputePictureBulletHash(imageBytes);

        private static string ComputePictureBulletHash(byte[] bytes) {
            using SHA256 sha = SHA256.Create();
            return Convert.ToBase64String(sha.ComputeHash(bytes));
        }

        internal sealed class LegacyPptWriterPictureBulletCatalog {
            private readonly IReadOnlyDictionary<OfficeXmlNode,
                LegacyPptWriterPictureBulletEntry> _byElement;
            private readonly HashSet<OfficeXmlNode> _omitted;

            internal LegacyPptWriterPictureBulletCatalog(
                IEnumerable<LegacyPptWriterPictureBulletEntry> entries,
                IDictionary<OfficeXmlNode,
                    LegacyPptWriterPictureBulletEntry> byElement,
                LegacyPptPackageView? view = null,
                IEnumerable<OfficeXmlNode>? omitted = null) {
                _omitted = new HashSet<OfficeXmlNode>(omitted ?? Array.Empty<OfficeXmlNode>());
                Entries = new ReadOnlyCollection<
                    LegacyPptWriterPictureBulletEntry>(entries.ToArray());
                _byElement = new ReadOnlyDictionary<OfficeXmlNode,
                    LegacyPptWriterPictureBulletEntry>(
                    new Dictionary<OfficeXmlNode,
                        LegacyPptWriterPictureBulletEntry>(byElement));
                View = view;
            }

            internal static LegacyPptWriterPictureBulletCatalog Empty {
                get;
            } = new(Array.Empty<LegacyPptWriterPictureBulletEntry>(),
                new Dictionary<OfficeXmlNode,
                    LegacyPptWriterPictureBulletEntry>());

            /// <summary>The presentation the catalog was read from, whose elements it identifies; null when empty.</summary>
            internal LegacyPptPackageView? View { get; }

            internal IReadOnlyList<LegacyPptWriterPictureBulletEntry>
                Entries { get; }

            /// <summary>Whether the write left any picture bullet out.</summary>
            internal bool HasOmissions => _omitted.Count != 0;

            /// <summary>Whether the write left this picture bullet out; its paragraph keeps a plain bullet.</summary>
            internal bool IsOmitted(OfficeXmlNode bullet) => _omitted.Contains(bullet);

            /// <summary>This catalog with the bullets of <paramref name="copy"/> standing for the same ones in <paramref name="source"/>.</summary>
            internal LegacyPptWriterPictureBulletCatalog WithCopy(OfficeXmlNode source, OfficeXmlNode copy) {
                List<OfficeXmlNode> bullets = source.Descendants(LegacyPptXml.A, "buBlip").ToList();
                if (bullets.Count == 0) return this;
                List<OfficeXmlNode> copies = copy.Descendants(LegacyPptXml.A, "buBlip").ToList();
                var byElement = _byElement.ToDictionary(pair => pair.Key, pair => pair.Value);
                var omitted = new HashSet<OfficeXmlNode>(_omitted);
                for (int index = 0; index < bullets.Count && index < copies.Count; index++) {
                    if (_byElement.TryGetValue(bullets[index], out LegacyPptWriterPictureBulletEntry? entry)) {
                        byElement[copies[index]] = entry;
                    } else if (_omitted.Contains(bullets[index])) {
                        omitted.Add(copies[index]);
                    }
                }
                return new LegacyPptWriterPictureBulletCatalog(Entries, byElement, View, omitted);
            }

            internal bool TryGetIndex(OfficeXmlNode bullet,
                out ushort index) {
                if (_byElement.TryGetValue(bullet,
                        out LegacyPptWriterPictureBulletEntry? entry)) {
                    index = entry.Index;
                    return true;
                }
                index = ushort.MaxValue;
                return false;
            }

            /// <summary>Whether the presentation file does not hold all of these pictures yet.</summary>
            internal bool HasAddedEntries => Entries.Any(entry => entry.IsAdded);

            /// <summary>Gets the numbers of the pictures that paragraphs of the document model show.</summary>
            internal IReadOnlyList<ushort> UsedIndexes => Entries.Where(entry => entry.IsUsed).Select(entry => entry.Index).ToArray();

            /// <summary>Builds a collection of the pictures that the presentation file does not hold yet.</summary>
            internal byte[]? BuildCollectionRecord() => !HasAddedEntries
                ? null
                : BuildContainer(RecordBlipCollection9ForWrite, instance: 0,
                    Entries.Where(entry => entry.IsAdded).Select(entry => entry.BuildEntityRecord()));
        }

        internal sealed class LegacyPptWriterPictureBulletEntry {
            private readonly byte[] _imageBytes;
            private readonly byte[]? _blipRecord;

            internal LegacyPptWriterPictureBulletEntry(ushort index,
                byte preferredType, string contentType, byte[] imageBytes,
                byte[]? blipRecord) {
                Index = index;
                PreferredType = preferredType;
                ContentType = contentType;
                _imageBytes = imageBytes.ToArray();
                _blipRecord = blipRecord?.ToArray();
            }

            internal ushort Index { get; }
            internal byte PreferredType { get; }
            internal string ContentType { get; }
            internal byte[] ImageBytes => _imageBytes.ToArray();
            internal bool IsAdded => _blipRecord != null;

            /// <summary>Whether a paragraph of the document model shows the picture.</summary>
            internal bool IsUsed { get; set; }

            internal byte[] BuildEntityRecord() {
                if (_blipRecord == null) throw new InvalidOperationException("The picture is in the presentation file already.");
                var payload = new byte[checked(2 + _blipRecord.Length)];
                payload[0] = PreferredType;
                Buffer.BlockCopy(_blipRecord, 0, payload, 2,
                    _blipRecord.Length);
                return BuildRecord(version: 0, instance: Index,
                    RecordBlipEntity9AtomForWrite, payload);
            }
        }
    }
}
