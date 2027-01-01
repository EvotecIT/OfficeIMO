using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        /// <summary>
        /// Rewrites the records the document keeps for PowerPoint 2000. <paramref name="rewrite"/> gets the records there are,
        /// which can be none, and returns the new ones, or null when it can't change them. Everything around them stays.
        /// </summary>
        internal static bool TryRewriteDocumentPpt9Tag(LegacyPptRecord document,
            Func<IReadOnlyList<LegacyPptRecord>, IReadOnlyList<byte[]>?> rewrite, out byte[] bytes) {
            bytes = document.CopyRecordBytes();
            if (document.Version != 0x0F
                || !TryFindOnly(document, record => record.Type == RecordDocumentInfoList, out LegacyPptRecord? infoList)
                || !TryFindOnly(infoList, record => record.Type == RecordProgTags, out LegacyPptRecord? tags)
                || !TryFindOnly(tags, IsPpt9BinaryTag, out LegacyPptRecord? tag)
                || !TryFindOnly(tag, record => record.Type == RecordBinaryTagDataBlob, out LegacyPptRecord? blob)
                || tag != null && blob == null || blob != null && (blob.Version != 0 || blob.Instance != 0)) return false;
            IReadOnlyList<LegacyPptRecord> records = Array.Empty<LegacyPptRecord>();
            if (blob != null) {
                try {
                    records = LegacyPptRecordReader.ReadSequence(blob.CopyRecordBytes(), 8, blob.PayloadLength, new LegacyPptImportOptions());
                } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException
                                                        or OverflowException or ArgumentOutOfRangeException) {
                    return false;
                }
            }
            IReadOnlyList<byte[]>? rewritten = rewrite(records);
            if (rewritten == null) return false;
            if (blob == null && rewritten.Count == 0) return true;

            byte[] data = BuildRecord(version: 0, instance: 0, RecordBinaryTagDataBlob, Concat(rewritten));
            byte[] newTag = tag != null ? ReplaceChild(tag, blob, data)
                : BuildContainer(RecordProgBinaryTag, instance: 0, new[] {
                    BuildRecord(version: 0, instance: 0, RecordCString, System.Text.Encoding.Unicode.GetBytes(Ppt9TagName)), data
                });
            byte[] newTags = tags != null ? ReplaceChild(tags, tag, newTag)
                : BuildContainer(RecordProgTags, instance: 0, new[] { newTag });
            byte[] newInfoList = infoList != null ? ReplaceChild(infoList, tags, newTags)
                : BuildContainer(RecordDocumentInfoList, instance: 0, new[] { newTags });
            if (infoList != null) {
                bytes = ReplaceChild(document, infoList, newInfoList);
                return true;
            }
            var children = new List<byte[]>(document.Children.Count + 1);
            bool inserted = false;
            foreach (LegacyPptRecord child in document.Children) {
                if (!inserted && (child.Type == RecordHeadersFooters
                        || child.Type == RecordSlideListWithText && child.Instance != 1
                        || child.Type == RecordEndDocumentAtom)) {
                    children.Add(newInfoList);
                    inserted = true;
                }
                children.Add(child.CopyRecordBytes());
            }
            if (!inserted) children.Add(newInfoList);
            bytes = BuildRecord(document.Version, document.Instance, document.Type, Concat(children));
            return true;
        }

        /// <summary>Finds the one matching container in another, which can have none but not several.</summary>
        private static bool TryFindOnly(LegacyPptRecord? parent, Func<LegacyPptRecord, bool> matches, out LegacyPptRecord? found) {
            found = null;
            if (parent == null) return true;
            if (parent.Version != 0x0F) return false;
            LegacyPptRecord[] records = parent.Children.Where(matches).Take(2).ToArray();
            found = records.FirstOrDefault();
            return records.Length < 2;
        }

        /// <summary>Gives a container new bytes for one of its children, or a new last child.</summary>
        private static byte[] ReplaceChild(LegacyPptRecord parent, LegacyPptRecord? child, byte[] replacement) {
            var children = parent.Children.Select(item => ReferenceEquals(item, child) ? replacement : item.CopyRecordBytes()).ToList();
            if (child == null) children.Add(replacement);
            return BuildRecord(parent.Version, parent.Instance, parent.Type, Concat(children));
        }
    }
}
