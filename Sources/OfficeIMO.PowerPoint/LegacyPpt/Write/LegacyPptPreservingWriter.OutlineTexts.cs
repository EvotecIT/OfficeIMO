using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private const ushort RecordOutlineTextProps9 = 0x0FAE;
        private const ushort RecordOutlineTextPropsHeader9Atom = 0x0FAF;

        /// <summary>
        /// Takes the changes of titles and bodies whose text the document keeps in its slide list out of the slide's own edits.
        /// Only the ruler of such a text is with its shape, so the slide stays unchanged when nothing else was edited.
        /// </summary>
        private static void MoveOutlineTextEdits(LegacyPptRecord slide, LegacyPptSlideProjection projection,
            IDictionary<uint, ProjectedShapeEdit> edits, ICollection<OutlineTextEdit> outlineEdits) {
            foreach (LegacyPptRecord shape in slide.DescendantsAndSelf().Where(record => record.Type == OfficeArtSpContainer)) {
                LegacyPptRecord? reference = shape.Children.FirstOrDefault(child => child.Type == OfficeArtClientTextbox)?
                    .Children.FirstOrDefault(child => child.Type == RecordOutlineTextRef);
                LegacyPptRecord? fsp = shape.Children.FirstOrDefault(child => child.Type == OfficeArtFsp);
                if (reference == null || fsp == null || !edits.TryGetValue(fsp.ReadUInt32(0), out ProjectedShapeEdit? edit)
                    || edit.TextReplacement == null && edit.TextPatch == null) continue;
                outlineEdits.Add(new OutlineTextEdit(projection.PersistId, projection.SlideId, reference.ReadInt32(0),
                    edit.TextReplacement, edit.TextPatch));
                if (edit.TextPatch?.ChangesRuler == true) edit.RulerPatch = edit.TextPatch;
                edit.TextReplacement = null;
                edit.TextPatch = null;
                if (!edit.HasChanges) edits.Remove(fsp.ReadUInt32(0));
            }
        }

        private static bool TryRewriteOutlineTexts(LegacyPptPackage package, byte[]? currentDocumentBytes,
            IReadOnlyCollection<OutlineTextEdit> edits, out byte[] bytes) {
            bytes = currentDocumentBytes ?? package.PersistObjects[package.DocumentPersistId].RecordBytes;
            LegacyPptRecord document = LegacyPptRecordReader.ReadSingle(bytes, 0, new LegacyPptImportOptions());
            LegacyPptRecord? slideList = document.Children.FirstOrDefault(child =>
                child.Type == RecordSlideListWithText && child.Instance == 0);
            if (slideList == null) return false;
            var children = new List<byte[]>(slideList.Children.Count);
            var text = new List<LegacyPptRecord>();
            var pending = edits.ToDictionary(edit => (edit.SlidePersistId, edit.Index));
            var styles9 = new List<(OutlineTextEdit Edit, uint TextType)>();
            uint slidePersistId = 0;
            int textIndex = -1;
            bool FlushText() {
                if (text.Count == 0) return true;
                if (pending.TryGetValue((slidePersistId, textIndex), out OutlineTextEdit? edit)) {
                    List<byte[]> rewritten;
                    if (edit.Patch != null
                            ? !edit.Patch.TryApply(text, includeRuler: false, out rewritten)
                            : !TryReplaceText(text, edit.Replacement!, out rewritten)) return false;
                    children.AddRange(rewritten);
                    if (edit.Patch?.ChangesExtendedStyle == true) styles9.Add((edit, text[0].ReadUInt32(0)));
                    pending.Remove((slidePersistId, textIndex));
                } else {
                    children.AddRange(text.Select(record => record.CopyRecordBytes()));
                }
                text.Clear();
                return true;
            }
            foreach (LegacyPptRecord record in slideList.Children) {
                if (record.Type is RecordSlidePersistAtom or RecordTextHeader) {
                    if (!FlushText()) return false;
                    if (record.Type == RecordSlidePersistAtom) {
                        slidePersistId = record.ReadUInt32(0);
                        textIndex = -1;
                    } else {
                        textIndex++;
                    }
                }
                if (record.Type == RecordSlidePersistAtom || textIndex < 0) children.Add(record.CopyRecordBytes());
                else text.Add(record);
            }
            if (!FlushText() || pending.Count > 0) return false;
            byte[] rewrittenList = BuildRecord(slideList.Version, slideList.Instance, slideList.Type, Concat(children));
            bytes = BuildRecord(document.Version, document.Instance, document.Type, Concat(document.Children.Select(child =>
                ReferenceEquals(child, slideList) ? rewrittenList : child.CopyRecordBytes())));
            return styles9.Count == 0 || LegacyPptWriter.TryRewriteDocumentPpt9Tag(
                LegacyPptRecordReader.ReadSingle(bytes, 0, new LegacyPptImportOptions()),
                records => RewriteOutlineStyles9(records, styles9), out bytes);
        }

        /// <summary>Gives outline texts new numbering and picture bullets, which the document lists by slide and text.</summary>
        private static IReadOnlyList<byte[]>? RewriteOutlineStyles9(IReadOnlyList<LegacyPptRecord> records,
            IReadOnlyList<(OutlineTextEdit Edit, uint TextType)> edits) {
            LegacyPptRecord[] containers = records.Where(record => record.Type == RecordOutlineTextProps9).ToArray();
            if (containers.Length > 1) return null;
            var entries = new List<byte[]>();
            var pending = edits.ToDictionary(item => (item.Edit.SlideId, item.Edit.Index));
            IReadOnlyList<LegacyPptRecord> originals = containers.FirstOrDefault()?.Children ?? Array.Empty<LegacyPptRecord>();
            for (int index = 0; index < originals.Count; index++) {
                LegacyPptRecord header = originals[index];
                LegacyPptRecord? style = index + 1 < originals.Count ? originals[index + 1] : null;
                if (header.Type == RecordOutlineTextPropsHeader9Atom && header.PayloadLength >= 8
                    && style?.Type == RecordStyleTextProp9Atom
                    && pending.TryGetValue((header.ReadUInt32(0), header.Instance), out (OutlineTextEdit Edit, uint TextType) edit)) {
                    if (!IsShownStyle9(style)) return null;
                    if (edit.Edit.Patch!.ExtendedStyle is { } replacement) {
                        entries.Add(header.CopyRecordBytes());
                        entries.Add(replacement);
                    }
                    pending.Remove((header.ReadUInt32(0), header.Instance));
                    index++;
                    continue;
                }
                entries.Add(header.CopyRecordBytes());
            }
            foreach ((OutlineTextEdit edit, uint textType) in pending.Values) {
                if (edit.Patch!.ExtendedStyle is not { } added) continue;
                var header = new byte[8];
                WriteUInt32(header, 0, edit.SlideId);
                WriteUInt32(header, 4, textType);
                entries.Add(BuildRecord(version: 0, checked((ushort)edit.Index), RecordOutlineTextPropsHeader9Atom, header));
                entries.Add(added);
            }
            // The list is the last of these records.
            List<byte[]> result = records.Where(record => record.Type != RecordOutlineTextProps9)
                .Select(record => record.CopyRecordBytes()).ToList();
            if (entries.Count > 0) result.Add(BuildRecord(version: 0x0F, instance: 0, RecordOutlineTextProps9, Concat(entries)));
            return result;
        }

        private sealed class OutlineTextEdit {
            internal OutlineTextEdit(uint slidePersistId, uint slideId, int index, LegacyPptTextReplacement? replacement, TextPatch? patch) {
                SlidePersistId = slidePersistId;
                SlideId = slideId;
                Index = index;
                Replacement = replacement;
                Patch = patch;
            }

            internal uint SlidePersistId { get; }

            internal uint SlideId { get; }

            internal int Index { get; }

            /// <summary>Gets the changed text when its original records can carry it.</summary>
            internal LegacyPptTextReplacement? Replacement { get; }

            /// <summary>Gets what changed about the text when that goes beyond the characters.</summary>
            internal TextPatch? Patch { get; }
        }
    }
}
