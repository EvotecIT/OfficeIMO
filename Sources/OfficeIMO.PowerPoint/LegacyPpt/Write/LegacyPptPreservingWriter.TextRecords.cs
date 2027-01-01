using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private const ushort RecordTextBookmarkAtom = 0x0FA7;
        private const uint SpecialInfoSpelling = 1U << 0;
        private const uint SpecialInfoLanguage = 1U << 1;
        private const uint SpecialInfoAlternativeLanguage = 1U << 2;
        private const uint SpecialInfoExtension = 1U << 5;
        private const uint SpecialInfoBidirectional = 1U << 6;
        private const uint SpecialInfoSmartTags = 1U << 9;

        /// <summary>Returns the text change when it left the formatting and the links of the text as they were.</summary>
        private static LegacyPptTextReplacement? CreateTextReplacement(LegacyPptProjectedShape current,
            LegacyPptShapeProjection original, bool sameFormatting,
            LegacyPptWriter.LegacyPptWriterShapeInteractions interactions) {
            LegacyPptTextLayout? layout = LegacyPptTextLayout.Create(current);
            if (layout == null || original.TextLayout == null) return null;
            LegacyPptTextReplacement? replacement = original.TextLayout.CompareWith(layout, sameFormatting);
            // The links go with the text they were on, unless the new text has links of its own.
            return replacement?.ReplacesAll == true && (interactions.TextInteractions.Count > 0
                    || original.TextInteractions.Count > 0 && !original.CanEditInteractions)
                ? null
                : replacement;
        }

        private static string DescribeRefusal(int slideNumber, PowerPointShape shape, string reason) =>
            $"Slide {slideNumber}, shape \"{shape.Name}\": {reason}.";

        private static string DescribeUnmappedChange(PowerPointDocument presentation,
            LegacyPptProjectionMap projectionMap, string? changedSlide) {
            int index = presentation.Slides.ToList().FindIndex(slide =>
                string.Equals(slide.PartRef.Name, changedSlide, StringComparison.Ordinal));
            if (index < 0) return "The change is in a master, layout, theme or another part shared by the slides.";
            PowerPointSlide slide = presentation.Slides[index];
            string[] tables = slide.Shapes.OfType<PowerPointTable>().Select(table => "\"" + table.Name + "\"").ToArray();
            return projectionMap.TryGetSlide(slide, out LegacyPptSlideProjection? projection) && projection != null
                && LegacyPptWriter.FlattenShapeTreeForWrite(slide.Shapes, out _).Count() != projection.Shapes.Count
                    ? $"Slide {index + 1} has shapes that were added or removed."
                    : $"Slide {index + 1} has a change other than to the position, size, text or formatting of its shapes"
                        + (tables.Length == 0 ? "." : $", such as to the rows, columns, merged cells or style options of table {string.Join(", ", tables)}.");
        }

        /// <summary>
        /// Writes changed text into its original records. Styles, language, fields and links keep their bytes apart from the
        /// character counts and positions, so formatting that has no counterpart in the document model stays as well.
        /// </summary>
        private static bool TryReplaceText(IReadOnlyList<LegacyPptRecord> records, LegacyPptTextReplacement replacement,
            out List<byte[]> result) {
            result = new List<byte[]>(records.Count + 1);
            LegacyPptRecord[] texts = records.Where(record => record.Type is RecordTextChars or RecordTextBytes).ToArray();
            if (texts.Length > 1
                || records.Count(record => record.Type == RecordStyleTextPropAtomForPreservation) > 1
                || records.Count(record => record.Type == RecordTextSpecialInfoAtomForPreservation) > 1) return false;
            string raw = texts.Length == 0 ? string.Empty
                : texts[0].Type == RecordTextChars ? texts[0].ReadUtf16Text() : texts[0].ReadLowByteUnicodeText();
            string content = raw.TrimEnd('\0');
            if (!string.Equals(NormalizeLogicalText(content), NormalizeLogicalText(replacement.OriginalText),
                    StringComparison.Ordinal)) return false;
            byte[] text = BuildTextRecord(texts.Length == 0 ? null : texts[0],
                NormalizeLogicalText(replacement.CurrentText).Replace("\n", "\r") + raw.Substring(content.Length));
            bool wroteText = false;
            foreach (LegacyPptRecord record in records) {
                if (record.Type is RecordTextChars or RecordTextBytes) {
                    result.Add(text);
                    wroteText = true;
                } else if (record.Type == RecordTextHeader && texts.Length == 0) {
                    result.Add(record.CopyRecordBytes());
                    result.Add(text);
                    wroteText = true;
                } else if (record.Type == RecordStyleTextPropAtomForPreservation) {
                    result.Add(ReplaceStyleCounts(record, replacement));
                } else if (record.Type == RecordTextSpecialInfoAtomForPreservation) {
                    result.Add(ReplaceSpecialInfoCounts(record, replacement));
                } else if (LegacyPptWriter.IsTextMetaCharacterRecord(record.Type)) {
                    // A field that was part of replaced text is gone with it.
                    if (!replacement.ReplacesAll) result.Add(ReplacePositions(record, replacement, count: 1));
                } else if (record.Type == RecordTextBookmarkAtom) {
                    byte[] bookmark = ReplacePositions(record, replacement, count: 2);
                    if (replacement.ReplacesAll) {
                        // Nothing of the marked text is left, so the bookmark marks what took its place.
                        WriteInt32(bookmark, 8, 0);
                        WriteInt32(bookmark, 12, record.ReadInt32(4) == 0 ? 0 : replacement.CurrentText.Length);
                    }
                    result.Add(bookmark);
                } else if (record.Type == RecordTextInteractiveInfoAtom) {
                    if (!replacement.ReplacesAll) result.Add(ReplacePositions(record, replacement, count: 2));
                } else if (record.Type != RecordInteractiveInfo || !replacement.ReplacesAll) {
                    result.Add(record.CopyRecordBytes());
                }
            }
            return wroteText;
        }

        private static bool TryReplaceTextBoxText(LegacyPptRecord textbox, LegacyPptTextReplacement replacement,
            out byte[] bytes) {
            bool replaced = TryReplaceText(textbox.Children, replacement, out List<byte[]> children);
            bytes = replaced
                ? BuildRecord(textbox.Version, textbox.Instance, textbox.Type, Concat(children))
                : textbox.CopyRecordBytes();
            return replaced;
        }

        private static byte[] BuildTextRecord(LegacyPptRecord? source, string text) =>
            source?.Type == RecordTextBytes && text.All(character => character <= byte.MaxValue)
                ? BuildRecord(source.Version, source.Instance, RecordTextBytes,
                    text.Select(character => unchecked((byte)character)).ToArray())
                : BuildRecord(source?.Version ?? 0, source?.Instance ?? 0, RecordTextChars,
                    System.Text.Encoding.Unicode.GetBytes(text));

        private static byte[] ReplaceStyleCounts(LegacyPptRecord record, LegacyPptTextReplacement replacement) {
            byte[] source = record.CopyRecordBytes();
            var cursor = new LegacyPptTextPropertyCursor(record, "StyleTextPropAtom");
            using var payload = new MemoryStream(record.PayloadLength);
            ReplaceRunCounts(cursor, replacement, payload, source, () => LegacyPptTextPropertyReader.ReadParagraphException(
                cursor, 0, 0, cursor.ReadUInt16(), null, null, allowRulerFields: false, out _));
            using var characters = new MemoryStream();
            ReplaceRunCounts(cursor, replacement, characters, source, () => LegacyPptTextPropertyReader.ReadCharacterException(
                cursor, 0, 0, string.Empty, null, null, out _));
            if (replacement.ClearsCharacterFormatting) {
                WriteUInt32ToStream(payload, checked((uint)replacement.CurrentText.Length + 1U));
                WriteUInt32ToStream(payload, 0);
            } else {
                characters.WriteTo(payload);
            }
            if (!cursor.IsAtEnd) throw new InvalidDataException("The text style has bytes after its character runs.");
            return BuildRecord(record.Version, record.Instance, record.Type, payload.ToArray());
        }

        private static void ReplaceRunCounts(LegacyPptTextPropertyCursor cursor, LegacyPptTextReplacement replacement,
            Stream target, byte[] source, Action readFormatting) {
            int end = checked(replacement.OriginalText.Length + 1);
            for (int position = 0; position < end;) {
                int next = ReadRunEnd(cursor, position, end);
                int start = cursor.Offset;
                readFormatting();
                int count = replacement.Map(next) - replacement.Map(position);
                if (count > 0) {
                    WriteUInt32ToStream(target, checked((uint)count));
                    // The record header precedes the payload that the cursor counts in.
                    target.Write(source, 8 + start, cursor.Offset - start);
                }
                position = next;
            }
        }

        private static int ReadRunEnd(LegacyPptTextPropertyCursor cursor, int position, int end) {
            uint count = cursor.ReadUInt32();
            if (count == 0 || count > (uint)(end - position)) {
                throw new InvalidDataException("A text run does not match its text.");
            }
            return position + (int)count;
        }

        private static byte[] ReplaceSpecialInfoCounts(LegacyPptRecord record, LegacyPptTextReplacement replacement) {
            byte[] source = record.CopyRecordBytes();
            var cursor = new LegacyPptTextPropertyCursor(record, "TextSpecialInfoAtom");
            using var payload = new MemoryStream(record.PayloadLength);
            int end = checked(replacement.OriginalText.Length + 1);
            for (int position = 0; position < end;) {
                int next = ReadRunEnd(cursor, position, end);
                uint masks = cursor.ReadUInt32();
                int spelling = cursor.Offset;
                if ((masks & SpecialInfoSpelling) != 0) cursor.Skip(2);
                int properties = cursor.Offset;
                if ((masks & SpecialInfoLanguage) != 0) cursor.Skip(2);
                if ((masks & SpecialInfoAlternativeLanguage) != 0) cursor.Skip(2);
                if ((masks & SpecialInfoBidirectional) != 0) cursor.Skip(2);
                if ((masks & SpecialInfoExtension) != 0) cursor.Skip(4);
                int smartTags = cursor.Offset;
                if ((masks & SpecialInfoSmartTags) != 0) {
                    cursor.Skip(checked((int)cursor.ReadUInt32() * 4));
                }
                int count = replacement.Map(next) - replacement.Map(position);
                if (count > 0) {
                    // New text has not been through the spelling checker, and is not what a smart tag recognized.
                    bool changed = replacement.Touches(position, next);
                    WriteUInt32ToStream(payload, checked((uint)count));
                    WriteUInt32ToStream(payload, changed ? masks & ~SpecialInfoSmartTags : masks);
                    if (changed && properties > spelling) WriteUInt16ToStream(payload, 0);
                    else payload.Write(source, 8 + spelling, properties - spelling);
                    payload.Write(source, 8 + properties, (changed ? smartTags : cursor.Offset) - properties);
                }
                position = next;
            }
            if (!cursor.IsAtEnd) throw new InvalidDataException("The text language has bytes after its runs.");
            return BuildRecord(record.Version, record.Instance, record.Type, payload.ToArray());
        }

        private static byte[] ReplacePositions(LegacyPptRecord record, LegacyPptTextReplacement replacement, int count) {
            byte[] bytes = record.CopyRecordBytes();
            for (int index = 0; index < count; index++) {
                WriteInt32(bytes, 8 + index * 4, replacement.Map(record.ReadInt32(index * 4)));
            }
            return bytes;
        }
    }
}
