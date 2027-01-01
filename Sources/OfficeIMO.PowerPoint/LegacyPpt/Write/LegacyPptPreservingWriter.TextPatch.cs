using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private const ushort RecordStyleTextProp9Atom = 0x0FAC;

        /// <summary>
        /// The difference between a text as it was loaded and as it is now, applied to its original records. Both states are
        /// built by the writer, so a property only counts as changed when the document model changed it, and everything the
        /// model has no counterpart for keeps the value it has in the file.
        /// </summary>
        private sealed class TextPatch {
            private const uint RulerLevelCount = 1U << 1;
            private const uint SpecialInfoSpellingMask = SpecialInfoSpelling;
            private readonly LegacyPptWriter.LegacyPptWriterTextBoxContent _before;
            private readonly LegacyPptWriter.LegacyPptWriterTextBoxContent _after;
            private readonly LegacyPptTextCorrespondence _map;
            private readonly IReadOnlyList<LinkTarget>? _links;

            /// <param name="before">The text as it was loaded.</param>
            /// <param name="after">The text as it is now.</param>
            /// <param name="links">The links as they are now, or null to keep the original ones on their text.</param>
            internal TextPatch(LegacyPptWriter.LegacyPptWriterTextBoxContent before,
                LegacyPptWriter.LegacyPptWriterTextBoxContent after, IReadOnlyList<LinkTarget>? links) {
                _before = before;
                _after = after;
                _links = links;
                _map = new LegacyPptTextCorrespondence(before.Text, after.Text);
                ChangesExtendedStyle = !RecordsEqual(before.Style9Record, after.Style9Record);
                ChangesRuler = !RecordsEqual(before.RulerRecord, after.RulerRecord);
            }

            /// <summary>Gets whether numbering or picture bullets changed, which extended records hold.</summary>
            internal bool ChangesExtendedStyle { get; }

            /// <summary>Gets the extended records of the text as it is now, or null when it needs none.</summary>
            internal byte[]? ExtendedStyle => _after.Style9Record;

            /// <summary>Gets whether margins, indents or tab stops changed, which the ruler of the text box holds.</summary>
            internal bool ChangesRuler { get; }

            /// <summary>Rewrites the records of a text, which are those of its text box or of its place in the outline.</summary>
            internal bool TryApply(IReadOnlyList<LegacyPptRecord> records, bool includeRuler, out List<byte[]> result) {
                result = new List<byte[]>(records.Count + 4);
                LegacyPptRecord[] texts = records.Where(record => record.Type is RecordTextChars or RecordTextBytes).ToArray();
                LegacyPptRecord? header = records.FirstOrDefault(record => record.Type == RecordTextHeader);
                LegacyPptRecord? style = Single(records, RecordStyleTextPropAtomForPreservation, out bool repeatsStyle);
                LegacyPptRecord? specialInfo = Single(records, RecordTextSpecialInfoAtomForPreservation, out bool repeatsSpecialInfo);
                if (texts.Length > 1 || texts.Length == 0 && header == null || repeatsStyle || repeatsSpecialInfo) return false;
                LegacyPptRecord? text = texts.FirstOrDefault();
                // The place of too many letters is unknown, and what the document model does not show about them would be lost.
                if (!_map.IsComplete) return false;
                string stored = text == null ? string.Empty
                    : text.Type == RecordTextChars ? text.ReadUtf16Text() : text.ReadLowByteUnicodeText();
                // The document model shows some characters in another form, but each of them is still one character.
                string raw = stored.TrimEnd('\0'), padding = stored.Substring(raw.Length);
                if (raw.Length != _before.Text.Length || raw.IndexOf('\0') >= 0) return false;
                for (int index = 0; index < raw.Length; index++) {
                    if ((raw[index] is '\r' or '\n') != (_before.Text[index] == '\r')) return false;
                }
                if (!TryBuildFields(records, out Dictionary<LegacyPptRecord, byte[]> fields, out List<byte[]> newFields)
                    || !TryBuildLinks(records, out Dictionary<LegacyPptRecord, byte[]> links, out List<byte[]> newLinks)) return false;
                byte[]? styleRecord = BuildStyle(style);
                byte[]? specialInfoRecord = BuildSpecialInfo(specialInfo);
                byte[]? textRecord = text != null && string.Equals(_before.Text, _after.Text, StringComparison.Ordinal)
                    ? text.CopyRecordBytes()
                    : text == null && _after.Text.Length == 0 ? null : BuildTextRecord(text, BuildText(raw) + padding);
                LegacyPptRecord textPlace = text ?? header!;
                foreach (LegacyPptRecord record in records) {
                    if (ReferenceEquals(record, textPlace)) {
                        if (text == null) result.Add(record.CopyRecordBytes());
                        if (textRecord != null) result.Add(textRecord);
                        if (style == null && styleRecord != null) result.Add(styleRecord);
                        result.AddRange(newFields);
                        if (specialInfo == null && specialInfoRecord != null) result.Add(specialInfoRecord);
                    } else if (ReferenceEquals(record, style)) {
                        if (styleRecord != null) result.Add(styleRecord);
                    } else if (ReferenceEquals(record, specialInfo)) {
                        if (specialInfoRecord != null) result.Add(specialInfoRecord);
                    } else if (LegacyPptWriter.IsTextMetaCharacterRecord(record.Type)) {
                        if (fields.TryGetValue(record, out byte[]? field)) result.Add(field);
                    } else if (record.Type is RecordInteractiveInfo or RecordTextInteractiveInfoAtom) {
                        if (links.TryGetValue(record, out byte[]? link)) result.Add(link);
                    } else if (record.Type == RecordTextBookmarkAtom) {
                        result.Add(WithRange(record, _map.MapRange(record.ReadInt32(0), record.ReadInt32(4))));
                    } else {
                        result.Add(record.CopyRecordBytes());
                    }
                }
                result.AddRange(newLinks);
                if (!includeRuler || !ChangesRuler) return true;
                return TryApplyRuler(result, out result);
            }

            /// <summary>Rewrites the ruler among the records of a text box and keeps the other records.</summary>
            internal bool TryApplyRuler(IReadOnlyList<byte[]> records, out List<byte[]> result) {
                result = new List<byte[]>(records);
                int index = result.FindIndex(record => (record[2] | record[3] << 8) == RecordTextRulerAtomForPreservation);
                if (index >= 0 && result.FindIndex(index + 1, record =>
                        (record[2] | record[3] << 8) == RecordTextRulerAtomForPreservation) >= 0) return false;
                LegacyPptTextPropertySet original = ReadRuler(index < 0 ? null : result[index]);
                LegacyPptTextPropertySet after = ReadRuler(_after.RulerRecord);
                LegacyPptTextPropertySet changed = original.WithChanges(ReadRuler(_before.RulerRecord), after, RulerLevelCount);
                int levels = Math.Max(original.Value(RulerLevelCount) ?? 0, after.Value(RulerLevelCount) ?? 0);
                if (levels > 0) changed = changed.With(RulerLevelCount, levels);
                byte[] ruler = BuildRecord(0, 0, RecordTextRulerAtomForPreservation, changed.Bytes);
                if (index >= 0) result[index] = ruler;
                else result.Add(ruler);
                return true;
            }

            private static LegacyPptTextPropertySet ReadRuler(byte[]? record) {
                if (record == null) return LegacyPptTextPropertySet.Empty(LegacyPptTextPropertySchema.Ruler);
                var cursor = new LegacyPptTextPropertyCursor(ReadRecord(record), LegacyPptTextPropertySchema.Ruler.Name);
                LegacyPptTextPropertySet result = LegacyPptTextPropertySchema.Ruler.Read(cursor);
                if (!cursor.IsAtEnd) throw new InvalidDataException("The text ruler has bytes after its levels.");
                return result;
            }

            private string BuildText(string raw) {
                var text = new System.Text.StringBuilder(_after.Text);
                for (int index = 0; index < text.Length; index++) {
                    // The mark of the last paragraph is not stored, and it is an ordinary one once another paragraph follows.
                    if (_map.IsKept(index) && _map.Source(index) < raw.Length) text[index] = raw[_map.Source(index)];
                }
                return text.ToString();
            }

            private byte[]? BuildStyle(LegacyPptRecord? record) {
                TextStyle original = TextStyle.Read(record, _before.Text.Length);
                TextStyle before = TextStyle.Read(_before.StyleRecord, _before.Text);
                TextStyle after = TextStyle.Read(_after.StyleRecord, _after.Text);
                int length = _after.Text.Length + 1;
                using var payload = new MemoryStream();
                bool isEmpty = true;

                int paragraph = 0;
                var paragraphs = new RunWriter(payload);
                while (paragraph < length) {
                    int mark = _after.Text.IndexOf('\r', paragraph);
                    int end = mark < 0 ? length : mark + 1;
                    // The mark belongs to its paragraph even when all of the text before it is new.
                    int source = _map.Source(end - 1);
                    int level = original.Level(source);
                    if (before.Level(source) != after.Level(paragraph)) level = after.Level(paragraph);
                    LegacyPptTextPropertySet properties = original.Paragraph(source)
                        .WithChanges(before.Paragraph(source), after.Paragraph(paragraph));
                    isEmpty &= level == 0 && properties.IsEmpty;
                    paragraphs.Add(end - paragraph, original.ParagraphRun(source),
                        new[] { unchecked((byte)level), (byte)(level >> 8) }.Concat(properties.Bytes).ToArray());
                    paragraph = end;
                }
                paragraphs.Flush();

                var characters = new RunWriter(payload);
                uint extendedRun = LegacyPptTextPropertySchema.ExtendedRunMask;
                for (int index = 0; index < length; index++) {
                    int source = _map.Source(index);
                    LegacyPptTextPropertySet properties = original.Character(source);
                    LegacyPptTextPropertySet from = before.Character(source), to = after.Character(index);
                    properties = properties.WithChanges(from, to, extendedRun);
                    if (ChangesExtendedStyle) properties = properties.Take(to, extendedRun);
                    // A typeface can be stated once more for Latin letters, where it would hide the new one.
                    const uint typeface = 1U << 16, latinTypeface = 1U << 22;
                    if (properties.Has(latinTypeface) && from.Value(typeface) != to.Value(typeface)) {
                        properties = to.Value(typeface) is { } font
                            ? properties.With(latinTypeface, font)
                            : properties.Take(LegacyPptTextPropertySet.Empty(LegacyPptTextPropertySchema.Character), latinTypeface);
                    }
                    isEmpty &= properties.IsEmpty;
                    characters.Add(1, original.CharacterRun(source), properties.Bytes);
                }
                characters.Flush();
                return record == null
                    ? isEmpty ? null : BuildRecord(0, 0, RecordStyleTextPropAtomForPreservation, payload.ToArray())
                    : BuildRecord(record.Version, record.Instance, record.Type, payload.ToArray());
            }

            private byte[]? BuildSpecialInfo(LegacyPptRecord? record) {
                LegacyPptTextPropertySchema schema = LegacyPptTextPropertySchema.SpecialInfo;
                PropertyRuns original = PropertyRuns.Read(record, _before.Text.Length + 1, schema);
                PropertyRuns before = PropertyRuns.Read(AsRecord(_before.SpecialInfoRecord), _before.Text.Length + 1, schema);
                PropertyRuns after = PropertyRuns.Read(AsRecord(_after.SpecialInfoRecord), _after.Text.Length + 1, schema);
                // New text has not been through the spelling checker, and is not what a smart tag recognized.
                var touched = new HashSet<int>();
                for (int index = 0; index <= _before.Text.Length; index++) {
                    if (_map.Target(index) < 0) touched.Add(original.Run(index));
                }
                for (int index = 0; index <= _after.Text.Length; index++) {
                    if (!_map.IsKept(index)) touched.Add(original.Run(_map.Source(index)));
                }
                using var payload = new MemoryStream();
                var runs = new RunWriter(payload);
                bool isEmpty = true;
                for (int index = 0; index <= _after.Text.Length; index++) {
                    int source = _map.Source(index);
                    LegacyPptTextPropertySet properties = original[source];
                    int unread = 0;
                    if (touched.Contains(original.Run(source))) {
                        properties = properties.Take(LegacyPptTextPropertySet.Empty(schema), SpecialInfoSmartTags);
                        if (properties.Has(SpecialInfoSpellingMask)) properties = properties.With(SpecialInfoSpellingMask, 0);
                    } else {
                        // The model has a spelling error and a pending check, but not a grammar error.
                        unread = (properties.Value(SpecialInfoSpellingMask) ?? 0) & ~0x0003;
                    }
                    properties = properties.WithChanges(before[source], after[index]);
                    if (unread != 0) properties = properties.With(SpecialInfoSpellingMask, (properties.Value(SpecialInfoSpellingMask) ?? 0) | unread);
                    isEmpty &= properties.IsEmpty;
                    runs.Add(1, original.Run(source), properties.Bytes);
                }
                runs.Flush();
                return record == null
                    ? isEmpty ? null : BuildRecord(0, 0, RecordTextSpecialInfoAtomForPreservation, payload.ToArray())
                    : BuildRecord(record.Version, record.Instance, record.Type, payload.ToArray());
            }

            /// <summary>Gives the fields that are still in the text their new places.</summary>
            private bool TryBuildFields(IReadOnlyList<LegacyPptRecord> records,
                out Dictionary<LegacyPptRecord, byte[]> kept, out List<byte[]> added) {
                kept = new Dictionary<LegacyPptRecord, byte[]>();
                added = new List<byte[]>();
                LegacyPptRecord[] originals = records.Where(record => LegacyPptWriter.IsTextMetaCharacterRecord(record.Type)).ToArray();
                if (originals.Length != _before.FieldRecords.Count
                    || originals.Any(record => record.PayloadLength < 4)) return false;
                foreach (byte[] field in _after.FieldRecords) {
                    int position = BitConverter.ToInt32(field, 8);
                    LegacyPptRecord? original = _map.IsKept(position)
                        ? originals.FirstOrDefault(record => record.ReadInt32(0) == _map.Source(position)) : null;
                    byte[]? before = original == null ? null : _before.FieldRecords.FirstOrDefault(record =>
                        BitConverter.ToInt32(record, 8) == original.ReadInt32(0));
                    if (original == null || before == null || !before.Take(8).SequenceEqual(field.Take(8))
                        || !before.Skip(12).SequenceEqual(field.Skip(12))) {
                        added.Add(field);
                        continue;
                    }
                    byte[] moved = original.CopyRecordBytes();
                    WriteInt32(moved, 8, position);
                    kept[original] = moved;
                }
                return true;
            }

            private bool TryBuildLinks(IReadOnlyList<LegacyPptRecord> records,
                out Dictionary<LegacyPptRecord, byte[]> kept, out List<byte[]> added) {
                var links = kept = new Dictionary<LegacyPptRecord, byte[]>();
                added = new List<byte[]>();
                var originals = new List<(LegacyPptRecord Link, LegacyPptRecord Range)>();
                int count = 0;
                for (int index = 0; index < records.Count; index++) {
                    if (records[index].Type is RecordInteractiveInfo or RecordTextInteractiveInfoAtom) count++;
                    if (records[index].Type == RecordInteractiveInfo && index + 1 < records.Count
                        && records[index + 1].Type == RecordTextInteractiveInfoAtom && records[index + 1].PayloadLength == 8) {
                        originals.Add((records[index], records[index + 1]));
                    }
                }
                if (count != originals.Count * 2) return false;
                if (_links == null) {
                    foreach ((LegacyPptRecord link, LegacyPptRecord range) in originals) {
                        kept.Add(link, link.CopyRecordBytes());
                        kept.Add(range, WithRange(range, _map.MapRange(range.ReadInt32(0), range.ReadInt32(4))));
                    }
                    return true;
                }
                foreach (LinkTarget link in _links) {
                    if (link.Original != null) {
                        (LegacyPptRecord Link, LegacyPptRecord Range) source = originals.FirstOrDefault(item =>
                            !links.ContainsKey(item.Link) && item.Range.ReadInt32(0) == link.Original.Start
                            && item.Link.Instance == (ushort)link.Original.Interaction.Trigger);
                        if (source.Link == null) return false;
                        kept.Add(source.Link, source.Link.CopyRecordBytes());
                        kept.Add(source.Range, WithRange(source.Range, (link.Current.Begin, link.Current.End)));
                    } else {
                        added.Add(LegacyPptWriter.BuildInteractiveInfoRecord(link.Current.Interaction));
                        added.Add(LegacyPptWriter.BuildTextInteractiveInfoRecord(link.Current));
                    }
                }
                // A link that is gone must have been one the document model showed.
                return originals.All(item => links.ContainsKey(item.Link) || IsRewritableInteractiveInfo(item.Link));
            }

            private static byte[] WithRange(LegacyPptRecord record, (int Start, int End) range) {
                byte[] bytes = record.CopyRecordBytes();
                WriteInt32(bytes, 8, range.Start);
                WriteInt32(bytes, 12, range.End);
                return bytes;
            }

            private static LegacyPptRecord? Single(IReadOnlyList<LegacyPptRecord> records, ushort type, out bool repeats) {
                LegacyPptRecord[] found = records.Where(record => record.Type == type).Take(2).ToArray();
                repeats = found.Length > 1;
                return found.FirstOrDefault();
            }

            private static LegacyPptRecord? AsRecord(byte[]? record) => record == null ? null : ReadRecord(record);

            private static bool RecordsEqual(byte[]? left, byte[]? right) =>
                left == null ? right == null : right != null && left.SequenceEqual(right);
        }

        private static LegacyPptRecord ReadRecord(byte[] record) =>
            LegacyPptRecordReader.ReadSingle(record, 0, new LegacyPptImportOptions());

        /// <summary>A link of the text as it is now, with the original one it is when that stayed.</summary>
        private readonly struct LinkTarget {
            internal LinkTarget(LegacyPptWriter.LegacyPptWriterTextInteraction current, LegacyPptTextInteraction? original) {
                Current = current;
                Original = original;
            }

            internal LegacyPptWriter.LegacyPptWriterTextInteraction Current { get; }

            internal LegacyPptTextInteraction? Original { get; }
        }

        /// <summary>The runs of a text property record, looked up by character.</summary>
        private sealed class PropertyRuns {
            private readonly LegacyPptTextPropertySet[] _properties;
            private readonly int[] _runs;

            private PropertyRuns(int length) {
                _properties = new LegacyPptTextPropertySet[length];
                _runs = new int[length];
                Levels = new int[length];
            }

            internal LegacyPptTextPropertySet this[int index] => _properties[index];

            internal int[] Levels { get; }

            internal int Run(int index) => _runs[index];

            internal static PropertyRuns Read(LegacyPptRecord? record, int length, LegacyPptTextPropertySchema schema) {
                if (record == null) return Empty(length, schema);
                var cursor = new LegacyPptTextPropertyCursor(record, schema.Name);
                PropertyRuns result = Read(cursor, length, schema);
                if (!cursor.IsAtEnd) throw new InvalidDataException($"{schema.Name} runs have bytes behind them.");
                return result;
            }

            internal static PropertyRuns Empty(int length, LegacyPptTextPropertySchema schema) {
                var result = new PropertyRuns(length);
                LegacyPptTextPropertySet empty = LegacyPptTextPropertySet.Empty(schema);
                for (int index = 0; index < length; index++) result._properties[index] = empty;
                return result;
            }

            internal static PropertyRuns Read(LegacyPptTextPropertyCursor cursor, int length, LegacyPptTextPropertySchema schema) {
                var result = new PropertyRuns(length);
                int run = 0;
                for (int position = 0; position < length; run++) {
                    int end = ReadRunEnd(cursor, position, length);
                    int level = ReferenceEquals(schema, LegacyPptTextPropertySchema.Paragraph) ? cursor.ReadUInt16() : 0;
                    LegacyPptTextPropertySet properties = schema.Read(cursor);
                    for (; position < end; position++) {
                        result._properties[position] = properties;
                        result._runs[position] = run;
                        result.Levels[position] = level;
                    }
                }
                return result;
            }
        }

        /// <summary>The paragraph and character runs of a StyleTextPropAtom.</summary>
        private sealed class TextStyle {
            private readonly PropertyRuns _paragraphs;
            private readonly PropertyRuns _characters;

            private TextStyle(PropertyRuns paragraphs, PropertyRuns characters) {
                _paragraphs = paragraphs;
                _characters = characters;
            }

            internal static TextStyle Read(byte[]? record, string text) =>
                Read(record == null ? null : ReadRecord(record), text.Length);

            internal static TextStyle Read(LegacyPptRecord? record, int textLength) {
                int length = checked(textLength + 1);
                if (record == null) {
                    return new TextStyle(PropertyRuns.Empty(length, LegacyPptTextPropertySchema.Paragraph),
                        PropertyRuns.Empty(length, LegacyPptTextPropertySchema.Character));
                }
                var cursor = new LegacyPptTextPropertyCursor(record, "StyleTextPropAtom");
                PropertyRuns paragraphs = PropertyRuns.Read(cursor, length, LegacyPptTextPropertySchema.Paragraph);
                PropertyRuns characters = PropertyRuns.Read(cursor, length, LegacyPptTextPropertySchema.Character);
                if (!cursor.IsAtEnd) throw new InvalidDataException("The text style has bytes after its character runs.");
                return new TextStyle(paragraphs, characters);
            }

            internal int Level(int index) => _paragraphs.Levels[index];

            internal LegacyPptTextPropertySet Paragraph(int index) => _paragraphs[index];

            internal int ParagraphRun(int index) => _paragraphs.Run(index);

            internal LegacyPptTextPropertySet Character(int index) => _characters[index];

            internal int CharacterRun(int index) => _characters.Run(index);
        }

        /// <summary>Writes runs with their character counts and joins neighbors that came from one run and still agree.</summary>
        private sealed class RunWriter {
            private readonly Stream _target;
            private byte[]? _pending;
            private int _source;
            private int _count;

            internal RunWriter(Stream target) => _target = target;

            internal void Add(int count, int source, byte[] properties) {
                if (_pending == null || source != _source || !_pending.AsSpan().SequenceEqual(properties)) {
                    Flush();
                    _pending = properties;
                    _source = source;
                }
                _count += count;
            }

            internal void Flush() {
                if (_pending == null) return;
                WriteUInt32ToStream(_target, checked((uint)_count));
                _target.Write(_pending, 0, _pending.Length);
                _pending = null;
                _count = 0;
            }
        }
    }
}
