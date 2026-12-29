using OfficeIMO.PowerPoint.Legacy;
using System.Collections.ObjectModel;
using System.Text;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        private const ushort RecordFontCollectionForWrite = 0x07D5;
        private const ushort RecordTextMasterStyleAtomForWrite = 0x0FA3;
        private const ushort RecordTextMasterStyle9AtomForWrite = 0x0FAD;
        private const ushort RecordFontEntityAtomForWrite = 0x0FB7;

        internal static bool CanWriteMasterTextStyles(
            PowerPointDocument presentation, out string? reason) {
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(presentation);
            if (!TryReadPictureBulletCatalog(view, presentation,
                    out LegacyPptWriterPictureBulletCatalog pictureBullets,
                    out reason)) return false;
            return TryReadMasterTextStyles(view, presentation,
                Template.Value.Document, pictureBullets, out _, out reason);
        }

        private static bool TryReadMasterTextStyles(
            LegacyPptPackageView view, PowerPointDocument presentation,
            LegacyPptRecord templateDocument,
            LegacyPptWriterPictureBulletCatalog pictureBullets,
            out LegacyPptWriterMasterTextStyleCatalog catalog,
            out string? reason) {
            ArgumentNullException.ThrowIfNull(presentation);
            var fonts = new LegacyPptWriterFontCatalog(templateDocument) {
                HasOneComplexScriptThemeFont = HasOneComplexScriptThemeFont(view)
            };
            var records = new Dictionary<string, IReadOnlyList<byte[]>>(
                StringComparer.Ordinal);
            var style9Records = new Dictionary<string,
                IReadOnlyList<byte[]>>(StringComparer.Ordinal);
            foreach (LegacyPptPartView masterPart in SlideMasterPartsInRelationshipOrder(view)) {
                LegacyPptWriterPictureBulletCatalog bullets = pictureBullets;
                if (!TryBuildMasterTextStyleRecords(presentation, masterPart.Name,
                        WithAllTextStyles(masterPart.Root, ref bullets), fonts,
                        bullets,
                        out IReadOnlyList<byte[]> masterRecords,
                        out IReadOnlyList<byte[]> masterStyle9Records,
                        out reason)) {
                    catalog = new LegacyPptWriterMasterTextStyleCatalog(
                        records, style9Records, fonts);
                    return false;
                }
                records.Add(masterPart.Name, masterRecords);
                style9Records.Add(masterPart.Name,
                    masterStyle9Records);
            }
            catalog = new LegacyPptWriterMasterTextStyleCatalog(records,
                style9Records, fonts);
            reason = null;
            return true;
        }

        // The text styles of a master. A master without them, or without one of the three, gets empty ones: a binary master
        // that leaves a style out takes it from the document instead of from the defaults.
        private static OfficeXmlNode WithAllTextStyles(OfficeXmlNode master,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            string[] names = { "titleStyle", "bodyStyle", "otherStyle" };
            OfficeXmlNode styles = master.Child(Pml, "txStyles");
            if (names.All(name => styles.Child(Pml, name).Exists)) return styles;
            if (styles.IsNone) {
                styles = Copy(master).AppendNew(Pml, "txStyles");
            } else {
                OfficeXmlNode copy = Copy(styles);
                pictureBullets = pictureBullets.WithCopy(styles, copy);
                styles = copy;
            }
            foreach (string name in names) {
                if (styles.Child(Pml, name).IsNone) styles.AppendNew(Pml, name);
            }
            return styles;
        }

        /// <summary>
        /// The text master style atoms of a slide master's text styles (<c>p:txStyles</c>, read from the view part
        /// <paramref name="partName"/> of <paramref name="presentation"/>), and their PPT9 numbering atoms.
        /// </summary>
        internal static bool TryBuildMasterTextStyleRecords(
            PowerPointDocument? presentation, string partName, OfficeXmlNode styles,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets,
            out IReadOnlyList<byte[]> records,
            out IReadOnlyList<byte[]> style9Records,
            out string? reason) {
            var result = new List<byte[]>(3);
            var style9Result = new List<byte[]>(3);
            records = result;
            style9Records = style9Result;
            reason = null;
            if (styles.IsNone) return true;
            var source = new LegacyPptWriterTextStyleSource(presentation, partName);
            OfficeXmlNode titleStyle = styles.Child(Pml, "titleStyle");
            OfficeXmlNode bodyStyle = styles.Child(Pml, "bodyStyle");
            OfficeXmlNode otherStyle = styles.Child(Pml, "otherStyle");
            titleStyle = CompleteMasterTextStyle(source, titleStyle, ref pictureBullets);
            bodyStyle = CompleteMasterTextStyle(source, bodyStyle, ref pictureBullets);
            otherStyle = CompleteMasterTextStyle(source, otherStyle, ref pictureBullets);
            if (OmitsLoss) {
                titleStyle = Writable(titleStyle, (ushort)LegacyPptTextType.Title);
                bodyStyle = Writable(bodyStyle, (ushort)LegacyPptTextType.Body);
                otherStyle = Writable(otherStyle, (ushort)LegacyPptTextType.Other);
            }
            if (!TryBuildMasterTextStyleRecord(source, titleStyle,
                    instance: (ushort)LegacyPptTextType.Title, fonts,
                    out byte[] title, out reason)
                || !TryBuildMasterTextStyleRecord(source, bodyStyle,
                    instance: (ushort)LegacyPptTextType.Body, fonts,
                    out byte[] body, out reason)
                || !TryBuildMasterTextStyleRecord(source, otherStyle,
                    instance: (ushort)LegacyPptTextType.Other, fonts,
                    out byte[] other, out reason)) {
                return false;
            }
            result.Add(title);
            result.Add(body);
            result.Add(other);
            if (!TryBuildMasterTextStyle9Record(source, titleStyle,
                    instance: (ushort)LegacyPptTextType.Title,
                    pictureBullets,
                    out byte[]? title9, out reason)
                || !TryBuildMasterTextStyle9Record(source, bodyStyle,
                    instance: (ushort)LegacyPptTextType.Body,
                    pictureBullets,
                    out byte[]? body9, out reason)
                || !TryBuildMasterTextStyle9Record(source, otherStyle,
                    instance: (ushort)LegacyPptTextType.Other,
                    pictureBullets,
                    out byte[]? other9, out reason)) return false;
            if (title9 != null) style9Result.Add(title9);
            if (body9 != null) style9Result.Add(body9);
            if (other9 != null) style9Result.Add(other9);
            return true;

            OfficeXmlNode Writable(OfficeXmlNode style, ushort instance) {
                if (style.IsNone || TryBuildMasterTextStyleRecord(source, style, instance, fonts, out _, out string? refusal)) {
                    return style;
                }
                OmitOrRefuse(PptFeature.ParagraphFormatting, "ppt-write-master-text-style", refusal);
                return CopySimplifiedMasterTextStyle(source, style, fonts, ref pictureBullets);
            }
        }

        /// <summary>
        /// Rewrites the text master style atoms of an imported master from a slide master's text styles
        /// (<c>p:txStyles</c>, read from the view part <paramref name="partName"/> of <paramref name="presentation"/>).
        /// </summary>
        internal static bool TryRewriteMasterTextStyleRecords(
            LegacyPptRecord master, PowerPointDocument? presentation,
            string partName, OfficeXmlNode styles,
            LegacyPptWriterFontCatalog fonts,
            LegacyPptWriterPictureBulletCatalog pictureBullets,
            out byte[] bytes,
            out string? reason) {
            ArgumentNullException.ThrowIfNull(master);
            ArgumentNullException.ThrowIfNull(fonts);
            bytes = master.CopyRecordBytes();
            reason = null;
            if (master.Version != 0x0F
                || !TryBuildMasterTextStyleRecords(presentation, partName, styles, fonts,
                    pictureBullets,
                    out IReadOnlyList<byte[]> records,
                    out IReadOnlyList<byte[]> style9Records, out reason)) {
                return false;
            }
            var children = new List<byte[]>(master.Children.Count
                + records.Count);
            var replacements = records.ToDictionary(record =>
                LegacyPptRecordReader.ReadSingle(record, 0,
                    new LegacyPptImportOptions()).Instance);
            foreach (LegacyPptRecord child in master.Children) {
                if (child.Type == RecordTextMasterStyleAtomForWrite
                    && replacements.TryGetValue(child.Instance,
                        out byte[]? replacement)) {
                    children.Add(replacement);
                    replacements.Remove(child.Instance);
                    continue;
                }
                children.Add(child.CopyRecordBytes());
            }
            foreach (byte[] record in records) {
                ushort instance = LegacyPptRecordReader.ReadSingle(record, 0,
                    new LegacyPptImportOptions()).Instance;
                if (replacements.ContainsKey(instance)) {
                    children.Add(record);
                }
            }
            byte[] baseBytes = BuildContainer(master.Type, master.Instance,
                children);
            LegacyPptRecord rewritten = LegacyPptRecordReader.ReadSingle(
                baseBytes, 0, new LegacyPptImportOptions());
            if (!TryRewriteMasterTextStyle9Records(rewritten, style9Records,
                    new ushort[] {
                        (ushort)LegacyPptTextType.Title,
                        (ushort)LegacyPptTextType.Body,
                        (ushort)LegacyPptTextType.Other
                    }, replaceAllExisting: false, out bytes)) {
                reason = "The binary master contains malformed or duplicate PPT9 programmable tags.";
                return false;
            }
            reason = null;
            return true;
        }

        internal static bool TryRewriteMasterTextStyle9Records(
            LegacyPptRecord master, IReadOnlyList<byte[]> style9Records,
            IReadOnlyCollection<ushort>? instancesToReplace,
            bool replaceAllExisting, out byte[] bytes) {
            ArgumentNullException.ThrowIfNull(master);
            ArgumentNullException.ThrowIfNull(style9Records);
            if (!replaceAllExisting && instancesToReplace == null) {
                throw new ArgumentNullException(nameof(instancesToReplace));
            }
            bytes = master.CopyRecordBytes();
            if (master.Version != 0x0F) return false;
            LegacyPptRecord[] progTags = master.Children.Where(child =>
                child.Type == RecordProgTags).ToArray();
            LegacyPptRecord[] ppt9Tags = progTags.SelectMany(tags =>
                tags.Children.Where(IsPpt9BinaryTag)).ToArray();
            if (ppt9Tags.Length > 1) return false;

            byte[]? rewrittenPpt9 = null;
            LegacyPptRecord? owner = null;
            if (ppt9Tags.Length == 1) {
                LegacyPptRecord existing = ppt9Tags[0];
                owner = progTags.Single(tags => tags.Children.Any(child =>
                    ReferenceEquals(child, existing)));
                if (owner.Version != 0x0F || owner.Instance != 0) {
                    return false;
                }
                if (!TryRewriteMasterTextStyle9BinaryTag(existing,
                        style9Records, instancesToReplace,
                        replaceAllExisting, out rewrittenPpt9)) return false;
            } else if (style9Records.Count > 0) {
                rewrittenPpt9 = BuildMasterTextStyle9BinaryTag(
                    style9Records);
                owner = progTags.FirstOrDefault(tags =>
                    tags.Version == 0x0F && tags.Instance == 0);
            }

            byte[]? rewrittenOwner = null;
            if (owner != null) {
                var tagChildren = new List<byte[]>(owner.Children.Count + 1);
                foreach (LegacyPptRecord child in owner.Children) {
                    if (ppt9Tags.Length == 1
                        && ReferenceEquals(child, ppt9Tags[0])) {
                        if (rewrittenPpt9 != null) {
                            tagChildren.Add(rewrittenPpt9);
                        }
                    } else {
                        tagChildren.Add(child.CopyRecordBytes());
                    }
                }
                if (ppt9Tags.Length == 0 && rewrittenPpt9 != null) {
                    tagChildren.Add(rewrittenPpt9);
                }
                rewrittenOwner = BuildRecord(owner.Version, owner.Instance,
                    owner.Type, Concat(tagChildren));
            }

            var masterChildren = new List<byte[]>(master.Children.Count + 1);
            foreach (LegacyPptRecord child in master.Children) {
                masterChildren.Add(owner != null && ReferenceEquals(child, owner)
                    ? rewrittenOwner!
                    : child.CopyRecordBytes());
            }
            if (owner == null && rewrittenPpt9 != null) {
                masterChildren.Add(BuildContainer(RecordProgTags, instance: 0,
                    new[] { rewrittenPpt9 }));
            }
            bytes = BuildRecord(master.Version, master.Instance, master.Type,
                Concat(masterChildren));
            return true;
        }

        private static bool TryRewriteMasterTextStyle9BinaryTag(
            LegacyPptRecord binaryTag,
            IReadOnlyList<byte[]> style9Records,
            IReadOnlyCollection<ushort>? instancesToReplace,
            bool replaceAllExisting, out byte[]? bytes) {
            bytes = binaryTag.CopyRecordBytes();
            LegacyPptRecord[] blobs = binaryTag.Children.Where(child =>
                child.Type == RecordBinaryTagDataBlob).ToArray();
            if (binaryTag.Version != 0x0F || binaryTag.Instance != 0
                || blobs.Length != 1 || blobs[0].Version != 0
                || blobs[0].Instance != 0) return false;
            IReadOnlyList<LegacyPptRecord> dataRecords;
            try {
                dataRecords = LegacyPptRecordReader.ReadSequence(
                    blobs[0].CopyRecordBytes(), 8, blobs[0].PayloadLength,
                    new LegacyPptImportOptions());
            } catch (Exception exception) when (exception
                is OfficeLimitExceededException or InvalidDataException or OverflowException
                    or ArgumentOutOfRangeException) {
                return false;
            }
            var rewrittenData = new List<byte[]>(style9Records.Count
                + dataRecords.Count);
            rewrittenData.AddRange(style9Records);
            rewrittenData.AddRange(dataRecords.Where(record => record.Type
                    != RecordTextMasterStyle9AtomForWrite
                    || !replaceAllExisting && !instancesToReplace!
                        .Contains(record.Instance))
                .Select(record => record.CopyRecordBytes()));
            if (rewrittenData.Count == 0) {
                bytes = null;
                return true;
            }
            byte[] blob = BuildRecord(blobs[0].Version, blobs[0].Instance,
                blobs[0].Type, Concat(rewrittenData));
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

        private static byte[] BuildMasterTextStyle9BinaryTag(
            IReadOnlyList<byte[]> style9Records) {
            byte[] tagName = BuildRecord(version: 0, instance: 0,
                RecordCString, Encoding.Unicode.GetBytes(Ppt9TagName));
            byte[] data = BuildRecord(version: 0, instance: 0,
                RecordBinaryTagDataBlob, Concat(style9Records));
            return BuildContainer(RecordProgBinaryTag, instance: 0,
                new[] { tagName, data });
        }

        private static bool TryBuildMasterTextStyleRecord(
            LegacyPptWriterTextStyleSource source,
            OfficeXmlNode style, ushort instance,
            LegacyPptWriterFontCatalog fonts, out byte[] record,
            out string? reason) {
            record = Array.Empty<byte>();
            reason = null;
            if (style.IsNone) {
                record = BuildRecord(version: 0, instance,
                    RecordTextMasterStyleAtomForWrite, new byte[2]);
                return true;
            }
            if (HasAttributes(style)) {
                reason = $"The {style.LocalName} master text style has attributes that are not represented by the base binary style atom.";
                return false;
            }
            if (!TryReadMasterTextStyleLevels(style, out Dictionary<int,
                    OfficeXmlNode> levels,
                    out reason)) return false;
            int levelCount = levels.Count == 0 ? 0 : levels.Keys.Max() + 1;
            if (levelCount > 5) {
                reason = "Base binary PowerPoint master text styles support at most five levels.";
                return false;
            }
            using var payload = new MemoryStream();
            WriteUInt16(payload, checked((ushort)levelCount));
            for (int level = 0; level < levelCount; level++) {
                levels.TryGetValue(level, out OfficeXmlNode properties);
                if (!TryWriteParagraphException(payload, properties, fonts,
                        out reason, allowAutoNumbering: true)
                    || !TryWriteCharacterException(payload,
                        properties.Child(Dml, "defRPr"),
                        fonts, out reason)) {
                    return false;
                }
            }
            record = BuildRecord(version: 0, instance,
                RecordTextMasterStyleAtomForWrite, payload.ToArray());
            return true;
        }

        private static bool TryBuildMasterTextStyle9Record(
            LegacyPptWriterTextStyleSource source,
            OfficeXmlNode style, ushort instance,
            LegacyPptWriterPictureBulletCatalog pictureBullets,
            out byte[]? record, out string? reason) {
            record = null;
            reason = null;
            if (style.IsNone) return true;
            if (!TryReadMasterTextStyleLevels(style, out Dictionary<int,
                    OfficeXmlNode> levels,
                    out reason)) return false;
            if (!levels.Values.Any(properties =>
                    !properties.Child(Dml, "buAutoNum").IsNone
                    || !properties.Child(Dml, "buBlip").IsNone)) {
                return true;
            }
            int levelCount = levels.Keys.Max() + 1;
            using var payload = new MemoryStream();
            WriteUInt16(payload, checked((ushort)levelCount));
            for (int level = 0; level < levelCount; level++) {
                levels.TryGetValue(level, out OfficeXmlNode properties);
                OfficeXmlNode numbering = properties.Child(Dml, "buAutoNum");
                if (!TryWriteAutomaticNumberingException9(payload,
                        numbering, numbering.Int("startAt") ?? 1,
                        properties.Child(Dml, "buBlip"),
                        pictureBullets,
                        out reason)) return false;
                WriteUInt32(payload, 0);
            }
            record = BuildRecord(version: 0, instance,
                RecordTextMasterStyle9AtomForWrite, payload.ToArray());
            return true;
        }

        private static bool TryReadMasterTextStyleLevels(
            OfficeXmlNode style,
            out Dictionary<int, OfficeXmlNode> levels,
            out string? reason) {
            levels = new Dictionary<int, OfficeXmlNode>();
            reason = null;
            if (HasAttributes(style)) {
                reason = $"The {style.LocalName} master text style has attributes that are not represented by the base binary style atom.";
                return false;
            }
            foreach (OfficeXmlNode child in style.Children()) {
                int level = GetMasterTextStyleLevel(child);
                if (IsUnusedMasterTextStyleChild(child)) continue;
                if (level < 0 || levels.ContainsKey(level)) {
                    reason = $"The {style.LocalName} master text style contains unsupported or duplicate level content.";
                    return false;
                }
                levels.Add(level, child);
            }
            return true;
        }

        private static int GetMasterTextStyleLevel(OfficeXmlNode properties) {
            if (properties.NamespaceId != Dml) return -1;
            return properties.LocalName switch {
                "lvl1pPr" => 0,
                "lvl2pPr" => 1,
                "lvl3pPr" => 2,
                "lvl4pPr" => 3,
                "lvl5pPr" => 4,
                _ => -1
            };
        }

        /// <summary>The live document and view part whose master text styles are being encoded.</summary>
        private readonly struct LegacyPptWriterTextStyleSource {
            internal LegacyPptWriterTextStyleSource(PowerPointDocument? presentation, string partName) {
                Presentation = presentation;
                PartName = partName;
            }

            internal PowerPointDocument? Presentation { get; }
            internal string PartName { get; }
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte(unchecked((byte)value));
            stream.WriteByte(unchecked((byte)(value >> 8)));
        }

        private static void WriteInt16(Stream stream, short value) =>
            WriteUInt16(stream, unchecked((ushort)value));

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte(unchecked((byte)value));
            stream.WriteByte(unchecked((byte)(value >> 8)));
            stream.WriteByte(unchecked((byte)(value >> 16)));
            stream.WriteByte(unchecked((byte)(value >> 24)));
        }

        private sealed class LegacyPptWriterMasterTextStyleCatalog {
            private readonly IReadOnlyDictionary<string, IReadOnlyList<byte[]>>
                _records;
            private readonly IReadOnlyDictionary<string, IReadOnlyList<byte[]>>
                _style9Records;

            internal LegacyPptWriterMasterTextStyleCatalog(
                IReadOnlyDictionary<string, IReadOnlyList<byte[]>> records,
                IReadOnlyDictionary<string, IReadOnlyList<byte[]>>
                    style9Records,
                LegacyPptWriterFontCatalog fonts) {
                _records = new ReadOnlyDictionary<string,
                    IReadOnlyList<byte[]>>(records.ToDictionary(pair => pair.Key,
                    pair => (IReadOnlyList<byte[]>)new ReadOnlyCollection<byte[]>(
                        pair.Value.Select(record => record.ToArray()).ToArray()),
                    StringComparer.Ordinal));
                _style9Records = new ReadOnlyDictionary<string,
                    IReadOnlyList<byte[]>>(style9Records.ToDictionary(pair =>
                        pair.Key,
                        pair => (IReadOnlyList<byte[]>)
                            new ReadOnlyCollection<byte[]>(pair.Value.Select(
                                record => record.ToArray()).ToArray()),
                        StringComparer.Ordinal));
                Fonts = fonts;
            }

            internal LegacyPptWriterFontCatalog Fonts { get; }

            internal IReadOnlyList<byte[]> Get(LegacyPptPartView masterPart) =>
                _records.TryGetValue(masterPart.Name,
                    out IReadOnlyList<byte[]>? records)
                    ? records
                    : Array.Empty<byte[]>();

            internal IReadOnlyList<byte[]> GetStyle9(
                LegacyPptPartView masterPart) => _style9Records.TryGetValue(
                    masterPart.Name,
                    out IReadOnlyList<byte[]>? records)
                        ? records
                        : Array.Empty<byte[]>();
        }

        internal sealed class LegacyPptWriterFontCatalog {
            // A typeface can be listed once for each character set and pitch it is used with.
            private readonly Dictionary<string, List<FontEntity>> _entities =
                new(StringComparer.OrdinalIgnoreCase);
            private readonly List<byte[]> _added = new();
            private readonly int? _prototypeOffset;
            private int _nextIndex;

            /// <summary>
            /// Whether headings and body text of the presentation use one complex-script theme font, so that naming
            /// either of them changes nothing.
            /// </summary>
            internal bool HasOneComplexScriptThemeFont { get; init; }

            internal LegacyPptWriterFontCatalog(LegacyPptRecord document) {
                LegacyPptRecord? collection = document.DescendantsAndSelf()
                    .FirstOrDefault(record =>
                        record.Type == RecordFontCollectionForWrite);
                _prototypeOffset = collection?.Offset;
                foreach (LegacyPptRecord atom in collection?.Children.Where(
                             child => child.Type == RecordFontEntityAtomForWrite)
                         ?? Enumerable.Empty<LegacyPptRecord>()) {
                    _nextIndex = Math.Max(_nextIndex, atom.Instance + 1);
                    if (atom.PayloadLength != 68) continue;
                    string typeface = atom.ReadUtf16Text(0, 64);
                    int terminator = typeface.IndexOf('\0');
                    if (terminator >= 0) typeface = typeface.Substring(0,
                        terminator);
                    if (typeface.Length == 0) continue;
                    AddEntity(typeface, new FontEntity(atom.Instance, atom.ReadByte(64), atom.ReadByte(67)));
                }
            }

            private void AddEntity(string typeface, FontEntity entity) {
                if (!_entities.TryGetValue(typeface, out List<FontEntity>? entities)) {
                    _entities.Add(typeface, entities = new List<FontEntity>(1));
                }
                entities.Add(entity);
            }

            private readonly record struct FontEntity(ushort Index, byte Charset, byte PitchFamily);

            internal bool TryGetOrAdd(string? typeface, out ushort index,
                out string? reason, int? charset = null, int? pitchFamily = null) {
                index = 0;
                reason = null;
                string value = typeface ?? string.Empty;
                if (value.Length == 0 || string.IsNullOrWhiteSpace(value)) {
                    reason = "A text style contains an empty typeface name.";
                    return false;
                }
                if (!string.Equals(value, value.Trim(),
                        StringComparison.Ordinal)) {
                    reason = $"Typeface '{value}' contains leading or trailing whitespace that cannot be normalized losslessly.";
                    return false;
                }
                if (value.Length > 31 || value.IndexOf('\0') >= 0) {
                    reason = $"Typeface '{value}' does not fit the binary PowerPoint FontEntityAtom name field.";
                    return false;
                }
                byte? charsetByte = charset is int set ? unchecked((byte)set) : null;
                byte? pitchByte = pitchFamily is int pitch ? unchecked((byte)pitch) : null;
                if (_entities.TryGetValue(value, out List<FontEntity>? entities)) {
                    foreach (FontEntity entity in entities) {
                        if ((charsetByte ?? entity.Charset) != entity.Charset
                            || (pitchByte ?? entity.PitchFamily) != entity.PitchFamily) continue;
                        index = entity.Index;
                        return true;
                    }
                }
                if (_nextIndex >= ushort.MaxValue) {
                    reason = "The binary PowerPoint font index space is exhausted.";
                    return false;
                }
                index = checked((ushort)_nextIndex++);
                var added = new FontEntity(index, charsetByte ?? 0, pitchByte ?? 0x20);
                AddEntity(value, added);
                _added.Add(BuildFontEntityRecord(value, added));
                return true;
            }

            internal bool HasAddedFonts => _added.Count > 0;
            internal bool HasPrototype => _prototypeOffset.HasValue;

            internal bool TryRewriteCollection(LegacyPptRecord record,
                out byte[] rewritten) {
                if (_prototypeOffset.HasValue
                    && record.Offset == _prototypeOffset.Value
                    && record.Type == RecordFontCollectionForWrite) {
                    rewritten = BuildCollection(record);
                    return true;
                }
                if (!_prototypeOffset.HasValue || record.Children.Count == 0) {
                    rewritten = record.CopyRecordBytes();
                    return false;
                }
                var children = new List<byte[]>(record.Children.Count);
                bool changed = false;
                foreach (LegacyPptRecord child in record.Children) {
                    if (!changed && TryRewriteCollection(child,
                            out byte[] rewrittenChild)) {
                        children.Add(rewrittenChild);
                        changed = true;
                    } else {
                        children.Add(child.CopyRecordBytes());
                    }
                }
                rewritten = changed
                    ? BuildRecord(record.Version, record.Instance, record.Type,
                        Concat(children))
                    : record.CopyRecordBytes();
                return changed;
            }

            internal byte[] BuildCollection() => BuildContainer(
                RecordFontCollectionForWrite, instance: 0, _added);

            internal byte[] BuildCollection(LegacyPptRecord prototype) {
                var children = prototype.Children.Select(child =>
                    child.CopyRecordBytes()).ToList();
                children.AddRange(_added);
                return BuildContainer(RecordFontCollectionForWrite,
                    prototype.Instance, children);
            }

            private static byte[] BuildFontEntityRecord(string typeface, FontEntity entity) {
                var payload = new byte[68];
                byte[] name = Encoding.Unicode.GetBytes(typeface + "\0");
                Buffer.BlockCopy(name, 0, payload, 0,
                    Math.Min(name.Length, 64));
                payload[64] = entity.Charset;
                payload[65] = 0;
                payload[66] = 0x04;
                payload[67] = entity.PitchFamily;
                return BuildRecord(version: 0, entity.Index,
                    RecordFontEntityAtomForWrite, payload);
            }
        }
    }
}
