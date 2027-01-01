using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using System.Text;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    /// <summary>
    /// Appends a binary PowerPoint incremental edit for changes that can be represented without rebuilding
    /// or discarding the source persist graph. The original document stream remains an exact prefix.
    /// </summary>
    internal static partial class LegacyPptPreservingWriter {
        private const ushort RecordPersistDirectory = 0x1772;
        private const ushort RecordSlidePersistAtom = 0x03F3;
        private const ushort RecordSlideAtom = 0x03EF;
        private const ushort RecordSlideShowSlideInfoAtom = 0x03F9;
        private const ushort RecordSlideListWithText = 0x0FF0;
        private const ushort RecordOutlineTextRef = 0x0F9E;
        private const ushort RecordTextHeader = 0x0F9F;
        private const ushort RecordTextChars = 0x0FA0;
        private const ushort RecordTextBytes = 0x0FA8;
        private const ushort RecordPlaceholder = 0x0BC3;
        private const ushort RecordHeadersFooters = 0x0FD9;
        private const ushort OfficeArtSpContainer = 0xF004;
        private const ushort OfficeArtDgg = 0xF006;
        private const ushort OfficeArtFspgr = 0xF009;
        private const ushort OfficeArtSpgrContainer = 0xF003;
        private const ushort OfficeArtFsp = 0xF00A;
        private const ushort OfficeArtFopt = 0xF00B;
        private const ushort OfficeArtTertiaryFopt = 0xF122;
        private const ushort OfficeArtClientTextbox = 0xF00D;
        private const ushort OfficeArtChildAnchor = 0xF00F;
        private const ushort OfficeArtClientAnchor = 0xF010;

        internal static bool CanWriteDocument(PowerPointDocument presentation, out string? refusal) {
            ArgumentNullException.ThrowIfNull(presentation);
            refusal = null;
            if (presentation.LegacyPptPackage == null || presentation.LegacyPptProjectionMap == null) return false;
            // One copy of the package serves every read of this check.
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(presentation);
            return TryBuildModifiedPersistObjects(presentation, view, out _, out _,
                    out _, out refusal)
                && LegacyPptPropertySetCodec.TryBuildReplacementStreams(
                    view, presentation.LegacyPptProjectionMap!
                        .PropertySets, out _);
        }

        internal static bool TryWriteDocument(PowerPointDocument presentation, out byte[] bytes) {
            ArgumentNullException.ThrowIfNull(presentation);
            bytes = Array.Empty<byte>();
            if (presentation.LegacyPptPackage == null || presentation.LegacyPptProjectionMap == null) return false;
            // One copy of the package serves every read of this save.
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(presentation);
            if (!TryBuildModifiedPersistObjects(presentation, view,
                    out IReadOnlyDictionary<uint, byte[]> modifiedPersistObjects,
                    out IReadOnlyList<uint> currentSlideIds,
                    out byte[]? replacementPicturesStream, out _)) {
                return false;
            }

            LegacyPptPackage package = presentation.LegacyPptPackage!;
            LegacyPptProjectionMap projectionMap = presentation
                .LegacyPptProjectionMap!;
            if (!LegacyPptPropertySetCodec.TryBuildReplacementStreams(
                    view, projectionMap.PropertySets,
                    out IReadOnlyDictionary<string, byte[]>
                        propertyStreams)) {
                return false;
            }
            bool removeSignatures = presentation.LastSignatureReport?.Action
                == PowerPointSignatureMutationAction.Removed
                && (package.HasBinarySignatureStream || package.HasXmlSignatureStorage);
            if (modifiedPersistObjects.Count == 0
                && propertyStreams.Count == 0
                && !removeSignatures) {
                bytes = package.CopyOriginalBytes();
                return true;
            }

            var replacementStreams = propertyStreams.ToDictionary(
                pair => pair.Key, pair => pair.Value,
                StringComparer.OrdinalIgnoreCase);
            if (modifiedPersistObjects.Count > 0) {
                byte[] documentStream = AppendIncrementalEdit(package,
                    modifiedPersistObjects, currentSlideIds,
                    out uint editOffset);
                replacementStreams["PowerPoint Document"] = documentStream;
                replacementStreams["Current User"] = PatchCurrentEditOffset(
                    package.CurrentUserStream, editOffset);
            }
            if (replacementPicturesStream != null) {
                replacementStreams["Pictures"] = replacementPicturesStream;
            }
            bytes = package.RewriteCompoundStreams(replacementStreams,
                removeSignatures ? new[] { "_signatures", "_xmlsignatures" } : null);
            return true;
        }

        private static RecordRewrite RewriteRecord(LegacyPptRecord record,
            IReadOnlyDictionary<uint, ProjectedShapeEdit> editsByOfficeArtId, bool anchorsUseEmus = false) {
            if (record.Type == OfficeArtSpContainer) {
                LegacyPptRecord? fsp = record.Children.FirstOrDefault(child => child.Type == OfficeArtFsp);
                if (fsp != null && fsp.PayloadLength >= 4
                    && editsByOfficeArtId.TryGetValue(fsp.ReadUInt32(0), out ProjectedShapeEdit? edit)
                    && edit != null) {
                    if (edit.LineParts != null) {
                        return new RecordRewrite(Concat(new[] { BuildLineParts(record, edit) }.Concat(edit.FollowingShapes)),
                            changed: true, patchedShapeCount: 1);
                    }
                    return TryRewriteShapeContainer(record, edit, anchorsUseEmus, out byte[] rewrittenShape)
                        ? new RecordRewrite(Concat(new[] { rewrittenShape }.Concat(edit.FollowingShapes)), changed: true, patchedShapeCount: 1)
                        : new RecordRewrite(record.CopyRecordBytes(), changed: false, patchedShapeCount: 0);
                }
            }
            if (record.Version != 0x0F || record.Children.Count == 0) {
                return new RecordRewrite(record.CopyRecordBytes(), changed: false, patchedShapeCount: 0);
            }

            var children = new List<byte[]>(record.Children.Count);
            bool changed = false;
            int patchedShapeCount = 0;
            LegacyPptRecord? group = record.Type == OfficeArtSpgrContainer
                ? record.Children.FirstOrDefault(IsGroupDescriptor)
                : null;
            LegacyPptRecord? groupCoordinates = group?.Children.First(child => child.Type == OfficeArtFspgr);
            bool childrenUseEmus = groupCoordinates?.PayloadLength >= 16 && LegacyPptGroupCoordinates.UsesEmus(groupCoordinates);
            foreach (LegacyPptRecord child in record.Children) {
                // The group's own anchor lies in the coordinates around it, the anchors of its shapes in its own.
                RecordRewrite childResult = RewriteRecord(child, editsByOfficeArtId,
                    ReferenceEquals(child, group) ? anchorsUseEmus : childrenUseEmus);
                children.Add(childResult.Bytes);
                changed |= childResult.Changed;
                patchedShapeCount = checked(patchedShapeCount + childResult.PatchedShapeCount);
            }
            return changed
                ? new RecordRewrite(BuildRecord(record.Version, record.Instance, record.Type, Concat(children)),
                    changed: true, patchedShapeCount)
                : new RecordRewrite(record.CopyRecordBytes(), changed: false, patchedShapeCount: 0);
        }

        private static bool TryRewriteClientDataPlaceholder(
            LegacyPptRecord clientData,
            LegacyPptWriter.LegacyPptWriterPlaceholder? placeholder,
            out byte[] bytes) {
            if (clientData.Type != OfficeArtClientData
                || clientData.Version != 0x0F
                || clientData.Children.Count(child =>
                    child.Type == RecordPlaceholder) > 1) {
                bytes = clientData.CopyRecordBytes();
                return false;
            }
            var children = new List<byte[]>(clientData.Children.Count + 1);
            bool wrotePlaceholder = false;
            foreach (LegacyPptRecord child in clientData.Children) {
                if (child.Type == RecordPlaceholder) {
                    if (placeholder != null) {
                        children.Add(LegacyPptWriter.BuildPlaceholderAtom(
                            placeholder.Position, placeholder.Type,
                            placeholder.Size));
                        wrotePlaceholder = true;
                    }
                } else {
                    children.Add(child.CopyRecordBytes());
                }
            }
            if (placeholder != null && !wrotePlaceholder) {
                children.Insert(0, LegacyPptWriter.BuildPlaceholderAtom(
                    placeholder.Position, placeholder.Type,
                    placeholder.Size));
            }
            bytes = BuildRecord(clientData.Version, clientData.Instance,
                clientData.Type, Concat(children));
            return true;
        }

        private static bool TryRewriteTextBox(LegacyPptRecord textbox, string originalText, string replacementText,
            out byte[] bytes) {
            LegacyPptRecord[] textRecords = textbox.DescendantsAndSelf().Where(record =>
                record.Type == RecordTextChars || record.Type == RecordTextBytes).ToArray();
            if (textRecords.Length != 1
                || !TryBuildTextRecord(textbox, textRecords[0], originalText, replacementText,
                    out byte[] replacementRecord)) {
                bytes = textbox.CopyRecordBytes();
                return false;
            }
            return TryReplaceDescendant(textbox, textRecords[0].Offset, replacementRecord, out bytes);
        }

        private static bool TryRewriteNotesRecord(LegacyPptRecord record,
            string originalText, string replacementText, out byte[] bytes) {
            if (record.Type == OfficeArtSpContainer && IsNotesBodyShape(record)) {
                var children = new List<byte[]>(record.Children.Count);
                bool replaced = false;
                foreach (LegacyPptRecord child in record.Children) {
                    if (!replaced && child.Type == OfficeArtClientTextbox
                        && TryRewriteTextBox(child, originalText, replacementText,
                            out byte[] textbox)) {
                        children.Add(textbox);
                        replaced = true;
                    } else {
                        children.Add(child.CopyRecordBytes());
                    }
                }
                bytes = replaced
                    ? BuildRecord(record.Version, record.Instance, record.Type,
                        Concat(children))
                    : record.CopyRecordBytes();
                return replaced;
            }
            if (record.Version != 0x0F || record.Children.Count == 0) {
                bytes = record.CopyRecordBytes();
                return false;
            }

            var rewrittenChildren = new List<byte[]>(record.Children.Count);
            bool changed = false;
            foreach (LegacyPptRecord child in record.Children) {
                if (!changed && TryRewriteNotesRecord(child, originalText, replacementText,
                        out byte[] rewrittenChild)) {
                    rewrittenChildren.Add(rewrittenChild);
                    changed = true;
                } else {
                    rewrittenChildren.Add(child.CopyRecordBytes());
                }
            }
            bytes = changed
                ? BuildRecord(record.Version, record.Instance, record.Type,
                    Concat(rewrittenChildren))
                : record.CopyRecordBytes();
            return changed;
        }

        private static bool IsNotesBodyShape(LegacyPptRecord shapeContainer) {
            LegacyPptRecord? placeholder = shapeContainer.DescendantsAndSelf()
                .FirstOrDefault(record => record.Type == RecordPlaceholder
                    && record.PayloadLength >= 5);
            return placeholder?.ReadByte(4) is 0x06 or 0x0C;
        }

        private static bool TryBuildTextRecord(LegacyPptRecord textbox, LegacyPptRecord textRecord,
            string originalText, string replacementText, out byte[] bytes) {
            string raw = textRecord.Type == RecordTextChars
                ? textRecord.ReadUtf16Text()
                : textRecord.ReadLowByteUnicodeText();
            int contentLength = raw.Length;
            while (contentLength > 0 && raw[contentLength - 1] == '\0') contentLength--;
            while (contentLength > 0 && raw[contentLength - 1] == '\r') contentLength--;
            string decodedOriginal = NormalizeLogicalText(raw.Substring(0, contentLength));
            if (!string.Equals(decodedOriginal, NormalizeLogicalText(originalText), StringComparison.Ordinal)) {
                bytes = textRecord.CopyRecordBytes();
                return false;
            }

            string normalizedReplacement = NormalizeLogicalText(replacementText);
            if (normalizedReplacement.Length != contentLength
                && !IsStructurallyPlainTextBox(textbox)
                && !IsStructurallyPlainInteractiveTextBox(textbox)) {
                bytes = textRecord.CopyRecordBytes();
                return false;
            }
            string binaryReplacement = normalizedReplacement.Replace("\n", "\r") + raw.Substring(contentLength);
            byte[] payload;
            if (textRecord.Type == RecordTextChars) {
                payload = Encoding.Unicode.GetBytes(binaryReplacement);
            } else {
                if (binaryReplacement.Any(character => character > byte.MaxValue)) {
                    bytes = textRecord.CopyRecordBytes();
                    return false;
                }
                payload = binaryReplacement.Select(character => unchecked((byte)character)).ToArray();
            }
            bytes = BuildRecord(textRecord.Version, textRecord.Instance, textRecord.Type, payload);
            return true;
        }

        private static bool IsStructurallyPlainTextBox(LegacyPptRecord textbox) => textbox.Children.All(child =>
            child.Type == RecordTextHeader || child.Type == RecordTextChars || child.Type == RecordTextBytes);

        private static bool IsStructurallyPlainInteractiveTextBox(
            LegacyPptRecord textbox) {
            for (int index = 0; index < textbox.Children.Count; index++) {
                LegacyPptRecord child = textbox.Children[index];
                if (child.Type == RecordTextHeader || child.Type == RecordTextChars
                    || child.Type == RecordTextBytes) continue;
                if (child.Type != RecordInteractiveInfo
                    || !IsRewritableInteractiveInfo(child)
                    || index + 1 >= textbox.Children.Count
                    || textbox.Children[index + 1].Type != RecordTextInteractiveInfoAtom
                    || textbox.Children[index + 1].Version != 0
                    || textbox.Children[index + 1].Instance != child.Instance
                    || textbox.Children[index + 1].PayloadLength != 8) return false;
                index++;
            }
            return true;
        }

        private static bool TryReplaceDescendant(LegacyPptRecord record, int targetOffset, byte[] replacement,
            out byte[] bytes) {
            if (record.Offset == targetOffset) {
                bytes = replacement;
                return true;
            }
            if (record.Version != 0x0F || record.Children.Count == 0) {
                bytes = record.CopyRecordBytes();
                return false;
            }
            var children = new List<byte[]>(record.Children.Count);
            bool changed = false;
            foreach (LegacyPptRecord child in record.Children) {
                if (!changed && TryReplaceDescendant(child, targetOffset, replacement, out byte[] rewrittenChild)) {
                    children.Add(rewrittenChild);
                    changed = true;
                } else {
                    children.Add(child.CopyRecordBytes());
                }
            }
            bytes = changed
                ? BuildRecord(record.Version, record.Instance, record.Type, Concat(children))
                : record.CopyRecordBytes();
            return changed;
        }

        private static byte[] AppendIncrementalEdit(LegacyPptPackage package,
            IReadOnlyDictionary<uint, byte[]> modifiedPersistObjects, IReadOnlyList<uint> currentSlideIds,
            out uint editOffset) {
            using var output = new MemoryStream();
            output.Write(package.DocumentStream, 0, package.DocumentStream.Length);
            var offsets = new SortedDictionary<uint, uint>();
            foreach (KeyValuePair<uint, byte[]> persistObject in modifiedPersistObjects.OrderBy(pair => pair.Key)) {
                offsets.Add(persistObject.Key, checked((uint)output.Position));
                output.Write(persistObject.Value, 0, persistObject.Value.Length);
            }

            uint directoryOffset = checked((uint)output.Position);
            byte[] directory = BuildPersistDirectory(offsets);
            output.Write(directory, 0, directory.Length);

            editOffset = checked((uint)output.Position);
            LegacyPptRecord currentEdit = LegacyPptRecordReader.ReadSingle(package.DocumentStream,
                checked((int)package.CurrentEditOffset), new LegacyPptImportOptions());
            byte[] edit = currentEdit.CopyRecordBytes();
            if (currentEdit.PayloadLength < 20) {
                throw new InvalidDataException("The current UserEditAtom is too short for an incremental edit.");
            }
            uint lastViewedSlideId = ReadUInt32(edit, 8);
            if (lastViewedSlideId != 0 && !currentSlideIds.Contains(lastViewedSlideId)) {
                WriteUInt32(edit, 8, currentSlideIds.Count == 0 ? 0U : currentSlideIds[currentSlideIds.Count - 1]);
            }
            WriteUInt32(edit, 16, package.CurrentEditOffset);
            WriteUInt32(edit, 20, directoryOffset);
            WriteUInt32(edit, 24, package.DocumentPersistId);
            if (currentEdit.PayloadLength >= 24 && offsets.Count > 0) {
                WriteUInt32(edit, 28, Math.Max(currentEdit.ReadUInt32(20), offsets.Keys.Max()));
            }
            output.Write(edit, 0, edit.Length);
            return output.ToArray();
        }

        private static byte[] BuildPersistDirectory(IReadOnlyDictionary<uint, uint> offsets) {
            var payload = new List<byte>();
            KeyValuePair<uint, uint>[] entries = offsets.OrderBy(pair => pair.Key).ToArray();
            for (int index = 0; index < entries.Length;) {
                int count = 1;
                while (index + count < entries.Length && count < 0x0FFF
                       && entries[index + count].Key == entries[index].Key + unchecked((uint)count)) {
                    count++;
                }
                AppendUInt32(payload, (unchecked((uint)count) << 20) | entries[index].Key);
                for (int item = 0; item < count; item++) AppendUInt32(payload, entries[index + item].Value);
                index += count;
            }
            return BuildRecord(version: 0, instance: 0, RecordPersistDirectory, payload.ToArray());
        }

        private static byte[] PatchCurrentEditOffset(byte[] currentUserStream, uint editOffset) {
            byte[] patched = (byte[])currentUserStream.Clone();
            _ = LegacyPptCurrentUserAtom.Read(patched);
            WriteUInt32(patched, 16, editOffset);
            return patched;
        }

        private static byte[] PatchHiddenState(byte[] slideShowInfo, bool hidden) {
            if (slideShowInfo.Length < 19) {
                throw new InvalidDataException("The slide-show information atom is too short for its flags.");
            }
            slideShowInfo[18] = hidden
                ? unchecked((byte)(slideShowInfo[18] | 0x04))
                : unchecked((byte)(slideShowInfo[18] & ~0x04));
            return slideShowInfo;
        }

        private static byte[] BuildSlideShowInfo(bool hidden) {
            var payload = new byte[16];
            payload[10] = hidden ? (byte)0x05 : (byte)0x01;
            return BuildRecord(version: 0, instance: 0, RecordSlideShowSlideInfoAtom, payload);
        }

        private static LegacyPptBounds GetBounds(PowerPointShape shape) {
            OfficeRect bounds = shape.GetInheritedBounds();
            int left = ToMasterUnits(bounds.Left.ToEmus());
            int top = ToMasterUnits(bounds.Top.ToEmus());
            int width = Math.Max(0, ToMasterUnits(bounds.Width.ToEmus()));
            int height = Math.Max(0, ToMasterUnits(bounds.Height.ToEmus()));
            return new LegacyPptBounds(left, top, width, height);
        }

        /// <summary>Gets the anchor of a shape that was moved, resized or turned on its side since it was loaded.</summary>
        private static LegacyPptBounds? GetChangedBounds(PowerPointShape shape, LegacyPptShapeProjection projection) {
            // An anchor outside the range the document model can hold is only read approximately, so an unedited one stays.
            bool isTurned = LegacyPptWriter.HasTurnedAnchor(shape);
            bool moved = !projection.ProjectedBounds.Equals(shape.GetInheritedBounds());
            if (!moved && isTurned == projection.HasTurnedAnchor) return null;
            LegacyPptBounds bounds = (moved ? GetBounds(shape) : projection.Bounds).ExchangeSides(isTurned);
            return BoundsEqual(bounds, projection.Bounds.ExchangeSides(projection.HasTurnedAnchor)) ? null : bounds;
        }

        private static bool IsGroupDescriptor(LegacyPptRecord record) => record.Type == OfficeArtSpContainer
            && record.Children.Any(child => child.Type == OfficeArtFspgr);

        private static byte[] BuildAnchor(ushort type, ushort instance, LegacyPptBounds bounds, bool childAnchorUsesEmus) {
            int right = checked(bounds.Left + bounds.Width);
            int bottom = checked(bounds.Top + bounds.Height);
            if (type == OfficeArtChildAnchor) {
                var childPayload = new byte[16];
                int[] edges = { bounds.Left, bounds.Top, right, bottom };
                for (int index = 0; index < edges.Length; index++) {
                    WriteInt32(childPayload, index * 4,
                        childAnchorUsesEmus ? LegacyPptGroupCoordinates.ToEmus(edges[index]) : edges[index]);
                }
                return BuildRecord(version: 0, instance, type, childPayload);
            }
            if (FitsInt16(bounds.Left) && FitsInt16(bounds.Top) && FitsInt16(right) && FitsInt16(bottom)) {
                var payload = new byte[8];
                WriteInt16(payload, 0, unchecked((short)bounds.Top));
                WriteInt16(payload, 2, unchecked((short)bounds.Left));
                WriteInt16(payload, 4, unchecked((short)right));
                WriteInt16(payload, 6, unchecked((short)bottom));
                return BuildRecord(version: 0, instance, type, payload);
            }
            var largePayload = new byte[16];
            WriteInt32(largePayload, 0, bounds.Top);
            WriteInt32(largePayload, 4, bounds.Left);
            WriteInt32(largePayload, 8, right);
            WriteInt32(largePayload, 12, bottom);
            return BuildRecord(version: 0, instance, type, largePayload);
        }

        private static bool MatchesProjectedKind(PowerPointShape shape, LegacyPptShapeKind kind) {
            if (kind == LegacyPptShapeKind.TextBox) {
                return shape is PowerPointTextBox;
            }
            if (kind == LegacyPptShapeKind.Media) {
                return shape is PowerPointMedia {
                    Kind: PowerPointMediaKind.Audio
                };
            }
            if (kind == LegacyPptShapeKind.Picture) return shape is PowerPointImage;
            if (kind == LegacyPptShapeKind.OleObject) {
                return shape is PowerPointEmbeddedObject;
            }
            if (kind == LegacyPptShapeKind.Connector) return shape is PowerPointConnector;
            if (kind == LegacyPptShapeKind.Table) return shape is PowerPointTable;
            if (kind == LegacyPptShapeKind.Group) return shape is PowerPointGroupShape;
            if (shape is not PowerPointAutoShape autoShape) return false;
            if (kind == LegacyPptShapeKind.AutoShape) return autoShape.ShapeType.HasValue
                || !autoShape.XmlElement.Child(LegacyPptXml.P, "spPr").Child(LegacyPptXml.A, "custGeom").IsNone;
            if (kind == LegacyPptShapeKind.Rectangle) return autoShape.ShapeType == OfficePresetShapeType.Rectangle;
            if (kind == LegacyPptShapeKind.Ellipse) return autoShape.ShapeType == OfficePresetShapeType.Ellipse;
            return kind == LegacyPptShapeKind.Line && autoShape.ShapeType == OfficePresetShapeType.Line;
        }

        private static bool HasOnlyPlainProjectedText(OfficeXmlNode shape) {
            OfficeXmlNode textBody = shape.Is(LegacyPptXml.P, "sp")
                ? shape.Child(LegacyPptXml.P, "txBody")
                : default;
            if (textBody.IsNone) return true;
            if (textBody.SchemaDescendants(LegacyPptXml.A, "fld").Count > 0) {
                return false;
            }
            return !textBody.SchemaDescendants(LegacyPptXml.A, "rPr").Any(properties =>
                       HasAttributes(properties) || properties.Children().ToList().Any(child =>
                           !child.Is(LegacyPptXml.A, "hlinkClick")
                           && !child.Is(LegacyPptXml.A, "hlinkMouseOver")))
                && !textBody.SchemaDescendants(LegacyPptXml.A, "pPr").Any(properties =>
                    HasAttributes(properties) || !properties.FirstChild.IsNone)
                && !textBody.SchemaDescendants(LegacyPptXml.A, "endParaRPr").Any(properties =>
                    HasAttributes(properties) || !properties.FirstChild.IsNone);
        }

        private static bool HasAttributes(OfficeXmlNode element) {
            if (element.Tree is not { } tree) return false;
            int count = tree.AttributeCountOf(element.Node);
            for (int index = 0; index < count; index++) {
                tree.GetAttributeAt(element.Node, index, out int namespaceId, out string localName, out _);
                if (namespaceId == OfficeXmlNamespaces.Xmlns
                    || namespaceId == OfficeXmlNamespaces.None && localName == "xmlns") continue;
                return true;
            }
            return false;
        }

        private static bool MatchesProjectedTextFormatting(LegacyPptProjectedShape textBox,
            LegacyPptShapeProjection projection) =>
            projection.TextFormattingFingerprint == null
                ? HasOnlyPlainProjectedText(textBox.Element)
                : projection.TextFormattingMatches(textBox);

        private static bool BoundsEqual(LegacyPptBounds left, LegacyPptBounds right) =>
            left.Left == right.Left && left.Top == right.Top && left.Width == right.Width && left.Height == right.Height;

        private static string NormalizeLogicalText(string value) => (value ?? string.Empty)
            .Replace("\r\n", "\n").Replace("\r", "\n");

        private static int ToMasterUnits(long emus) => checked((int)Math.Round(
            emus / 1587.5d, MidpointRounding.AwayFromZero));

        private static bool FitsInt16(int value) => value >= short.MinValue && value <= short.MaxValue;

        private static byte[] BuildRecord(byte version, ushort instance, ushort type, byte[] payload) {
            var bytes = new byte[checked(8 + payload.Length)];
            WriteUInt16(bytes, 0, unchecked((ushort)((instance << 4) | version)));
            WriteUInt16(bytes, 2, type);
            WriteUInt32(bytes, 4, unchecked((uint)payload.Length));
            Buffer.BlockCopy(payload, 0, bytes, 8, payload.Length);
            return bytes;
        }

        private static byte[] Concat(IEnumerable<byte[]> records) {
            byte[][] values = records.ToArray();
            var result = new byte[values.Sum(record => record.Length)];
            int offset = 0;
            foreach (byte[] record in values) {
                Buffer.BlockCopy(record, 0, result, offset, record.Length);
                offset += record.Length;
            }
            return result;
        }

        private static void AppendUInt32(ICollection<byte> bytes, uint value) {
            bytes.Add(unchecked((byte)value));
            bytes.Add(unchecked((byte)(value >> 8)));
            bytes.Add(unchecked((byte)(value >> 16)));
            bytes.Add(unchecked((byte)(value >> 24)));
        }

        private static void WriteInt16(byte[] bytes, int offset, short value) =>
            WriteUInt16(bytes, offset, unchecked((ushort)value));

        private static uint ReadUInt32(byte[] bytes, int offset) => unchecked((uint)(bytes[offset]
            | bytes[offset + 1] << 8 | bytes[offset + 2] << 16 | bytes[offset + 3] << 24));

        private static void WriteUInt16(byte[] bytes, int offset, ushort value) {
            bytes[offset] = unchecked((byte)value);
            bytes[offset + 1] = unchecked((byte)(value >> 8));
        }

        private static void WriteInt32(byte[] bytes, int offset, int value) =>
            WriteUInt32(bytes, offset, unchecked((uint)value));

        private static void WriteUInt32(byte[] bytes, int offset, uint value) {
            bytes[offset] = unchecked((byte)value);
            bytes[offset + 1] = unchecked((byte)(value >> 8));
            bytes[offset + 2] = unchecked((byte)(value >> 16));
            bytes[offset + 3] = unchecked((byte)(value >> 24));
        }

        private readonly struct RecordRewrite {
            internal RecordRewrite(byte[] bytes, bool changed, int patchedShapeCount) {
                Bytes = bytes;
                Changed = changed;
                PatchedShapeCount = patchedShapeCount;
            }

            internal byte[] Bytes { get; }

            internal bool Changed { get; }

            internal int PatchedShapeCount { get; }
        }

        private sealed class ProjectedShapeEdit {
            internal ProjectedShapeEdit(LegacyPptBounds? bounds,
                IReadOnlyList<LegacyPptWriter.LegacyPptWriterInteraction>? interactions,
                bool rewriteAnimation,
                LegacyPptWriter.LegacyPptWriterAnimation? animation,
                bool rewritePlaceholder,
                LegacyPptWriter.LegacyPptWriterPlaceholder? placeholder) {
                Bounds = bounds;
                Interactions = interactions;
                RewriteAnimation = rewriteAnimation;
                Animation = animation;
                RewritePlaceholder = rewritePlaceholder;
                Placeholder = placeholder;
            }

            internal LegacyPptBounds? Bounds { get; }

            /// <summary>Gets the changed links and actions of the shape itself; those of its text go with the text.</summary>
            internal IReadOnlyList<LegacyPptWriter.LegacyPptWriterInteraction>? Interactions { get; }

            internal bool RewriteAnimation { get; }

            internal LegacyPptWriter.LegacyPptWriterAnimation? Animation { get; }

            internal bool RewritePlaceholder { get; }

            internal LegacyPptWriter.LegacyPptWriterPlaceholder? Placeholder {
                get;
            }

            internal PowerPointImage? PictureFormatting { get; set; }

            internal PowerPointShape? ShapeTransform { get; set; }

            internal PowerPointShape? ShapeGeometry { get; set; }

            internal PowerPointGroupShape? GroupCoordinate { get; set; }

            internal PowerPointShape? ShapeVisualStyle { get; set; }

            internal PowerPointShape? ShapeVisibility { get; set; }

            internal PowerPointShape? ShapeMetadata { get; set; }

            internal PowerPointTextBox? TextFrame { get; set; }

            /// <summary>Gets or sets the changed text when its original records can carry it.</summary>
            internal LegacyPptTextReplacement? TextReplacement { get; set; }

            /// <summary>Gets or sets what changed about the text when that goes beyond the characters.</summary>
            internal TextPatch? TextPatch { get; set; }

            /// <summary>Gets or sets the change of outline text whose ruler the shape still holds.</summary>
            internal TextPatch? RulerPatch { get; set; }

            /// <summary>Gets or sets the changed properties of a table cell's shape.</summary>
            internal LegacyPptWriter.ShapePropertyPatch? Properties { get; set; }

            /// <summary>Gets or sets what a border line of a table becomes.</summary>
            internal IReadOnlyList<LinePart>? LineParts { get; set; }

            internal bool LineIsHorizontal { get; set; }

            /// <summary>Gets or sets what changed in the Open XML copy of a table, which its group holds.</summary>
            internal TableCopyEdit? TableCopy { get; set; }

            /// <summary>Gets the new shapes that follow this one.</summary>
            internal List<byte[]> FollowingShapes { get; } = new();

            internal bool HasChanges => Bounds.HasValue || TextReplacement != null
                || Interactions != null || RewriteAnimation || RewritePlaceholder
                || PictureFormatting != null || ShapeTransform != null || ShapeGeometry != null
                || GroupCoordinate != null || ShapeVisualStyle != null || ShapeVisibility != null
                || ShapeMetadata != null || TextPatch != null || RulerPatch != null || TextFrame != null
                || Properties != null || LineParts != null || TableCopy != null || FollowingShapes.Count > 0;
        }
    }
}
