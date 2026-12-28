using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt {
    /// <summary>
    /// Resolves title and body text that a slide's text box does not hold itself. PowerPoint 97-2003 keeps this text
    /// behind the slide's entry in the document slide list, and the text box only names its position there.
    /// </summary>
    internal sealed partial class LegacyPptDocument {
        private const ushort RecordOutlineTextRefAtom = 0x0F9E;
        private const ushort RecordOutlineTextProps9 = 0x0FAE;
        private const ushort RecordOutlineTextPropsHeader9Atom = 0x0FAF;

        // Extended paragraph formatting of outline text, by slide identifier and position of the text on the slide.
        private readonly Dictionary<(uint SlideId, int Index), LegacyPptRecord> _outlineStyles9 = new();
        private IReadOnlyList<IReadOnlyList<LegacyPptRecord>> _currentOutlineTexts =
            Array.Empty<IReadOnlyList<LegacyPptRecord>>();
        private readonly HashSet<int> _usedOutlineTexts = new();
        private uint _currentOutlineSlideId;

        /// <summary>Groups the text records that follow each slide entry of the slide list.</summary>
        private static Dictionary<LegacyPptRecord, IReadOnlyList<IReadOnlyList<LegacyPptRecord>>> ReadOutlineTexts(
            LegacyPptRecord slideList) {
            var result = new Dictionary<LegacyPptRecord, IReadOnlyList<IReadOnlyList<LegacyPptRecord>>>();
            List<IReadOnlyList<LegacyPptRecord>>? texts = null;
            List<LegacyPptRecord>? current = null;
            foreach (LegacyPptRecord record in slideList.Children) {
                if (record.Type == RecordSlidePersistAtom) {
                    texts = new List<IReadOnlyList<LegacyPptRecord>>();
                    current = null;
                    result[record] = texts;
                    continue;
                }
                if (record.Type == RecordTextHeaderAtom && texts != null) {
                    current = new List<LegacyPptRecord>();
                    texts.Add(current);
                }
                current?.Add(record);
            }
            return result;
        }

        private void SelectOutlineTexts(IReadOnlyList<IReadOnlyList<LegacyPptRecord>> texts, uint slideId) {
            _currentOutlineTexts = texts;
            _usedOutlineTexts.Clear();
            _currentOutlineSlideId = slideId;
        }

        private void ClearOutlineTexts() => _currentOutlineTexts = Array.Empty<IReadOnlyList<LegacyPptRecord>>();

        /// <summary>
        /// Returns the text box with the referenced text records in front of its own records, such as its ruler. Each text
        /// belongs to one text box, so a second reference to it does not multiply the text.
        /// </summary>
        private LegacyPptRecord? ResolveOutlineText(LegacyPptRecord? textbox, LegacyPptImportOptions options,
            out LegacyPptRecord? style9) {
            style9 = null;
            LegacyPptRecord? reference = textbox?.Children.FirstOrDefault(record =>
                record.Type == RecordOutlineTextRefAtom);
            if (textbox == null || reference == null) return textbox;
            int index = reference.PayloadLength >= 4 ? reference.ReadInt32(0) : -1;
            if (index < 0 || index >= _currentOutlineTexts.Count) {
                if (options.ReportUnsupportedContent) {
                    AddDiagnostic("ppt-outline-text-missing", OfficeDiagnosticSeverity.Warning,
                        "A text box refers to title or body text that the slide list does not contain.",
                        reference.Offset);
                }
                return textbox;
            }
            if (!_usedOutlineTexts.Add(index)) {
                if (options.ReportUnsupportedContent) {
                    AddDiagnostic("ppt-outline-text-repeated", OfficeDiagnosticSeverity.Warning,
                        "A text box refers to title or body text that another text box of the slide already shows; it stays empty.",
                        reference.Offset);
                }
                return textbox;
            }
            _outlineStyles9.TryGetValue((_currentOutlineSlideId, index), out style9);
            return textbox.WithChildren(_currentOutlineTexts[index].Concat(textbox.Children));
        }

        private void ParseOutlineStyles9(LegacyPptRecord document, LegacyPptImportOptions options) {
            foreach (LegacyPptRecord blob in document.Children
                         .Where(record => record.Type == RecordDocumentInfoList)
                         .SelectMany(record => record.Children).Where(record => record.Type == RecordProgTags)
                         .SelectMany(record => record.Children).Where(IsPpt9BinaryTag)
                         .SelectMany(record => record.Children)
                         .Where(record => record.Type == RecordBinaryTagDataBlob)) {
                IReadOnlyList<LegacyPptRecord> records;
                try {
                    records = LegacyPptRecordReader.ReadSequence(blob.CopyRecordBytes(), 8, blob.PayloadLength,
                        options, _recordBudget);
                } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
                    // The hyperlink reader reports the malformed tag.
                    continue;
                }
                foreach (LegacyPptRecord container in records.Where(record =>
                             record.Type == RecordOutlineTextProps9)) {
                    LegacyPptRecord? header = null;
                    foreach (LegacyPptRecord record in container.Children) {
                        if (record.Type == RecordStyleTextProp9Atom && header?.PayloadLength >= 4) {
                            _outlineStyles9[(header.ReadUInt32(0), header.Instance)] = record;
                        }
                        header = record.Type == RecordOutlineTextPropsHeader9Atom ? record : null;
                    }
                }
            }
        }
    }
}
