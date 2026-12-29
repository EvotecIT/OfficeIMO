using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>
    /// Reassembles MsoDrawing OfficeArt payloads that continue into following BIFF Continue records.
    /// </summary>
    internal sealed class BiffDrawingContinuationImportState {
        private readonly string _sheetName;
        private readonly List<LegacyXlsDrawingRecord> _drawingRecords;
        private readonly LegacyXlsDecodedImageBudget? _decodedImageBudget;
        private PendingDrawing? _pendingDrawing;

        internal BiffDrawingContinuationImportState(
            string sheetName,
            List<LegacyXlsDrawingRecord> drawingRecords,
            LegacyXlsDecodedImageBudget? decodedImageBudget = null) {
            _sheetName = sheetName ?? throw new ArgumentNullException(nameof(sheetName));
            _drawingRecords = drawingRecords ?? throw new ArgumentNullException(nameof(drawingRecords));
            _decodedImageBudget = decodedImageBudget;
        }

        internal bool TryReadDrawing(
            BiffRecord record,
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<XlsImportDiagnostic> diagnostics,
            bool reportDiagnostics) {
            if (_pendingDrawing != null || record.Type != (ushort)BiffRecordType.Drawing) {
                return false;
            }

            bool requiresContinuation = TryGetRequiredPayloadLength(record.Payload, out int requiredPayloadLength)
                && requiredPayloadLength > record.Payload.Length;
            LegacyXlsDecodedImageBudget? preliminaryBudget = requiresContinuation ? _decodedImageBudget?.Copy() : _decodedImageBudget;
            if (!BiffDrawingMetadataReader.TryRead(record, _sheetName, out LegacyXlsDrawingRecord? drawingRecord, preliminaryBudget)) {
                return false;
            }

            _drawingRecords.Add(drawingRecord!);
            if (!requiresContinuation) {
                if (!drawingRecord!.HasSupportedDrawingMetadata) {
                    AddUnsupportedFeature(
                        unsupportedFeatures,
                        preservedFeatureRecords,
                        diagnostics,
                        reportDiagnostics,
                        record.Type,
                        record.Offset,
                        record.Payload.Length);
                }

                return true;
            }

            _pendingDrawing = new PendingDrawing(
                _drawingRecords.Count - 1,
                record.Type,
                record.Offset,
                requiredPayloadLength,
                record.Payload);
            return true;
        }

        internal bool TryReadContinue(
            byte[] payload,
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<XlsImportDiagnostic> diagnostics,
            bool reportDiagnostics,
            out BiffRecord? assembledRecord) {
            assembledRecord = null;
            if (_pendingDrawing == null) {
                return false;
            }

            _pendingDrawing.AppendContinuation(payload);
            if (_pendingDrawing.Complete) {
                assembledRecord = CompletePending(unsupportedFeatures, preservedFeatureRecords, diagnostics, reportDiagnostics);
            }

            return true;
        }

        private BiffRecord CompletePending(
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<XlsImportDiagnostic> diagnostics,
            bool reportDiagnostics) {
            bool complete = _pendingDrawing!.Complete;
            byte[] assembledPayload = _pendingDrawing.GetAssembledPayload();
            var completedRecord = new BiffRecord(_pendingDrawing.RecordType, _pendingDrawing.RecordOffset, assembledPayload);
            if (BiffDrawingMetadataReader.TryRead(completedRecord, _sheetName, out LegacyXlsDrawingRecord? drawingRecord, _decodedImageBudget)) {
                _drawingRecords[_pendingDrawing.DrawingRecordIndex] = drawingRecord!;
                // Without its anchor the first shape was cut off, not only the drawing around it.
                if (!drawingRecord!.HasSupportedDrawingMetadata || !complete && drawingRecord.AnchorEntries.Count == 0) {
                    AddUnsupportedFeature(
                        unsupportedFeatures,
                        preservedFeatureRecords,
                        diagnostics,
                        reportDiagnostics,
                        _pendingDrawing.RecordType,
                        _pendingDrawing.RecordOffset,
                        assembledPayload.Length);
                }
            } else {
                AddUnsupportedFeature(
                    unsupportedFeatures,
                    preservedFeatureRecords,
                    diagnostics,
                    reportDiagnostics,
                    _pendingDrawing.RecordType,
                    _pendingDrawing.RecordOffset,
                    assembledPayload.Length);
            }

            _pendingDrawing = null;
            return completedRecord;
        }

        /// <summary>
        /// Ends a drawing whose continuation stopped. The first record of a sheet states the length of all its shapes, of which
        /// it holds only the first; returns that shape when it took several records.
        /// </summary>
        internal BiffRecord? AddUnresolvedFeatures(
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<XlsImportDiagnostic> diagnostics,
            bool reportDiagnostics) {
            if (_pendingDrawing == null) {
                return null;
            }

            if (_pendingDrawing.Continued) {
                return CompletePending(unsupportedFeatures, preservedFeatureRecords, diagnostics, reportDiagnostics);
            }

            // Nothing followed, so the drawing stays as it is and its images count now.
            var record = new BiffRecord(_pendingDrawing.RecordType, _pendingDrawing.RecordOffset, _pendingDrawing.GetAssembledPayload());
            if (BiffDrawingMetadataReader.TryRead(record, _sheetName, out LegacyXlsDrawingRecord? counted, _decodedImageBudget))
                _drawingRecords[_pendingDrawing.DrawingRecordIndex] = counted!;
            LegacyXlsDrawingRecord drawingRecord = _drawingRecords[_pendingDrawing.DrawingRecordIndex];
            if (!drawingRecord.HasSupportedDrawingMetadata) {
                AddUnsupportedFeature(
                    unsupportedFeatures,
                    preservedFeatureRecords,
                    diagnostics,
                    reportDiagnostics,
                    _pendingDrawing.RecordType,
                    _pendingDrawing.RecordOffset,
                    _pendingDrawing.AvailableLength);
            }

            _pendingDrawing = null;
            return null;
        }

        internal static bool RequiresContinuation(BiffRecord record) {
            return record.Type == (ushort)BiffRecordType.Drawing
                && TryGetRequiredPayloadLength(record.Payload, out int requiredPayloadLength)
                && requiredPayloadLength > record.Payload.Length;
        }

        /// <summary>Whether a Continue record that ends nothing before it holds the next group, shape or text box of the drawing.</summary>
        internal static bool StartsShape(byte[] payload) =>
            payload.Length >= 8 && BiffRecordReader.ReadUInt16(payload, 2) is (0xF003 or 0xF004 or 0xF00D) && BiffRecordReader.ReadUInt32(payload, 4) <= int.MaxValue - 8;

        private static bool TryGetRequiredPayloadLength(byte[] payload, out int requiredPayloadLength) {
            requiredPayloadLength = 0;
            if (payload.Length < 8) {
                return false;
            }

            uint escherPayloadLength = BiffRecordReader.ReadUInt32(payload, 4);
            if (escherPayloadLength > int.MaxValue - 8) {
                return false;
            }

            requiredPayloadLength = checked(8 + (int)escherPayloadLength);
            return true;
        }

        private void AddUnsupportedFeature(
            List<XlsUnsupportedFeature> unsupportedFeatures,
            List<XlsPreservedFeatureRecord> preservedFeatureRecords,
            List<XlsImportDiagnostic> diagnostics,
            bool reportDiagnostics,
            ushort recordType,
            int recordOffset,
            int payloadLength) {
            XlsUnsupportedFeature feature = BiffUnsupportedRecordDiagnostics.CreateUnsupportedRecordFeature(
                recordType,
                recordOffset,
                _sheetName);
            unsupportedFeatures.Add(feature);
            if (BiffUnsupportedRecordDiagnostics.TryCreatePreservedFeatureRecord(feature, payloadLength, out XlsPreservedFeatureRecord? preservedRecord)) {
                preservedFeatureRecords.Add(preservedRecord!);
            }

            if (reportDiagnostics) {
                BiffUnsupportedRecordDiagnostics.AddUnsupportedRecordDiagnostic(
                    diagnostics,
                    recordType,
                    recordOffset,
                    _sheetName);
            }
        }

        private sealed class PendingDrawing {
            private readonly MemoryStream _payload;

            internal PendingDrawing(
                int drawingRecordIndex,
                ushort recordType,
                int recordOffset,
                int requiredLength,
                byte[] initialPayload) {
                DrawingRecordIndex = drawingRecordIndex;
                RecordType = recordType;
                RecordOffset = recordOffset;
                RequiredLength = requiredLength;
                // The declared length comes from the file; the buffer grows with the continuation records that
                // actually arrive instead of reserving it up front.
                _payload = new MemoryStream(Math.Max(0, Math.Min(requiredLength, 64 * 1024)));
                Append(initialPayload);
            }

            internal int DrawingRecordIndex { get; }

            internal ushort RecordType { get; }

            internal int RecordOffset { get; }

            internal int RequiredLength { get; }

            internal int AvailableLength => checked((int)_payload.Length);

            internal bool Complete => _payload.Length >= RequiredLength;

            internal bool Continued { get; private set; }

            internal void AppendContinuation(byte[] payload) {
                Continued = true;
                Append(payload);
            }

            private void Append(byte[] payload) {
                ArgumentNullException.ThrowIfNull(payload);

                int bytesNeeded = RequiredLength - checked((int)_payload.Length);
                if (bytesNeeded <= 0) {
                    return;
                }

                int bytesToWrite = Math.Min(bytesNeeded, payload.Length);
                _payload.Write(payload, 0, bytesToWrite);
            }

            internal byte[] GetAssembledPayload() {
                return _payload.ToArray();
            }
        }
    }
}
