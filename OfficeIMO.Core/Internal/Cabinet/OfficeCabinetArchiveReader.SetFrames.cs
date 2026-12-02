namespace OfficeIMO.Core.Internal.Cabinet;

internal static partial class OfficeCabinetArchiveReader {
    private sealed partial class Reader {
        internal (int Start, int End) ReadSetFragment(Directory volume, FolderHeader header, SetFolder logical,
            bool fromPrevious, bool toNext, long maxExpandedBytes, ref long totalExpansion) {
            if (header.Compression != logical.Compression)
                throw Error("CAB_CONTINUATION", "A continued folder changes its compression word.");
            if (header.BlockCount == 0 && (fromPrevious || toNext))
                throw Error("CAB_CONTINUATION", "A continued folder fragment has no data records.");
            if (header.DataOffset < volume.FileTableEnd || header.DataOffset > int.MaxValue)
                throw Error("CAB_DATA_OFFSET", "CAB folder data overlaps the directory or has an invalid offset.");
            int offset = (int)header.DataOffset;
            int start = offset;
            Ensure(offset, 0, "CAB folder data");
            for (int index = 0; index < header.BlockCount; index++) {
                _cancellationToken.ThrowIfCancellationRequested();
                Ensure(offset, 8 + volume.DataReserve, "CFDATA");
                var piece = new CabinetPiece(_data, offset, volume.DataReserve, UInt16(offset + 4), UInt32(offset));
                int expanded = UInt16(offset + 6);
                Ensure(piece.DataOffset, piece.Length, "CFDATA payload");
                if (expanded == 0 && (!toNext || index != header.BlockCount - 1 || piece.Length == 0))
                    throw Error("CAB_CONTINUATION", "A nonterminal CAB data record must end an outgoing folder fragment with packed bytes.", offset);
                if (expanded > maxExpandedBytes - totalExpansion)
                    throw Error("CAB_EXPANDED_LIMIT", "Declared cabinet-set expansion exceeds the configured limit.", offset);
                logical.Add(piece, expanded);
                totalExpansion += expanded;
                offset = piece.DataOffset + piece.Length;
            }
            return (start, offset);
        }
    }

    private sealed class SetFolder {
        private readonly List<CabinetPiece> _pieces = new();
        private readonly List<SetFrame> _frames = new();
        private int _firstPiece;
        private int _packed;
        private int _largestSplitFrame;
        private long _recordBytes;
        private bool _checksummed;

        internal SetFolder(ushort compression) {
            Compression = compression;
            Unsupported = CompressionDiagnostic(compression);
            if (Unsupported == null && (compression & 15) == 3 && compression != 0x0F03)
                Unsupported = "CAB_LZX_WINDOW";
        }

        internal ushort Compression { get; }
        internal string? Unsupported { get; }
        internal int FrameCount => _frames.Count;
        internal long CompressedBytes { get; private set; }
        internal long ExpandedBytes { get; private set; }
        internal long WorkBytes { get; private set; }
        internal int ChecksumFrames { get; private set; }

        internal void Add(CabinetPiece piece, int expanded) {
            int method = Compression & 15;
            int packedLimit = method == 0 ? OfficeMsZipDecoder.WindowBytes :
                method == 1 ? OfficeMsZipDecoder.MaximumCompressedBytes : ushort.MaxValue;
            if (piece.Length > packedLimit - _packed || expanded > OfficeMsZipDecoder.WindowBytes)
                throw Error("CAB_BLOCK_SIZE", "A joined cabinet frame exceeds its packed or expanded size limit.", piece.Offset);
            _pieces.Add(piece);
            _packed += piece.Length;
            _recordBytes += piece.RecordBytes;
            _checksummed |= piece.Checksum != 0;
            CompressedBytes += piece.Length;
            if (expanded == 0) return;

            if (expanded > 0x7FFF8000L - ExpandedBytes)
                throw Error("CAB_FOLDER_SIZE", "Declared cabinet folder expansion exceeds the CAB format limit.", piece.Offset);
            if (Unsupported == null) ValidateFrame(method, expanded, piece.Offset);
            int dictionary = method == 1 ? (int)Math.Min(ExpandedBytes, OfficeMsZipDecoder.WindowBytes) : 0;
            long work = OfficeCabinetWorkBudget.FrameWork(_recordBytes, expanded, dictionary);
            int pieceCount = _pieces.Count - _firstPiece;
            _frames.Add(new SetFrame(_firstPiece, pieceCount, _packed, expanded, work));
            if (pieceCount > 1) _largestSplitFrame = Math.Max(_largestSplitFrame, _packed);
            ExpandedBytes += expanded;
            WorkBytes += work;
            if (_checksummed) ChecksumFrames++;
            _firstPiece = _pieces.Count;
            _packed = 0;
            _recordBytes = 0;
            _checksummed = false;
        }

        private void ValidateFrame(int method, int expanded, int offset) {
            if (method == 0 && _packed != expanded)
                throw Error("CAB_UNCOMPRESSED", "An uncompressed cabinet frame has inconsistent sizes.", offset);
            if (method != 1) return;
            if (_packed < 2 || !HasMsZipSignature())
                throw Error("CAB_MSZIP_HEADER", "The cabinet contains an invalid assembled MSZIP frame header or size.", offset);
        }

        private bool HasMsZipSignature() {
            CabinetPiece first = _pieces[_firstPiece];
            if (first.Data[first.DataOffset] != 0x43) return false;
            if (first.Length >= 2) return first.Data[first.DataOffset + 1] == 0x4B;
            CabinetPiece second = _pieces[_firstPiece + 1];
            return second.Data[second.DataOffset] == 0x4B;
        }

        internal FolderData Open(long maximum, OfficeCabinetWorkBudget budget, CancellationToken token) {
            if (Unsupported is { } code) throw Error(code, "The cabinet set uses an unsupported compression profile.");
            if (ExpandedBytes > maximum) throw Error("CAB_EXPANDED_LIMIT", "Decoded cabinet folder exceeds the remaining size limit.");
            budget.CheckFolder(WorkBytes, ExpandedBytes);
            return new FolderData(ReadFrames(budget, token), ExpandedBytes, Compression);
        }

        private IEnumerable<FramePayload> ReadFrames(OfficeCabinetWorkBudget budget, CancellationToken token) {
            byte[]? joined = null;
            foreach (SetFrame frame in _frames) {
                token.ThrowIfCancellationRequested();
                CabinetPiece first = _pieces[frame.FirstPiece];
                budget.ConsumeFrame(frame.Work, frame.Expanded, first.Offset);
                if (frame.Pieces == 1) {
                    first.Verify();
                    yield return new FramePayload(first.Data, first.DataOffset, first.Length, frame.Expanded);
                    continue;
                }

                joined ??= new byte[_largestSplitFrame];
                int offset = 0;
                for (int index = frame.FirstPiece; index < frame.FirstPiece + frame.Pieces; index++) {
                    token.ThrowIfCancellationRequested();
                    CabinetPiece piece = _pieces[index];
                    piece.Verify();
                    Buffer.BlockCopy(piece.Data, piece.DataOffset, joined, offset, piece.Length);
                    offset += piece.Length;
                }
                yield return new FramePayload(joined, 0, frame.Packed, frame.Expanded);
            }
        }

        private readonly record struct SetFrame(int FirstPiece, int Pieces, int Packed, int Expanded, long Work);
    }

    private readonly record struct CabinetPiece(byte[] Data, int Offset, int Reserve, int Length, uint Checksum) {
        internal int DataOffset => Offset + 8 + Reserve;
        internal int RecordBytes => 8 + Reserve + Length;

        internal void Verify() {
            if (Checksum == 0) return;
            // MS-CAB section 3.1 applies separate remainder alignment to each region.
            uint actual = OfficeCabinetChecksum.Compute(Data, DataOffset, Length);
            actual = OfficeCabinetChecksum.Compute(Data, Offset + 4, 4 + Reserve, actual);
            if (Checksum != actual) throw Error("CAB_CHECKSUM", "A cabinet data fragment has an invalid checksum.", Offset);
        }
    }
}
