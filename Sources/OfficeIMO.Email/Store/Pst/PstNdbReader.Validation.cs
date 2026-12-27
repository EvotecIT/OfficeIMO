using static OfficeIMO.Email.Store.PstAllocationMapLayout;

namespace OfficeIMO.Email.Store;

internal sealed partial class PstNdbReader {
    internal EmailStoreStructuralValidationResult ValidateStructure(
        EmailStoreValidationOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(options);
        var context = new StructuralValidationContext(
            _stream, _header, options, cancellationToken);
        return context.Validate();
    }

    private sealed class StructuralValidationContext {
        private readonly Stream _stream;
        private readonly PstHeader _header;
        private readonly EmailStoreValidationOptions _options;
        private readonly CancellationToken _cancellationToken;
        private readonly List<EmailDiagnostic> _diagnostics =
            new List<EmailDiagnostic>();
        private readonly HashSet<long> _visitedPages = new HashSet<long>();
        private readonly List<PstBlockReference> _blocks = new List<PstBlockReference>();
        private int _pagesExamined;
        private int _blocksExamined;
        private long _bytesExamined;
        private int _failures;
        private bool _wasTruncated;
        private long _lastReferencedByte;

        internal StructuralValidationContext(Stream stream, PstHeader header,
            EmailStoreValidationOptions options, CancellationToken cancellationToken) {
            _stream = stream;
            _header = header;
            _options = options;
            _cancellationToken = cancellationToken;
        }

        internal EmailStoreStructuralValidationResult Validate() {
            TraversePage(_header.BbtRootOffset, _header.BbtRootBid, 0x80,
                isBlockTree: true, depth: 0);
            TraversePage(_header.NbtRootOffset, _header.NbtRootBid, 0x81,
                isBlockTree: false, depth: 0);
            ValidateUnicodePstAllocationMaps();
            foreach (PstBlockReference block in _blocks) {
                if (!TryReserveBlock(block)) break;
                ValidateBlock(block);
            }
            return new EmailStoreStructuralValidationResult(
                supported: true, _pagesExamined, _blocksExamined, _bytesExamined,
                _failures, _wasTruncated, _diagnostics.ToArray());
        }

        private void ValidateUnicodePstAllocationMaps() {
            if (_header.DeclaredUnicodePstLength is not ulong declaredLength) return;

            long sourceLength = _stream.Length;
            long readableLength = (long)Math.Min(declaredLength, (ulong)sourceLength);
            if (declaredLength > (ulong)sourceLength) {
                AddPageFailure("EMAIL_STORE_PST_DECLARED_EOF",
                    "The declared length of this PST exceeds the available source bytes.", sourceLength);
            } else if (declaredLength < (ulong)_lastReferencedByte) {
                AddPageFailure("EMAIL_STORE_PST_DECLARED_EOF",
                    "The declared length of this PST ends before its referenced pages or blocks.", 184);
                readableLength = sourceLength;
            }

            ValidateFreeMapPages(FirstFmapOffset, FmapInterval, 0x82, readableLength);
            ValidateFreeMapPages(FirstFpmapOffset, FpmapInterval, 0x85, readableLength);
        }

        private void ValidateFreeMapPages(long offset, long interval, byte expectedType, long readableLength) {
            for (; offset < readableLength; offset += interval) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (offset > readableLength - _header.PageSize) {
                    AddPageFailure("EMAIL_STORE_PST_PAGE_BOUNDS",
                        "A PST allocation map page extends beyond the end of the store.", offset);
                    return;
                }
                if (!TryReservePage()) return;
                try {
                    byte[] page = PstBinary.ReadAt(_stream, offset, _header.PageSize);
                    if (!ValidatePageTrailer(page, offset, (ulong)offset, expectedType)) _failures++;
                } catch (Exception exception) when (exception is InvalidDataException || exception is EndOfStreamException) {
                    AddPageFailure("EMAIL_STORE_PST_PAGE_BOUNDS", exception.Message, offset);
                }
            }
        }

        private void TraversePage(long offset, ulong expectedBid, byte expectedType,
            bool isBlockTree, int depth) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (depth > 64) {
                AddPageFailure("EMAIL_STORE_PST_PAGE_DEPTH",
                    "A PST B-tree exceeds the structural validation depth limit.", offset);
                return;
            }
            if (!_visitedPages.Add(offset)) {
                AddPageFailure("EMAIL_STORE_PST_PAGE_REUSED",
                    "A PST B-tree page is referenced more than once.", offset);
                return;
            }
            if (!TryReservePage()) return;

            byte[] page;
            try {
                if (offset < 0 || offset % _header.PageSize != 0 ||
                    offset > _stream.Length - _header.PageSize) {
                    throw new InvalidDataException(
                        "A PST B-tree page is misaligned or outside the source stream.");
                }
                page = PstBinary.ReadAt(_stream, offset, _header.PageSize);
                _lastReferencedByte = Math.Max(_lastReferencedByte, offset + _header.PageSize);
            } catch (Exception exception) when (
                exception is InvalidDataException || exception is EndOfStreamException) {
                AddPageFailure("EMAIL_STORE_PST_PAGE_BOUNDS", exception.Message, offset);
                return;
            }

            bool invalid = !ValidatePageTrailer(page, offset, expectedBid, expectedType);
            int metadataOffset = _header.PageSize - _header.PageTrailerSize -
                _header.BTreeMetadataSize;
            int count;
            int entrySize;
            int level;
            try {
                if (_header.Variant == PstVariant.Unicode4K) {
                    count = EmailBinary.ReadUInt16(page, metadataOffset);
                    entrySize = page[metadataOffset + 4];
                    level = page[metadataOffset + 5];
                } else {
                    count = page[metadataOffset];
                    entrySize = page[metadataOffset + 2];
                    level = page[metadataOffset + 3];
                }
                if (entrySize <= 0 || checked(count * entrySize) > metadataOffset) {
                    throw new InvalidDataException(
                        "A PST B-tree page has an invalid entry layout.");
                }
            } catch (Exception exception) when (
                exception is InvalidDataException || exception is OverflowException) {
                AddPageDiagnostic("EMAIL_STORE_PST_PAGE_LAYOUT", exception.Message, offset);
                _failures++;
                return;
            }

            int keySize = _header.IsUnicode ? 8 : 4;
            int bidSize = _header.IsUnicode ? 8 : 4;
            int minimumEntrySize = level > 0
                ? keySize + bidSize + (_header.IsUnicode ? 8 : 4)
                : isBlockTree
                    ? (_header.IsUnicode ? 20 : 12)
                    : (_header.IsUnicode ? 28 : 16);
            if (entrySize < minimumEntrySize) {
                AddPageDiagnostic("EMAIL_STORE_PST_PAGE_ENTRY_TRUNCATED",
                    "A PST B-tree entry is shorter than its required fields.", offset);
                _failures++;
                return;
            }
            if (!ValidateKeyOrder(page, count, entrySize, keySize, isBlockTree, offset)) {
                invalid = true;
            }

            if (level > 0) {
                for (int index = 0; index < count; index++) {
                    int entryOffset = checked(index * entrySize);
                    ulong childBid = _header.IsUnicode
                        ? EmailBinary.ReadUInt64(page, entryOffset + keySize)
                        : EmailBinary.ReadUInt32(page, entryOffset + keySize);
                    ulong rawChildOffset = _header.IsUnicode
                        ? EmailBinary.ReadUInt64(page, entryOffset + keySize + bidSize)
                        : EmailBinary.ReadUInt32(page, entryOffset + keySize + bidSize);
                    if (rawChildOffset > long.MaxValue) {
                        AddPageDiagnostic("EMAIL_STORE_PST_PAGE_CHILD_OFFSET",
                            "A PST B-tree child offset is outside the supported stream range.", offset);
                        invalid = true;
                        continue;
                    }
                    long childOffset = (long)rawChildOffset;
                    TraversePage(childOffset, childBid, expectedType, isBlockTree, depth + 1);
                }
            } else if (isBlockTree) {
                for (int index = 0; index < count; index++) {
                    if (_blocks.Count >= _options.MaxStructuralBlocks) {
                        _wasTruncated = true;
                        break;
                    }
                    try {
                        PstBlockReference block = ReadBlockReference(page, index * entrySize, entrySize);
                        _blocks.Add(block);
                        int allocationLength = GetBlockAllocationLength(block);
                        if (block.Offset >= 0 && block.Offset <= _stream.Length - allocationLength) {
                            _lastReferencedByte = Math.Max(_lastReferencedByte, block.Offset + allocationLength);
                        }
                    } catch (Exception exception) when (
                        exception is InvalidDataException || exception is OverflowException) {
                        AddPageDiagnostic("EMAIL_STORE_PST_BBT_ENTRY_INVALID",
                            exception.Message, offset);
                        invalid = true;
                    }
                }
            }
            if (invalid) _failures++;
        }

        private bool ValidatePageTrailer(byte[] page, long offset,
            ulong expectedBid, byte expectedType) {
            int trailerOffset = _header.PageSize - _header.PageTrailerSize;
            bool valid = true;
            if (page[trailerOffset] != expectedType ||
                page[trailerOffset + 1] != expectedType) {
                AddPageDiagnostic("EMAIL_STORE_PST_PAGE_TYPE",
                    "A PST page has an unexpected or non-repeated page type.", offset);
                valid = false;
            }
            ushort actualSignature = EmailBinary.ReadUInt16(page, trailerOffset + 2);
            int crcOffset = _header.Variant == PstVariant.Ansi
                ? trailerOffset + 8
                : trailerOffset + 4;
            int bidOffset = _header.Variant == PstVariant.Ansi
                ? trailerOffset + 4
                : trailerOffset + 8;
            uint actualCrc = EmailBinary.ReadUInt32(page, crcOffset);
            ulong actualBid = _header.IsUnicode
                ? EmailBinary.ReadUInt64(page, bidOffset)
                : EmailBinary.ReadUInt32(page, bidOffset);
            uint expectedCrc = PstCrc32.Compute(page, trailerOffset);
            if (actualCrc != expectedCrc) {
                AddPageDiagnostic("EMAIL_STORE_PST_PAGE_CRC",
                    "A PST page CRC does not match its page data.", offset);
                valid = false;
            }
            if (actualBid != expectedBid) {
                AddPageDiagnostic("EMAIL_STORE_PST_PAGE_BID",
                    "A PST page trailer BID does not match its expected identifier.", offset);
                valid = false;
            }
            ushort expectedSignature = expectedType is 0x82 or 0x85 ? (ushort)0 : PstSignature.Compute(offset, actualBid);
            if (actualSignature != expectedSignature) {
                AddPageDiagnostic("EMAIL_STORE_PST_PAGE_SIGNATURE",
                    "A PST page signature does not match its expected value.", offset);
                valid = false;
            }
            return valid;
        }

        private bool ValidateKeyOrder(byte[] page, int count, int entrySize,
            int keySize, bool isBlockTree, long offset) {
            ulong previous = 0;
            for (int index = 0; index < count; index++) {
                int entryOffset = index * entrySize;
                ulong key = keySize == 8
                    ? EmailBinary.ReadUInt64(page, entryOffset)
                    : EmailBinary.ReadUInt32(page, entryOffset);
                if (isBlockTree) key = PstBinary.NormalizeBid(key);
                if (index > 0 && key <= previous) {
                    AddPageDiagnostic("EMAIL_STORE_PST_PAGE_KEY_ORDER",
                        "PST B-tree page keys are not strictly increasing.", offset);
                    return false;
                }
                previous = key;
            }
            return true;
        }

        private PstBlockReference ReadBlockReference(byte[] page, int offset, int entrySize) {
            int minimum = _header.IsUnicode ? 20 : 12;
            if (entrySize < minimum) {
                throw new InvalidDataException("A PST BBT leaf entry is truncated.");
            }
            ulong bid = _header.IsUnicode
                ? EmailBinary.ReadUInt64(page, offset)
                : EmailBinary.ReadUInt32(page, offset);
            long blockOffset = _header.IsUnicode
                ? checked((long)EmailBinary.ReadUInt64(page, offset + 8))
                : EmailBinary.ReadUInt32(page, offset + 4);
            int storedLength = EmailBinary.ReadUInt16(
                page, offset + (_header.IsUnicode ? 16 : 8));
            int decodedLength = _header.Variant == PstVariant.Unicode4K
                ? EmailBinary.ReadUInt16(page, offset + 18)
                : storedLength;
            if (decodedLength <= 0) decodedLength = storedLength;
            return new PstBlockReference(bid, blockOffset, storedLength, decodedLength);
        }

        private void ValidateBlock(PstBlockReference block) {
            bool invalid = false;
            string location = string.Concat("block/0x",
                PstBinary.NormalizeBid(block.Bid).ToString("X", CultureInfo.InvariantCulture));
            try {
                if (block.DataLength < 0 || block.Offset < 0 ||
                    block.Offset % _header.BlockAlignment != 0) {
                    throw new InvalidDataException(
                        "A PST block has an invalid length, offset, or alignment.");
                }
                int allocationLength = GetBlockAllocationLength(block);
                if (block.Offset > _stream.Length - allocationLength) {
                    throw new InvalidDataException(
                        "A PST block allocation extends outside the source stream.");
                }
                byte[] payload = PstBinary.ReadAt(_stream, block.Offset, block.DataLength);
                long trailerPosition = checked(block.Offset + allocationLength - _header.BlockTrailerSize);
                byte[] trailer = PstBinary.ReadAt(
                    _stream, trailerPosition, _header.BlockTrailerSize);
                int storedLength = EmailBinary.ReadUInt16(trailer, 0);
                ushort actualSignature = EmailBinary.ReadUInt16(trailer, 2);
                uint actualCrc = EmailBinary.ReadUInt32(trailer, 4);
                ulong actualBid = _header.IsUnicode
                    ? EmailBinary.ReadUInt64(trailer, 8)
                    : EmailBinary.ReadUInt32(trailer, 8);
                if (storedLength != block.DataLength) {
                    AddBlockDiagnostic("EMAIL_STORE_PST_BLOCK_LENGTH",
                        "A PST block trailer length does not match its BBT entry.", location);
                    invalid = true;
                }
                if (_header.Variant == PstVariant.Unicode4K &&
                    EmailBinary.ReadUInt16(trailer, 18) != block.DecodedLength) {
                    AddBlockDiagnostic("EMAIL_STORE_PST_BLOCK_DECODED_LENGTH",
                        "A 4K OST block trailer decoded length does not match its BBT entry.", location);
                    invalid = true;
                }
                if (PstBinary.NormalizeBid(actualBid) != PstBinary.NormalizeBid(block.Bid)) {
                    AddBlockDiagnostic("EMAIL_STORE_PST_BLOCK_BID",
                        "A PST block trailer BID does not match its BBT entry.", location);
                    invalid = true;
                }
                if (actualSignature != PstSignature.Compute(block.Offset, actualBid)) {
                    AddBlockDiagnostic("EMAIL_STORE_PST_BLOCK_SIGNATURE",
                        "A PST block signature does not match its offset and BID.", location);
                    invalid = true;
                }
                if (actualCrc != PstCrc32.Compute(payload)) {
                    AddBlockDiagnostic("EMAIL_STORE_PST_BLOCK_CRC",
                        "A PST block CRC does not match its stored payload.", location);
                    invalid = true;
                }
            } catch (Exception exception) when (
                exception is InvalidDataException ||
                exception is EndOfStreamException ||
                exception is OverflowException) {
                AddBlockDiagnostic("EMAIL_STORE_PST_BLOCK_BOUNDS",
                    exception.Message, location);
                invalid = true;
            }
            if (invalid) _failures++;
        }

        private int GetBlockAllocationLength(PstBlockReference block) =>
            PstBinary.Align(checked(block.DataLength + _header.BlockTrailerSize), _header.BlockAlignment);

        private bool TryReservePage() {
            if (_pagesExamined >= _options.MaxStructuralPages ||
                _bytesExamined > _options.MaxStructuralBytes - _header.PageSize) {
                _wasTruncated = true;
                return false;
            }
            _pagesExamined++;
            _bytesExamined += _header.PageSize;
            return true;
        }

        private bool TryReserveBlock(PstBlockReference block) {
            long bytes = checked((long)block.DataLength + _header.BlockTrailerSize);
            if (_blocksExamined >= _options.MaxStructuralBlocks ||
                bytes > _options.MaxStructuralBytes ||
                _bytesExamined > _options.MaxStructuralBytes - bytes) {
                _wasTruncated = true;
                return false;
            }
            _blocksExamined++;
            _bytesExamined += bytes;
            return true;
        }

        private void AddPageFailure(string code, string message, long offset) {
            AddPageDiagnostic(code, message, offset);
            _failures++;
        }

        private void AddPageDiagnostic(string code, string message, long offset) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                code, message, OfficeDiagnosticSeverity.Error,
                string.Concat("page/0x", offset.ToString("X", CultureInfo.InvariantCulture))));
        }

        private void AddBlockDiagnostic(string code, string message, string location) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                code, message, OfficeDiagnosticSeverity.Error, location));
        }
    }
}
