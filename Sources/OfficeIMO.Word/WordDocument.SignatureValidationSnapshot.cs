using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private static void EnsureSignatureSnapshotPartCount(int openXmlPartCount, int dataPartCount, int maxPackageParts) {
            if (openXmlPartCount > maxPackageParts - dataPartCount) {
                throw new SignatureValidationSnapshotResourceException(
                    "The OPC package contains more than " + maxPackageParts +
                    " parts while creating the current-state validation snapshot.");
            }
        }

        private static void ReserveSignatureSnapshotPayload(
            ref long retainedPayloadBytes,
            long payloadBytes,
            long maxRetainedPayloadBytes,
            Uri partUri) {
            if (payloadBytes > maxRetainedPayloadBytes - retainedPayloadBytes) {
                throw new SignatureValidationSnapshotResourceException(
                    "Pending package payloads exceed the " + maxRetainedPayloadBytes +
                    " byte aggregate validation-snapshot retention limit while reading " + partUri + ".");
            }
            retainedPayloadBytes += payloadBytes;
        }

        private sealed class SignatureValidationSnapshotMemoryStream : MemoryStream {
            private readonly long _maxBytes;

            internal SignatureValidationSnapshotMemoryStream(long maxBytes) {
                _maxBytes = maxBytes;
            }

            public override void Write(byte[] buffer, int offset, int count) {
                EnsureWithinLimit(Math.Max(Length, checked(Position + count)));
                base.Write(buffer, offset, count);
            }

            public override void WriteByte(byte value) {
                EnsureWithinLimit(Math.Max(Length, checked(Position + 1)));
                base.WriteByte(value);
            }

            public override void SetLength(long value) {
                EnsureWithinLimit(value);
                base.SetLength(value);
            }

            private void EnsureWithinLimit(long value) {
                if (value > _maxBytes) {
                    throw new SignatureValidationSnapshotResourceException(
                        "The current OPC package exceeds the " + _maxBytes +
                        " byte validation-snapshot limit.");
                }
            }
        }

        private sealed class SignatureValidationPartWriteStream : Stream {
            private readonly Stream _inner;
            private readonly long _maxBytes;
            private readonly string? _partName;
            private long _written;

            internal SignatureValidationPartWriteStream(Stream inner, long maxBytes, string? partName = null) {
                _inner = inner;
                _maxBytes = maxBytes;
                _partName = partName;
            }

            private SignatureValidationSnapshotResourceException TooLarge() => new(
                (_partName == null ? "A pending package part" : "The pending package part " + _partName) +
                " exceeds the " + _maxBytes + " byte validation-snapshot serialization limit.");

            public override bool CanRead => false;
            public override bool CanSeek => false;
            public override bool CanWrite => true;
            public override long Length => _written;
            public override long Position { get => _written; set => throw new NotSupportedException(); }
            public override void Flush() => _inner.Flush();
            public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();

            public override void Write(byte[] buffer, int offset, int count) {
                long next = checked(_written + count);
                if (next > _maxBytes) {
                    throw TooLarge();
                }
                _inner.Write(buffer, offset, count);
                _written = next;
            }

            public override void WriteByte(byte value) {
                if (_written >= _maxBytes) {
                    throw TooLarge();
                }
                _inner.WriteByte(value);
                _written++;
            }
        }

        private sealed class SignatureValidationSnapshotResourceException : Exception {
            internal SignatureValidationSnapshotResourceException(string message) : base(message) { }
        }

    }
}
