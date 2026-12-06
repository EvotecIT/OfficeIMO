using System.Security.Cryptography;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Creates deterministic fingerprints over a presentation package and its relationships.</summary>
    internal static class PowerPointPackageFingerprint {
        private const int MaximumPartCount = 100000;
        private const int MaximumPartDepth = 256;
        private const int MaximumRelationshipCount = 1000000;
        internal const long MaximumNormalizedXmlBytes = 64L * 1024 * 1024;
        internal const long MaximumContentBytes = 512L * 1024 * 1024;

        internal static void EnforcePartCharacterLimit(OfficeOpcPackage package, string part, long limit) {
            if (limit <= 0 || package.GetPartLength(part) <= limit) return;
            // Part lengths are bytes. Read through the character limit when a multibyte part may still fit.
            using Stream source = package.OpenPartContentStream(part, default);
            using XmlReader reader = XmlReader.Create(source, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = limit
            });
            while (reader.Read()) { }
        }

        internal static bool ReadApplicationSignatureFlag(OfficeOpcPackage package, string application, bool validateRoot,
            long maximumXmlBytes, long maximumCharactersInPart) {
            EnsureXmlLength(package, application, maximumXmlBytes);
            EnforcePartCharacterLimit(package, application, maximumCharactersInPart);
            OfficeXmlPullReader reader = package.OpenXml(application, out OfficePooledBytes content, processMarkupCompatibility: false);
            using (content) {
                while (reader.Read()) {
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    if (validateRoot && reader.Depth == 1 && !reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "Properties")) {
                        throw new InvalidDataException("The application properties part has no Properties root element.");
                    }
                    if (reader.Depth == 2 && reader.IsElement(OfficeXmlNamespaces.ExtendedProperties, "DigSig")) {
                        return true;
                    }
                }
            }
            return false;
        }

        /// <summary>Checks the stored XML lengths of the parts reachable from the package relationships.</summary>
        internal static void EnsurePackageXmlWithinLimit(OfficeOpcPackage package, long maximumXmlBytes,
            int maximumPartCount = MaximumPartCount, int maximumPartDepth = MaximumPartDepth,
            int maximumRelationshipCount = MaximumRelationshipCount) {
            var seen = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var pending = new Stack<(string? Part, int Depth)>();
            pending.Push((null, 0));
            int relationships = 0;
            while (pending.Count != 0) {
                (string? part, int depth) = pending.Pop();
                foreach (OfficeOpcRelationship relationship in package.GetRelationships(part)) {
                    if (++relationships > maximumRelationshipCount)
                        throw new FingerprintLimitExceededException("The presentation relationship count exceeds the fingerprint limit.");
                    if (relationship.IsExternal || relationship.TargetPartName is not { } target ||
                        package.GetPartName(target) is not { } name || !seen.Add(name)) continue;
                    if (seen.Count > maximumPartCount)
                        throw new FingerprintLimitExceededException("The presentation part count exceeds the fingerprint limit.");
                    if (depth > maximumPartDepth)
                        throw new FingerprintLimitExceededException("The presentation part graph depth exceeds the fingerprint limit.");
                    string? contentType = package.GetContentType(name);
                    if (contentType != null && (contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)
                        || contentType.IndexOf("/xml", StringComparison.OrdinalIgnoreCase) >= 0)) {
                        EnsureXmlLength(package, name, maximumXmlBytes);
                    }
                    pending.Push((name, depth + 1));
                }
            }
        }

        private static void EnsureXmlLength(OfficeOpcPackage package, string part, long limit) {
            if (package.GetPartLength(part) > limit)
                throw new FingerprintLimitExceededException("A presentation XML part exceeds the fingerprint normalization limit.");
        }

        internal sealed class FingerprintWriter : IDisposable {
            private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            private readonly byte[] _buffer = new byte[81920];
            private readonly char[] _charBuffer = new char[16384];
            private readonly long _maximumBytes;
            private readonly int _maximumRelationships;
            private long _bytes;
            private int _relationships;

            internal FingerprintWriter(long maximumBytes, int maximumRelationships) {
                _maximumBytes = maximumBytes;
                _maximumRelationships = maximumRelationships;
            }

            internal void Append(string value) {
                value ??= string.Empty;
                int byteCount = Encoding.UTF8.GetByteCount(value);
                AppendLength(byteCount);
                Consume(byteCount);
                Encoder encoder = Encoding.UTF8.GetEncoder();
                int characterIndex = 0;
                while (characterIndex < value.Length) {
                    int characterCount = Math.Min(_charBuffer.Length, value.Length - characterIndex);
                    value.CopyTo(characterIndex, _charBuffer, 0, characterCount);
                    characterIndex += characterCount;
                    encoder.Convert(
                        _charBuffer, 0, characterCount,
                        _buffer, 0, _buffer.Length,
                        characterIndex == value.Length,
                        out _, out int bytesUsed, out _);
                    if (bytesUsed > 0) _hash.AppendData(_buffer, 0, bytesUsed);
                }
            }

            internal void Append(Stream stream, long? sourceLength = null) {
                long declaredLength = sourceLength ?? (stream.CanSeek ? stream.Length - stream.Position : -1L);
                AppendLength(declaredLength);
                bool precharged = declaredLength >= 0L;
                if (precharged) Consume(declaredLength);
                long remaining = declaredLength;
                int read;
                while ((read = stream.Read(_buffer, 0, _buffer.Length)) > 0) {
                    if (precharged) {
                        remaining -= read;
                        if (remaining < 0) throw new InvalidDataException("The presentation part exceeds its declared length.");
                    } else {
                        Consume(read);
                    }
                    _hash.AppendData(_buffer, 0, read);
                }
                if (precharged && remaining != 0) throw new InvalidDataException("The presentation part ends before its declared length.");
            }

            internal void CountRelationship() {
                if (++_relationships > _maximumRelationships) {
                    throw new FingerprintLimitExceededException(
                        "The presentation relationship count exceeds the fingerprint limit.");
                }
            }

            internal string Complete() {
                return Convert.ToBase64String(_hash.GetHashAndReset());
            }

            public void Dispose() {
                _hash.Dispose();
            }

            private void AppendLength(long length) {
                byte[] lengthBytes = BitConverter.GetBytes(length);
                _hash.AppendData(lengthBytes);
            }

            private void Consume(long count) {
                if (count < 0L || count > _maximumBytes - _bytes) {
                    throw new FingerprintLimitExceededException(
                        "The presentation content exceeds the fingerprint byte limit.");
                }
                _bytes += count;
            }
        }

        internal sealed class FingerprintLimitExceededException : IOException {
            internal FingerprintLimitExceededException(string message) : base(message) { }
        }
    }
}
