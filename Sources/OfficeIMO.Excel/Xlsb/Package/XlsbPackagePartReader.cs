using System.Buffers;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel.Xlsb.Package {
    /// <summary>Reads bounded package parts and OPC relationships from an XLSB archive.</summary>
    internal sealed partial class XlsbPackagePartReader {
        private const int PartReadBufferSize = 81920;
        private readonly XlsbImportOptions _options;
        private readonly Dictionary<string, ZipArchiveEntry> _entries;
        private long _decompressedBytesRead;

        internal XlsbPackagePartReader(ZipArchive archive, XlsbImportOptions options) {
            ArgumentNullException.ThrowIfNull(archive);
            _options = options ?? throw new ArgumentNullException(nameof(options));
            ValidateDeclaredSizeBudget(archive);
            _entries = BuildEntryIndex(archive);
        }

        internal bool ContainsPart(string partName) => _entries.ContainsKey(NormalizePartName(partName));

        internal byte[] ReadPart(string partName) =>
            ReadPart(partName, CancellationToken.None);

        internal byte[] ReadPart(string partName, CancellationToken cancellationToken) =>
            ReadPart(partName, _options.MaxPartBytes, cancellationToken);

        internal byte[] ReadPart(
            string partName,
            int maximumBytes,
            CancellationToken cancellationToken) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumBytes);
            cancellationToken.ThrowIfCancellationRequested();
            string normalized = NormalizePartName(partName);
            if (!_entries.TryGetValue(normalized, out ZipArchiveEntry? entry)) {
                throw new InvalidDataException($"The XLSB package part '{normalized}' is missing.");
            }

            int effectiveMaximumBytes = Math.Min(maximumBytes, _options.MaxPartBytes);
            if (entry.Length > effectiveMaximumBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, (maximumBytes < _options.MaxPartBytes ? "MaxMetadataPartBytes" : "MaxPartBytes"), effectiveMaximumBytes, message: $"The XLSB package part '{normalized}' declares {entry.Length} decompressed bytes, exceeding the configured limit of {effectiveMaximumBytes} bytes.");
            }

            int length = checked((int)entry.Length);
            using Stream input = entry.Open();
            cancellationToken.ThrowIfCancellationRequested();
            byte[] output = new byte[length];
            int offset = 0;
            while (offset < output.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = input.Read(
                    output,
                    offset,
                    Math.Min(PartReadBufferSize, output.Length - offset));
                if (read == 0) {
                    throw new EndOfStreamException($"The XLSB package part '{normalized}' ended after {offset} of {output.Length} declared bytes.");
                }
                _decompressedBytesRead = checked(_decompressedBytesRead + read);
                if (_decompressedBytesRead > _options.MaxPackageBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPackageBytes", _options.MaxPackageBytes, message: $"The XLSB package exceeds the configured aggregate decompression budget of {_options.MaxPackageBytes} bytes.");
                }

                offset += read;
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (input.ReadByte() >= 0) {
                throw new InvalidDataException($"The XLSB package part '{normalized}' exceeds its declared decompressed length of {length} bytes.");
            }

            return output;
        }

        internal XlsbPooledPartStream ReadSeekablePart(
            string partName,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            string normalized = NormalizePartName(partName);
            if (!_entries.TryGetValue(normalized, out ZipArchiveEntry? entry)) {
                throw new InvalidDataException($"The XLSB package part '{normalized}' is missing.");
            }

            if (entry.Length > _options.MaxPartBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", _options.MaxPartBytes,
                    message: $"The XLSB package part '{normalized}' declares {entry.Length} decompressed bytes, exceeding the configured limit of {_options.MaxPartBytes} bytes.");
            }

            int length = checked((int)entry.Length);
            byte[] output = ExcelArrayPool.RentBytes(Math.Max(1, length));
            try {
                ReadSeekablePartContents(entry, normalized, output, length, cancellationToken);
                return new XlsbPooledPartStream(output, length);
            } catch {
                ExcelArrayPool.Return(output, clearArray: true);
                throw;
            }
        }

        private void ReadSeekablePartContents(ZipArchiveEntry entry, string normalized, byte[] output,
            int length, CancellationToken cancellationToken, Action<int>? publish = null) {
            using Stream input = entry.Open();
            int offset = 0;
            // Published prefixes stay small so validation finishes soon after the last bytes arrive.
            int readBufferSize = publish == null ? PartReadBufferSize : 64 * 1024;
            while (offset < length) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = input.Read(
                    output,
                    offset,
                    Math.Min(readBufferSize, length - offset));
                if (read == 0) {
                    throw new EndOfStreamException(
                        $"The XLSB package part '{normalized}' ended after {offset} of {length} declared bytes.");
                }

                _decompressedBytesRead = checked(_decompressedBytesRead + read);
                if (_decompressedBytesRead > _options.MaxPackageBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPackageBytes", _options.MaxPackageBytes,
                        message: $"The XLSB package exceeds the configured aggregate decompression budget of {_options.MaxPackageBytes} bytes.");
                }

                offset += read;
                publish?.Invoke(offset);
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (input.ReadByte() >= 0) {
                throw new InvalidDataException(
                    $"The XLSB package part '{normalized}' exceeds its declared decompressed length of {length} bytes.");
            }

        }

        internal Stream OpenPart(string partName) {
            string normalized = NormalizePartName(partName);
            if (!_entries.TryGetValue(normalized, out ZipArchiveEntry? entry)) {
                throw new InvalidDataException($"The XLSB package part '{normalized}' is missing.");
            }

            if (entry.Length > _options.MaxPartBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", _options.MaxPartBytes,
                    message: $"The XLSB package part '{normalized}' declares {entry.Length} decompressed bytes, exceeding the configured limit of {_options.MaxPartBytes} bytes.");
            }

            _decompressedBytesRead = checked(_decompressedBytesRead + entry.Length);
            if (_decompressedBytesRead > _options.MaxPackageBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPackageBytes", _options.MaxPackageBytes,
                    message: $"The XLSB package exceeds the configured aggregate decompression budget of {_options.MaxPackageBytes} bytes.");
            }

            return entry.Open();
        }

        internal IReadOnlyDictionary<string, XlsbPackageRelationship> ReadRelationships(
            string sourcePartName,
            CancellationToken cancellationToken = default) {
            return ReadRelationships(sourcePartName, _options.MaxPartBytes, cancellationToken);
        }

        internal IReadOnlyDictionary<string, XlsbPackageRelationship> ReadRelationships(
            string sourcePartName,
            int maximumBytes,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            string relationshipPart = GetRelationshipPartName(sourcePartName);
            if (!ContainsPart(relationshipPart)) {
                return new Dictionary<string, XlsbPackageRelationship>(StringComparer.Ordinal);
            }

            byte[] xml = ReadPart(relationshipPart, maximumBytes, cancellationToken);
            using var stream = new MemoryStream(xml, writable: false);
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                CloseInput = false,
                MaxCharactersInDocument = Math.Min(maximumBytes, _options.MaxPartBytes)
            });
            XDocument document = XDocument.Load(reader, LoadOptions.None);
            var relationships = new Dictionary<string, XlsbPackageRelationship>(StringComparer.Ordinal);
            foreach (XElement element in document.Descendants().Where(item => item.Name.LocalName == "Relationship")) {
                cancellationToken.ThrowIfCancellationRequested();
                string? id = (string?)element.Attribute("Id");
                string? type = (string?)element.Attribute("Type");
                string? target = (string?)element.Attribute("Target");
                if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(type) || string.IsNullOrWhiteSpace(target)) {
                    throw new InvalidDataException($"The XLSB relationship part '{relationshipPart}' contains a relationship without Id, Type, or Target.");
                }

                if (relationships.ContainsKey(id!)) {
                    throw new InvalidDataException($"The XLSB relationship part '{relationshipPart}' contains duplicate relationship id '{id}'.");
                }

                relationships.Add(id!, new XlsbPackageRelationship(
                    id!,
                    type!,
                    target!,
                    string.Equals((string?)element.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)));
            }

            return relationships;
        }

        internal static XlsbPackageRelationship? GetOptionalSingletonRelationship(
            IReadOnlyDictionary<string, XlsbPackageRelationship> relationships,
            string relationshipTypeSuffix,
            string relationshipName) {
            XlsbPackageRelationship? match = null;
            foreach (XlsbPackageRelationship candidate in relationships.Values) {
                if (!candidate.Type.EndsWith(relationshipTypeSuffix, StringComparison.Ordinal)) {
                    continue;
                }
                if (candidate.IsExternal) {
                    throw new InvalidDataException(
                        $"The XLSB workbook contains an external {relationshipName} relationship.");
                }
                if (match != null) {
                    throw new InvalidDataException(
                        $"The XLSB workbook contains multiple internal {relationshipName} relationships.");
                }

                match = candidate;
            }

            return match;
        }

        internal static string ResolveTarget(string sourcePartName, string target) {
            ArgumentException.ThrowIfNullOrWhiteSpace(target);
            string normalizedTarget = target.Replace('\\', '/');
            string combined;
            if (normalizedTarget.StartsWith("/", StringComparison.Ordinal)) {
                combined = normalizedTarget.TrimStart('/');
            } else {
                // An empty source names the package root, whose relationships live in _rels/.rels.
                string source = sourcePartName.Length == 0 ? string.Empty : NormalizePartName(sourcePartName);
                int separator = source.LastIndexOf('/');
                string directory = separator < 0 ? string.Empty : source.Substring(0, separator + 1);
                combined = directory + normalizedTarget;
            }

            var segments = new List<string>();
            foreach (string segment in combined.Split('/')) {
                if (segment.Length == 0 || segment == ".") continue;
                if (segment == "..") {
                    if (segments.Count == 0) {
                        throw new InvalidDataException($"The package relationship target '{target}' escapes the package root.");
                    }

                    segments.RemoveAt(segments.Count - 1);
                    continue;
                }

                segments.Add(segment);
            }

            if (segments.Count == 0) {
                throw new InvalidDataException($"The package relationship target '{target}' does not identify a part.");
            }

            return string.Join("/", segments);
        }

        private static Dictionary<string, ZipArchiveEntry> BuildEntryIndex(ZipArchive archive) {
            var entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
            foreach (ZipArchiveEntry entry in archive.Entries) {
                if (string.IsNullOrEmpty(entry.Name)) continue;
                string normalized = NormalizePartName(entry.FullName);
                if (entries.ContainsKey(normalized)) {
                    throw new InvalidDataException($"The XLSB package contains duplicate part name '{normalized}'.");
                }

                entries.Add(normalized, entry);
            }

            return entries;
        }

        private void ValidateDeclaredSizeBudget(ZipArchive archive) {
            long total = 0;
            foreach (ZipArchiveEntry entry in archive.Entries) {
                if (entry.Length > _options.MaxPartBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPartBytes", _options.MaxPartBytes, message: $"The XLSB package part '{entry.FullName}' declares {entry.Length} decompressed bytes, exceeding the configured limit of {_options.MaxPartBytes} bytes.");
                }

                try {
                    total = checked(total + entry.Length);
                } catch (OverflowException exception) {
                    throw new InvalidDataException("The XLSB package declares an invalid aggregate decompressed size.", exception);
                }

                if (total > _options.MaxPackageBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPackageBytes", _options.MaxPackageBytes, message: $"The XLSB package declares {total} aggregate decompressed bytes, exceeding the configured limit of {_options.MaxPackageBytes} bytes.");
                }
            }
        }

        private static string GetRelationshipPartName(string sourcePartName) {
            string source = sourcePartName.Length == 0 ? string.Empty : NormalizePartName(sourcePartName);
            int separator = source.LastIndexOf('/');
            string directory = separator < 0 ? string.Empty : source.Substring(0, separator + 1);
            string fileName = separator < 0 ? source : source.Substring(separator + 1);
            return directory + "_rels/" + fileName + ".rels";
        }

        private static string NormalizePartName(string partName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(partName);
            string normalized = partName.Replace('\\', '/').TrimStart('/');
            if (normalized.Split('/').Any(segment => segment == "..")) {
                throw new InvalidDataException($"The package part name '{partName}' is not safe.");
            }

            return normalized;
        }
    }

}
