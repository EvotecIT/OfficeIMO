using OfficeIMO.Word.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>Gets whether the document has a VBA project.</summary>
        public bool HasVbaProject => GetVbaPart(out _) != null;

        /// <summary>Inspects the attached VBA project without executing macro code.</summary>
        /// <param name="includeSha256">Whether to calculate the project SHA-256 digest.</param>
        /// <param name="maxBytes">Maximum decoded VBA project bytes accepted; <c>0</c> uses the default limit.</param>
        /// <returns>Project metadata, or null when the document has no VBA project.</returns>
        public OfficeVbaProjectInfo? InspectVbaProject(bool includeSha256 = false, long maxBytes = default) {
            ArgumentOutOfRangeException.ThrowIfNegative(maxBytes);
            if (maxBytes == 0) maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes;
            WordPartView? part = GetVbaPart(out _);
            if (part == null) return null;
            byte[] bytes = ReadVbaPart(part, maxBytes);
            string? digest = includeSha256 ? OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes)).ToLowerInvariant() : null;
            return new OfficeVbaProjectInfo(part.PartName, part.ContentType!, bytes.LongLength, digest,
                OfficeVbaProjectInspector.GetModuleNames(bytes), VbaSignatureRelationships(part).Any());
        }

        /// <summary>Gets the attached VBA project, or null when the document has none. Reading it never executes macro code.</summary>
        public WordVbaProject? GetVbaProject() {
            return GetVbaPart(out string? id) == null ? null : new WordVbaProject(this, id!);
        }

        /// <summary>Reads the VBA project bytes (<c>vbaProject.bin</c>), or returns null when the document has none.</summary>
        /// <param name="maxBytes">Maximum number of bytes read from the project part; <c>0</c> reads without an explicit limit.</param>
        public byte[]? GetVbaProjectBytes(long maxBytes = default) {
            ArgumentOutOfRangeException.ThrowIfNegative(maxBytes);
            WordPartView? part = GetVbaPart(out _);
            if (part == null) return null;
            return ReadVbaPart(part, maxBytes == 0 ? null : maxBytes);
        }

        /// <summary>Adds or replaces the VBA project from a <c>vbaProject.bin</c> file.</summary>
        /// <param name="path">Path to a <c>vbaProject.bin</c> file extracted from a macro-enabled document.</param>
        public WordVbaProject AddVbaProject(string path) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            if (!File.Exists(path)) throw new FileNotFoundException($"File '{path}' doesn't exist.", path);
            return AddVbaProject(File.ReadAllBytes(path));
        }

        /// <summary>Adds or replaces the VBA project from bytes.</summary>
        /// <param name="bytes">Contents of a <c>vbaProject.bin</c> file.</param>
        public WordVbaProject AddVbaProject(byte[] bytes) {
            if (bytes == null || bytes.Length == 0) throw new ArgumentNullException(nameof(bytes));
            return InstallVbaBinary(bytes);
        }

        /// <summary>Adds or replaces the VBA project from a readable stream.</summary>
        /// <param name="stream">Stream containing <c>vbaProject.bin</c>.</param>
        /// <param name="maxBytes">Optional maximum number of bytes accepted from the stream.</param>
        public WordVbaProject AddVbaProject(Stream stream, long? maxBytes = null) {
            return AddVbaProject(OfficeStreamReader.ReadAllBytes(stream, maxBytes));
        }

        /// <summary>Removes the VBA project from the document.</summary>
        /// <returns>True when a project was removed.</returns>
        public bool RemoveVbaProject() {
            if (GetVbaPart(out _) == null) return false;
            DeleteVbaBinary();
            return true;
        }

        /// <summary>Replaces an embedded payload while preserving its owner relationship.</summary>
        public void ReplaceEmbeddedPayload(string id, byte[] data) {
            WordPackageModel model = Model;
            ReplaceOwnedPayload(model, FindOwnedPayload(model, id), data);
        }

        /// <summary>Replaces an embedded payload from a readable stream.</summary>
        public void ReplaceEmbeddedPayload(string id, Stream stream, long? maxBytes = null) {
            ReplaceEmbeddedPayload(id, OfficeStreamReader.ReadAllBytes(stream, maxBytes));
        }

        /// <summary>Removes an embedded payload and known Word OLE/control markup that references it.</summary>
        public bool RemoveEmbeddedPayload(string id) {
            WordPackageModel model = Model;
            OwnedPayload? payload = FindOwnedPayloads(model).FirstOrDefault(candidate => string.Equals(candidate.Id, id, StringComparison.Ordinal));
            if (payload == null) return false;
            RemoveOwnedPayload(model, payload);
            return true;
        }
    }
}
