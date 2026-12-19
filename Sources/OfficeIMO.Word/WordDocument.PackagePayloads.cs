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
        /// <param name="maxBytes">Maximum decoded VBA project bytes accepted (must be positive).</param>
        /// <returns>Project metadata, or null when the document has no VBA project.</returns>
        public OfficeVbaProjectInfo? InspectVbaProject(bool includeSha256 = false, long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            WordPartView? part = GetVbaPart(out _);
            if (part == null) return null;
            byte[] bytes = OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Word, () => ReadVbaPart(part, maxBytes), nameof(maxBytes));
            string? digest = includeSha256 ? OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes)).ToLowerInvariant() : null;
            return new OfficeVbaProjectInfo(part.PartName, part.ContentType!, bytes.LongLength, digest,
                OfficeVbaProjectInspector.GetModuleNames(bytes), VbaSignatureRelationships(part).Any());
        }

        /// <summary>Reads the VBA project bytes (<c>vbaProject.bin</c>), or returns null when the document has none.</summary>
        /// <param name="maxBytes">Maximum number of bytes read from the project part (must be positive).</param>
        public byte[]? GetVbaProjectBytes(long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            WordPartView? part = GetVbaPart(out _);
            if (part == null) return null;
            return OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Word, () => ReadVbaPart(part, maxBytes), nameof(maxBytes));
        }

        /// <summary>Adds or replaces the VBA project with the bytes of a <c>vbaProject.bin</c> storage.</summary>
        /// <param name="bytes">Contents of a <c>vbaProject.bin</c> file extracted from a macro-enabled document.</param>
        public void SetVbaProjectBytes(byte[] bytes) {
            if (bytes == null || bytes.Length == 0) throw new ArgumentNullException(nameof(bytes));
            InstallVbaBinary(bytes);
        }

        /// <summary>Adds or replaces the VBA project from a readable stream holding a <c>vbaProject.bin</c> storage.</summary>
        /// <param name="stream">Stream containing <c>vbaProject.bin</c>.</param>
        /// <param name="maxBytes">Maximum number of bytes accepted from the stream.</param>
        public void SetVbaProjectBytes(Stream stream, long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            SetVbaProjectBytes(OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Word, () => OfficeStreamReader.ReadAllBytes(stream, maxBytes), nameof(maxBytes)));
        }

        /// <summary>Removes one standard or class module from the VBA project.</summary>
        /// <param name="name">Module name, compared case-insensitively.</param>
        /// <returns>True when the module was removed; false when the document has no VBA project or no module with that name.</returns>
        /// <remarks>Removing the last module removes the project. A project whose module directory cannot be decoded keeps
        /// its other streams unchanged and loses only the named module stream.</remarks>
        /// <exception cref="NotSupportedException">The named module belongs to the host document or a designer.</exception>
        /// <exception cref="InvalidOperationException">The project is signed; changing it requires explicit signature removal.</exception>
        public bool RemoveVbaModule(string name) {
            ArgumentException.ThrowIfNullOrEmpty(name);
            WordPartView? part = GetVbaPart(out _);
            if (part == null) return false;
            byte[] data = ReadVbaPart(part, OfficeVbaProjectInfo.DefaultMaxProjectBytes);
            if (!OfficeCompoundFileReader.TryRead(data, out OfficeCompoundFile? compound, out string? error) || compound == null)
                throw new InvalidDataException(error ?? "The VBA project is not a valid compound file.");
            byte[] changed;
            int remaining;
            if (OfficeVbaProjectInspector.TryReadDirectory(compound, out _)) {
                OfficeVbaProject project = OfficeVbaProject.Load(data);
                if (!project.Modules.Any(module => module.Name.Equals(name, StringComparison.OrdinalIgnoreCase))) return false;
                project.DeleteModule(name);
                changed = project.Write().ToBytes();
                remaining = project.Modules.Count;
            } else {
                // A project whose directory cannot be decoded is edited as opaque streams: only the named module stream goes.
                string? target = compound.Entries.FirstOrDefault(entry => entry.IsStream
                    && entry.Path.Equals("VBA/" + name, StringComparison.OrdinalIgnoreCase))?.Path;
                if (target == null || !OfficeVbaProjectInspector.GetModuleNames(data).Contains(name, StringComparer.OrdinalIgnoreCase)) return false;
                changed = OfficeOutputLimit.ForContent("The VBA project exceeds its byte limit.", () =>
                    OfficeCompoundFileWriter.Rewrite(compound, new Dictionary<string, byte[]>(), new[] { target }, OfficeVbaProjectInfo.DefaultMaxProjectBytes));
                remaining = OfficeVbaProjectInspector.GetModuleNames(changed).Count;
            }
            UpdateVbaBinary(remaining == 0 ? null : changed, new OfficeVbaEditOptions());
            return true;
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
            ReplaceEmbeddedPayload(id, OfficeInvalidFile.ReadLimited(OfficeLimitOwners.Word,
                () => OfficeStreamReader.ReadAllBytes(stream, maxBytes), nameof(maxBytes)));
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
