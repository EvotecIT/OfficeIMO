using OfficeIMO.Word.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>Inspects the attached VBA project without executing macro code.</summary>
        /// <param name="includeSha256">Whether to calculate the project SHA-256 digest.</param>
        /// <returns>Project metadata, or null when the document has no VBA project.</returns>
        public OfficeVbaProjectInfo? InspectVbaProject(bool includeSha256 = false) {
            return InspectVbaProject(includeSha256, OfficeVbaProjectInfo.DefaultMaximumProjectBytes);
        }

        /// <summary>Inspects the attached VBA project while enforcing a decoded byte limit.</summary>
        /// <param name="includeSha256">Whether to calculate the project SHA-256 digest.</param>
        /// <param name="maxBytes">Maximum decoded VBA project bytes accepted.</param>
        /// <returns>Project metadata, or null when the document has no VBA project.</returns>
        public OfficeVbaProjectInfo? InspectVbaProject(bool includeSha256, long maxBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            WordPartView? part = GetVbaPart(out _);
            if (part == null) return null;
            byte[] bytes = ReadVbaPart(part, maxBytes);
            string? digest = includeSha256 ? OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes)).ToLowerInvariant() : null;
            return new OfficeVbaProjectInfo(part.PartName, part.ContentType!, bytes.LongLength, digest,
                OfficeVbaProjectInspector.GetModuleNames(bytes), VbaSignatureRelationships(part).Any());
        }

        /// <summary>Extracts a VBA project while enforcing a maximum byte count.</summary>
        public byte[] ExtractMacros(long maxBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            WordPartView? part = GetVbaPart(out _);
            return part == null ? Array.Empty<byte>() : ReadVbaPart(part, maxBytes);
        }

        /// <summary>Saves a VBA project while enforcing a maximum byte count.</summary>
        public void SaveMacros(string filePath, long maxBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            WordPartView? part = GetVbaPart(out _);
            if (part != null) {
                ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
                OfficeFileCommit.WriteAllBytes(filePath, ReadVbaPart(part, maxBytes));
            }
        }

        /// <summary>Adds or replaces a VBA project from a readable stream.</summary>
        /// <param name="stream">Stream containing <c>vbaProject.bin</c>.</param>
        /// <param name="maxBytes">Optional maximum number of bytes accepted from the stream.</param>
        public WordMacroProject AddMacro(Stream stream, long? maxBytes = null) {
            return AddMacro(OfficeStreamReader.ReadAllBytes(stream, maxBytes));
        }

        /// <summary>Gets embedded package, OLE, and ActiveX payload metadata.</summary>
        /// <param name="includeSha256">Whether to calculate a digest for every payload.</param>
        public IReadOnlyList<OfficeEmbeddedPayloadInfo> GetEmbeddedPayloads(bool includeSha256 = false) {
            if (_ownedModel is { } model) {
                return FindOwnedPayloads(model).Select(payload => DescribeOwnedPayload(model, payload, includeSha256)).ToArray();
            }
            return OfficeOpenXmlPackagePayload.FindEmbeddedPayloads(_wordprocessingDocument)
                .Select(handle => OfficeOpenXmlPackagePayload.CreateInfo(handle, includeSha256))
                .ToArray();
        }

        /// <summary>Extracts an embedded payload by its package-local id.</summary>
        /// <param name="id">Id returned by <see cref="GetEmbeddedPayloads(bool)"/>.</param>
        /// <param name="maxBytes">Optional extraction limit.</param>
        public byte[] ExtractEmbeddedPayload(string id, long? maxBytes = null) {
            if (_ownedModel is { } model) return ReadOwnedPayload(model, FindOwnedPayload(model, id), maxBytes);
            OfficeOpenXmlPayloadHandle handle = OfficeOpenXmlPackagePayload.FindEmbeddedPayload(_wordprocessingDocument, id);
            return OfficeOpenXmlPackagePayload.ReadBytes(handle.Part, maxBytes);
        }

        /// <summary>Saves an embedded payload by its package-local id.</summary>
        public void SaveEmbeddedPayload(string id, string filePath, long? maxBytes = null) {
            if (_ownedModel is { } model) {
                OwnedPayload payload = FindOwnedPayload(model, id);
                ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
                OfficeFileCommit.WriteAllBytes(filePath, ReadOwnedPayload(model, payload, maxBytes));
                return;
            }
            OfficeOpenXmlPayloadHandle handle = OfficeOpenXmlPackagePayload.FindEmbeddedPayload(_wordprocessingDocument, id);
            OfficeOpenXmlPackagePayload.SaveBytes(handle.Part, filePath, maxBytes);
        }

        /// <summary>Replaces an embedded payload while preserving its owner relationship.</summary>
        public void ReplaceEmbeddedPayload(string id, byte[] data) {
            if (_ownedModel is { } model) {
                ReplaceOwnedPayload(model, FindOwnedPayload(model, id), data);
                return;
            }
            OfficeOpenXmlPayloadHandle handle = OfficeOpenXmlPackagePayload.FindEmbeddedPayload(_wordprocessingDocument, id);
            OfficeOpenXmlPackagePayload.ReplaceBytes(handle.Part, data);
        }

        /// <summary>Replaces an embedded payload from a readable stream.</summary>
        public void ReplaceEmbeddedPayload(string id, Stream stream, long? maxBytes = null) {
            ReplaceEmbeddedPayload(id, OfficeStreamReader.ReadAllBytes(stream, maxBytes));
        }

        /// <summary>Removes an embedded payload and known Word OLE/control markup that references it.</summary>
        public bool RemoveEmbeddedPayload(string id) {
            if (_ownedModel is { } model) {
                OwnedPayload? payload = FindOwnedPayloads(model).FirstOrDefault(candidate => string.Equals(candidate.Id, id, StringComparison.Ordinal));
                if (payload == null) return false;
                RemoveOwnedPayload(model, payload);
                return true;
            }
            OfficeOpenXmlPayloadHandle? handle = OfficeOpenXmlPackagePayload.FindEmbeddedPayloads(_wordprocessingDocument)
                .FirstOrDefault(candidate => string.Equals(candidate.Id, id, StringComparison.Ordinal));
            if (handle == null) {
                return false;
            }

            OfficeOpenXmlPackagePayload.RemovePart(handle);
            return true;
        }
    }
}
