using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Gets whether the presentation contains a VBA project.</summary>
        public bool HasVbaProject {
            get {
                ThrowIfDisposed();
                if (TryReadPackageVbaProject(maximumBytes: null, inspectSignature: false, out var project, out _)) return project.HasValue;
                return ReadPackageVbaSnapshot(maximumBytes: null, inspectSignature: false, out _).HasValue;
            }
        }

        /// <summary>
        ///     Reads the exact embedded VBA compound storage without changing the caller-visible package.
        /// </summary>
        public byte[]? GetVbaProjectBytes(
            long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ThrowIfDisposed();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            return OfficeInvalidFile.ReadLimited(OfficeLimitOwners.PowerPoint, () => {
                if (!TryReadPackageVbaProject(maxBytes, inspectSignature: false, out _, out byte[]? bytes))
                    ReadPackageVbaSnapshot(maxBytes, inspectSignature: false, out bytes);
                return bytes;
            }, nameof(maxBytes));
        }

        /// <summary>
        ///     Adds or replaces the VBA project from a readable stream holding a complete, valid compound storage.
        /// </summary>
        /// <remarks>
        ///     The bytes are stored as they are; modules are not edited. Save to a macro-enabled destination such as
        ///     <c>.pptm</c>, <c>.potm</c>, or <c>.ppsm</c> to retain it. Replacing a project removes related signature or
        ///     cache parts because they no longer describe the new bytes.
        /// </remarks>
        /// <param name="stream">Stream containing <c>vbaProject.bin</c>.</param>
        /// <param name="maxBytes">Maximum number of bytes accepted from the stream.</param>
        public void SetVbaProjectBytes(Stream stream,
            long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ThrowIfDisposed();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            SetVbaProjectBytes(OfficeInvalidFile.ReadLimited(OfficeLimitOwners.PowerPoint, () => OfficeStreamReader.ReadAllBytes(stream, maxBytes), nameof(maxBytes)));
        }

        /// <summary>
        ///     Adds or replaces the VBA project with the bytes of a complete, valid compound storage.
        /// </summary>
        /// <param name="project">Contents of a <c>vbaProject.bin</c> file extracted from a macro-enabled presentation.</param>
        public void SetVbaProjectBytes(byte[] project) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(project);
            if (!LegacyPptVbaProjectCodec.IsValidProject(project,
                    out string? reason)) {
                throw new InvalidDataException(
                    "VBA project is not a valid compound storage: " + reason);
            }

            MutatePackageVbaProject(project);
        }

        /// <summary>Removes the embedded VBA project and its related signature or cache parts.</summary>
        public bool RemoveVbaProject() {
            ThrowIfDisposed();
            return MutatePackageVbaProject(null);
        }
    }
}
