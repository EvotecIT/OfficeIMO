using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private object? _macroProjectIdentity;

        internal ExcelPartRef GetAttachedMacroProject(object identity) {
            if (ReferenceEquals(identity, _macroProjectIdentity)) {
                ExcelPartRef part = ExcelPartRef.Workbook(this).FirstPartOfKind(ExcelPartKind.VbaProject);
                if (part.Exists) return part;
            }
            throw new InvalidOperationException("The VBA project has been removed or replaced.");
        }

        /// <summary>Indicates whether the workbook contains a VBA project.</summary>
        public bool HasVbaProject => TryReadDeferredDocumentType(out _, out bool hasMacros)
            ? hasMacros
            : ExcelPartRef.Workbook(this).FirstPartOfKind(ExcelPartKind.VbaProject).Exists;

        /// <summary>Inspects the attached VBA project while enforcing a decoded byte limit.</summary>
        public OfficeVbaProjectInfo? InspectVbaProject(bool includeSha256 = false, long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            if (TryReadOwnedVbaPart((package, path) => {
                byte[] bytes = ReadOwnedVbaBytes(package, path, maxBytes);
                string? sha256 = includeSha256
                    ? OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes, 0, bytes.Length)).ToLowerInvariant()
                    : null;
                string contentType = package.GetContentType(path) ?? VbaProjectContentType;
                return new OfficeVbaProjectInfo(path, contentType, bytes.LongLength, sha256,
                    OfficeVbaProjectInspector.GetModuleNames(bytes), HasOwnedVbaSignature(package, path));
            }, out OfficeVbaProjectInfo? owned)) return owned;
            return Locking.ExecuteRead(EnsureLock(), () => InspectMaterializedVbaProject(includeSha256, maxBytes));
        }

        /// <summary>Adds or replaces a <c>vbaProject.bin</c> payload.</summary>
        public ExcelMacroProject AddVbaProject(byte[] bytes) =>
            AddVbaProject(bytes, OfficeVbaProjectInfo.DefaultMaxProjectBytes);

        /// <summary>Adds or replaces a <c>vbaProject.bin</c> payload.</summary>
        public ExcelMacroProject AddVbaProject(byte[] bytes, long maxBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            if (bytes == null || bytes.Length == 0) throw new ArgumentException("VBA project bytes cannot be empty.", nameof(bytes));
            if (bytes.LongLength > maxBytes) throw new InvalidDataException("VBA project exceeds the configured maximum size.");
            return Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                ExcelPartRef existing = workbook.FirstPartOfKind(ExcelPartKind.VbaProject);
                if (existing.Exists) workbook.DeletePart(existing);
                _macroProjectIdentity = null;

                ExcelPartRef part = workbook.AddNewPart(ExcelPartKind.VbaProject);
                part.Feed(bytes);
                EnsureMacroEnabledDocumentType();
                MarkPackageDirty();
                _macroProjectIdentity = new object();
                return new ExcelMacroProject(this, _macroProjectIdentity);
            });
        }

        /// <summary>Adds or replaces a VBA project from a file.</summary>
        public ExcelMacroProject AddVbaProject(string path) =>
            AddVbaProject(path, OfficeVbaProjectInfo.DefaultMaxProjectBytes);

        /// <summary>Adds or replaces a VBA project from a file.</summary>
        public ExcelMacroProject AddVbaProject(string path, long maxBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            if (!File.Exists(path)) throw new FileNotFoundException($"File '{path}' doesn't exist.", path);
            using var source = File.OpenRead(path);
            return AddVbaProject(source, maxBytes);
        }

        /// <summary>Adds or replaces a VBA project from a readable stream.</summary>
        public ExcelMacroProject AddVbaProject(Stream stream) =>
            AddVbaProject(stream, OfficeVbaProjectInfo.DefaultMaxProjectBytes);

        /// <summary>Adds or replaces a VBA project from a readable stream.</summary>
        public ExcelMacroProject AddVbaProject(Stream stream, long maxBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            return AddVbaProject(OfficeStreamReader.ReadAllBytes(stream, maxBytes), maxBytes);
        }

        /// <summary>Reads the VBA project within the decoded byte limit, or returns null when none is attached.</summary>
        public byte[]? GetVbaProjectBytes(long maxBytes = OfficeVbaProjectInfo.DefaultMaxProjectBytes) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
            if (TryReadOwnedVbaPart((package, path) => ReadOwnedVbaBytes(package, path, maxBytes), out byte[]? owned))
                return owned;
            return Locking.ExecuteRead(EnsureLock(), () => ReadMaterializedMacroBytes(maxBytes));
        }

        /// <summary>Removes the attached VBA project and returns whether one was present.</summary>
        public bool RemoveVbaProject() {
            return Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                ExcelPartRef part = workbook.FirstPartOfKind(ExcelPartKind.VbaProject);
                if (part.IsNone) return false;
                workbook.DeletePart(part);
                _macroProjectIdentity = null;
                MarkPackageDirty();
                return true;
            });
        }

        /// <summary>Replaces an embedded payload while preserving its owner relationship.</summary>
        public void ReplaceEmbeddedPayload(string id, byte[] data) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                ReplaceMaterializedEmbeddedPayload(id, data);
                MarkPackageDirty();
            });
        }

        /// <summary>Replaces an embedded payload from a readable stream.</summary>
        public void ReplaceEmbeddedPayload(string id, Stream stream, long? maxBytes = null) {
            ReplaceEmbeddedPayload(id, OfficeStreamReader.ReadAllBytes(stream, maxBytes));
        }

        /// <summary>Removes an embedded payload and known worksheet OLE/control markup that references it.</summary>
        public bool RemoveEmbeddedPayload(string id) {
            return Locking.ExecuteWrite(EnsureLock(), () => {
                if (!RemoveMaterializedEmbeddedPayload(id)) return false;
                MarkPackageDirty();
                return true;
            });
        }

        private const string VbaProjectContentType = "application/vnd.ms-office.vbaProject";

        private bool TryReadOwnedVbaPart<T>(Func<OfficeOpcEditablePackage, string, T> read, out T value) =>
            TryReadOwnedPackage((package, workbook) => {
                string? path = package.GetRelatedPartName(workbook.WorkbookPartName, VbaProjectRelationshipType);
                return path != null && package.PartExists(path) ? read(package, path) : default!;
            }, out value);

        private static byte[] ReadOwnedVbaBytes(OfficeOpcEditablePackage package, string path, long? maximumBytes) {
            if (maximumBytes is { } limit) {
                if (limit < 1) throw new ArgumentOutOfRangeException("maxBytes");
                if (!package.TryGetBinaryLength(path, out long length))
                    throw new InvalidDataException("The VBA project size is unavailable.");
                OfficeStreamReader.EnsureWithinLimit(length, limit);
            }
            return package.ReadPartBytes(path);
        }

        private static bool HasOwnedVbaSignature(OfficeOpcEditablePackage package, string path) {
            string links = OfficeOpcPartNames.GetRelationshipsPartName(path);
            if (!package.PartExists(links)) return false;
            const string signature = "vbaProjectSignature";
            foreach (OfficeXmlNode relationship in ReadPartRoot(package, links).Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? target = OfficeOpcPartNames.ResolveRelationshipTarget(links, relationship.Attribute("Target"));
                if (target == null || !package.PartExists(target)) continue;
                if (relationship.Attribute("Type")?.IndexOf(signature, StringComparison.OrdinalIgnoreCase) >= 0
                    || package.GetContentType(target)?.IndexOf(signature, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }
    }
}
