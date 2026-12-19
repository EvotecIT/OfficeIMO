using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Reads the VBA project as a detached, editable model; returns null when the presentation has none. Reading never executes macro code.</summary>
    public OfficeVbaProject? GetVbaProject(OfficeVbaReadOptions? options = null) {
        ThrowIfDisposed();
        options ??= new OfficeVbaReadOptions();
        OfficeVbaProject.ValidateLimits(options.MaxProjectBytes, options.MaxExpandedBytes);
        byte[]? bytes = OfficeInvalidFile.ReadLimited("vba", () => {
            if (!TryReadPackageVbaProject(options.MaxProjectBytes, inspectSignature: false, out _, out byte[]? read, validateForSource: true)) {
                ReadPackageVbaSnapshot(options.MaxProjectBytes, inspectSignature: false, out read);
            }
            return read;
        }, nameof(options.MaxProjectBytes));
        return bytes == null ? null : OfficeVbaProject.Load(bytes, options);
    }

    /// <summary>Adds or replaces the VBA project with an edited <see cref="OfficeVbaProject"/>, preserving non-signature child parts.
    /// A signed project is changed only when <see cref="OfficeVbaEditOptions.RemoveSignatures"/> is set.</summary>
    [PowerForge.Fluent.FluentMutator]
    public void SetVbaProject(OfficeVbaProject project, OfficeVbaEditOptions? options = null) {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(project);
        options ??= new OfficeVbaEditOptions();
        if (project.Modules.Any(module => module.Kind == OfficeVbaModuleKind.Document)) {
            throw new ArgumentException("PowerPoint source projects cannot contain document modules bound to another Office host.", nameof(project));
        }
        byte[] bytes = project.Write(options).ToBytes();
        MutatePackageVbaProject(bytes, options);
    }

    private static bool PackageVbaBytesMatch(OfficeOpcEditablePackage package, string part, byte[] bytes) {
        if (package.TryGetBinaryLength(part, out long length) && length != bytes.LongLength) return false;
        using Stream input = package.OpenPartContentStream(part, default);
        try {
            return OfficeStreamReader.ReadAllBytes(input, Math.Max(1L, bytes.LongLength)).SequenceEqual(bytes);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            return false;
        }
    }

    private static void ValidatePackageVbaRecovery(OfficeOpcEditablePackage package, IReadOnlyCollection<string> parts, long remaining) {
        if (parts.Count > 1024) throw new InvalidDataException("The VBA recovery subgraph exceeds the part limit.");
        foreach (string part in parts) {
            using Stream input = package.OpenPartContentStream(part, default);
            remaining -= OfficeStreamReader.ReadAllBytes(input, Math.Max(1L, remaining)).LongLength;
            if (remaining < 0) throw new OfficeLimitExceededException("vba", "MaxRecoveryBytes", null, message: "The VBA recovery subgraph exceeds the configured recovery byte limit.");
        }
    }
}
