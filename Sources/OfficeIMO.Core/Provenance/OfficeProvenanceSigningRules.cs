using System.Runtime.InteropServices;

namespace OfficeIMO.Provenance;

/// <summary>What every signer checks before it signs, and the names it writes for actions.</summary>
internal static class OfficeProvenanceSigningRules {
    /// <summary>The full paths of a request that can be signed.</summary>
    internal static (string Input, string Output, string? Parent) ReadPaths(OfficeProvenanceSigningRequest request) {
        string inputPath = Path.GetFullPath(request.InputPath);
        string outputPath = Path.GetFullPath(request.OutputPath);
        string? parentPath = string.IsNullOrWhiteSpace(request.ParentPath) ? null : Path.GetFullPath(request.ParentPath!);
        if (!File.Exists(inputPath)) throw new FileNotFoundException("The asset to sign was not found.", inputPath);
        if (parentPath != null && !File.Exists(parentPath)) throw new FileNotFoundException("The parent asset was not found.", parentPath);
        if (PathsEqual(inputPath, outputPath)) {
            throw new ArgumentException("Signing requires a separate output path so the input cannot be partially replaced.", nameof(request));
        }
        if (parentPath != null && PathsEqual(parentPath, outputPath)) {
            throw new ArgumentException("The signed output cannot replace its parent asset.", nameof(request));
        }
        if (!string.Equals(Path.GetExtension(inputPath), Path.GetExtension(outputPath), StringComparison.OrdinalIgnoreCase)) {
            throw new ArgumentException("The input and output extensions must match. Format conversion is not part of signing.", nameof(request));
        }
        return (inputPath, outputPath, parentPath);
    }

    /// <summary>Checks that the actions fit a new or a derived asset. Returns the source type of a new one.</summary>
    internal static string? ValidateIntent(OfficeProvenanceClaim claim, bool hasParent) {
        OfficeProvenanceAction first = claim.Actions[0];
        string? sourceType = null;
        if (hasParent) {
            if (first.Kind != OfficeProvenanceActionKind.Opened) {
                throw new ArgumentException("A derived-asset claim must begin with Opened when a parent is supplied.", nameof(claim));
            }
        } else if (first.Kind != OfficeProvenanceActionKind.Created ||
            !OfficeProvenanceDigitalSourceTypes.TryGetUri(first.DigitalSourceKind, out sourceType)) {
            throw new ArgumentException("A new-asset claim must begin with Created and declare a concrete digital source type.", nameof(claim));
        }
        for (int index = 1; index < claim.Actions.Count; index++) {
            if (claim.Actions[index].Kind is OfficeProvenanceActionKind.Created or OfficeProvenanceActionKind.Opened) {
                throw new ArgumentException("Created and Opened are reserved for the first claim action.", nameof(claim));
            }
        }
        return sourceType;
    }

    internal static string GetActionName(OfficeProvenanceActionKind kind) => kind switch {
        OfficeProvenanceActionKind.Created => "c2pa.created",
        OfficeProvenanceActionKind.Opened => "c2pa.opened",
        OfficeProvenanceActionKind.Edited => "c2pa.edited",
        OfficeProvenanceActionKind.EditedMetadata => "c2pa.edited.metadata",
        OfficeProvenanceActionKind.Converted => "c2pa.converted",
        OfficeProvenanceActionKind.Repackaged => "c2pa.repackaged",
        OfficeProvenanceActionKind.Transcoded => "c2pa.transcoded",
        OfficeProvenanceActionKind.AddedText => "c2pa.addedText",
        OfficeProvenanceActionKind.Cropped => "c2pa.cropped",
        OfficeProvenanceActionKind.Resized => "c2pa.resized",
        OfficeProvenanceActionKind.Published => "c2pa.published",
        _ => "c2pa.unknown"
    };

    internal static void Validate(OfficeProvenanceSigningOptions options) {
        if (options.Timeout <= TimeSpan.Zero || options.Timeout > TimeSpan.FromMinutes(10)) {
            throw new ArgumentOutOfRangeException(nameof(options), "Timeout must be between zero and ten minutes.");
        }
        if (options.MaxReportBytes <= 0 || options.MaxReportBytes > int.MaxValue) {
            throw new ArgumentOutOfRangeException(nameof(options), "MaxReportBytes must be between one and Int32.MaxValue.");
        }
        options.ValidateFileConflict();
    }

    private static bool PathsEqual(string first, string second) => string.Equals(first, second,
        RuntimeInformation.IsOSPlatform(OSPlatform.Windows) ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
}
