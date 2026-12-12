using System.Collections.ObjectModel;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

/// <summary>Read-only native-container facts. Presence does not imply semantic or execution support.</summary>
public sealed class ProjectNativeInfo {
    /// <summary>Reads the MPP or MPT container and generation metadata without loading task, resource or assignment records.</summary>
    /// <remarks>Seekable input is read selectively and its position restored. Forward-only input is buffered within the configured limit. Both remain open. No schedule validation is performed.</remarks>
    public static ProjectNativeInfo Read(Stream stream, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        options ??= ProjectLoadOptions.UntrustedDefaults;
        options.ValidateLimits();
        cancellationToken.ThrowIfCancellationRequested();
        if (stream.CanSeek) {
            long position = stream.Position;
            try {
                stream.Position = 0;
                return ProjectNativeCodec.InspectContainer(stream, options, cancellationToken);
            } finally { stream.Position = position; }
        }
        byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        using var buffered = new MemoryStream(bytes, writable: false);
        return ProjectNativeCodec.InspectContainer(buffered, options, cancellationToken);
    }

    internal ProjectNativeInfo(string? producer, OfficeCompoundFile compound, bool inventoryOnly = false) {
        ProducerVersion = producer;
        Profile = ProjectNativeProfile.Detect(compound);
        IsTemplate = compound.Streams.TryGetValue("\u0001CompObj", out var identifier)
            && OfficeOleCompoundObjectReader.ClipboardFormat(identifier) == "MSProject.MPT" + Profile.Version;
        var streams = inventoryOnly
            ? compound.Entries.Where(e => e.ObjectType == 2 && !e.IsFallback).Select(e => (e.Path, Length: checked((int)e.Size)))
            : compound.Streams.Select(s => (Path: s.Key, s.Value.Length));
        Streams = new ReadOnlyCollection<ProjectNativeStreamInfo>(streams.OrderBy(e => e.Path, StringComparer.Ordinal)
            .Select(s => new ProjectNativeStreamInfo(s.Path, s.Length, Profile)).ToArray());
        HasMacroStorage = compound.Entries.Any(e => e.Name.IndexOf("VBA", StringComparison.OrdinalIgnoreCase) >= 0 || e.Name.Equals("_VBA_PROJECT", StringComparison.OrdinalIgnoreCase));
        HasSignatureStorage = Streams.Any(s => s.Path.IndexOf("signature", StringComparison.OrdinalIgnoreCase) >= 0);
        HasEmbeddedContent = compound.Entries.Any(e => e.Name.Equals("ObjectPool", StringComparison.OrdinalIgnoreCase) || e.Name.Equals("Attachments", StringComparison.OrdinalIgnoreCase));
    }
    /// <summary>The producer version recorded in the native header, when available.</summary>
    public string? ProducerVersion { get; }
    /// <summary>Detected native generation.</summary>
    public string Generation => Profile.Generation;
    internal ProjectNativeProfile Profile { get; }
    /// <summary>True when the native clipboard-format identifier declares a document template.</summary>
    public bool IsTemplate { get; }
    /// <summary>Original stream paths and lengths, without exposing mutable bytes.</summary>
    public IReadOnlyList<ProjectNativeStreamInfo> Streams { get; }
    /// <summary>Whether conventional VBA storage names were found; macros are never executed.</summary>
    public bool HasMacroStorage { get; }
    /// <summary>Whether conventional signature stream names were found; signatures are not cryptographically verified.</summary>
    public bool HasSignatureStorage { get; }
    /// <summary>Whether conventional embedded-content storage names were found; content is not activated.</summary>
    public bool HasEmbeddedContent { get; }
}

/// <summary>A native source stream's identity and bounded size.</summary>
public sealed class ProjectNativeStreamInfo {
    internal ProjectNativeStreamInfo(string path, int length, ProjectNativeProfile profile) {
        Path = path;
        Length = length;
        var parts = path.Split('/');
        if (parts.Length >= 3 && parts[0] == profile.PresentationRoot) {
            Presentation = parts[1] switch {
                "CV_iew" => ProjectPresentationKind.View,
                "CTable" => ProjectPresentationKind.Table,
                "CFilter" => ProjectPresentationKind.Filter,
                "CGrouping" => ProjectPresentationKind.Group,
                "CDrawing" => ProjectPresentationKind.Drawing,
                "CReport" => ProjectPresentationKind.Report,
                _ => null
            };
        }
    }
    /// <summary>Recognized presentation storage containing this stream, if any. Does not imply editable records.</summary>
    public ProjectPresentationKind? Presentation { get; }
    /// <summary>Compound storage path.</summary>
    public string Path { get; }
    /// <summary>Original byte count.</summary>
    public int Length { get; }
}

internal sealed class ProjectNativeSource {
    internal const string ProducerMarker = "OfficeIMO.Project";
    internal readonly byte[] Bytes;
    internal readonly ProjectNativeInfo Info;
    internal Dictionary<string, object?> Snapshot = new Dictionary<string, object?>();
    internal long ModelRevision;
    internal bool SchedulingProfileInspected;
    internal OfficeDiagnostic? SchedulingProfileIssue;
    internal bool WeeklyAssignmentProfileQualified;
    // Set only on a lossless MPP14/MPT14 save of an in-memory plan. Never infer
    // this from file metadata: a producer marker cannot rule out opaque edits.
    internal bool CanRebuildFromModel;
    internal bool ReproducedFromDisk;
    internal bool CanRecalculate => CanRebuildFromModel || ReproducedFromDisk;
    internal readonly HashSet<uint> LookupFields = new();
    internal bool HasSyntheticSummary;
    internal bool CreatedByOfficeIMO;
    internal Guid? GeneratedIdentitySeed;
    internal IReadOnlyList<OfficeDiagnostic> UnrepresentedValues = Array.Empty<OfficeDiagnostic>();
    internal ProjectNativeSource(byte[] bytes, ProjectNativeInfo info) { Bytes = bytes; Info = info; }
}
