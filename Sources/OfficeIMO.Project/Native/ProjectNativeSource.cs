using System.Collections.ObjectModel;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

/// <summary>Read-only native-container facts. Presence does not imply semantic or execution support.</summary>
public sealed class ProjectNativeInfo {
    /// <summary>Reads the MPP or MPT container and generation metadata without loading task, resource or assignment records.</summary>
    /// <remarks>Seekable input is read selectively and its position restored. Forward-only input is buffered within the configured limit. Both remain open. No schedule validation is performed.</remarks>
    public static ProjectNativeInfo Read(Stream stream, ProjectLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.Project, () => {
        ArgumentNullException.ThrowIfNull(stream);
        ProjectDocument.RejectGlobalTemplate(stream);
        options ??= ProjectLoadOptions.UntrustedDefaults;
        options.ValidateLimits();
        cancellationToken.ThrowIfCancellationRequested();
        if (stream.CanSeek) {
            long position = stream.Position;
            if (stream.Length > options.MaxInputBytes)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(ProjectLoadOptions.MaxInputBytes), options.MaxInputBytes,
                    stream.Length, "The compound input exceeds the configured byte limit.");
            try {
                stream.Position = 0;
                return ProjectNativeCodec.InspectContainer(stream, options, cancellationToken);
            } finally { stream.Position = position; }
        }
        byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        using var buffered = new MemoryStream(bytes, writable: false);
        return ProjectNativeCodec.InspectContainer(buffered, options, cancellationToken);
    });

    internal ProjectNativeInfo(string? producer, OfficeCompoundFile compound, OfficeCompoundFileReader.ReadSession? session = null, CancellationToken token = default) {
        ProducerVersion = producer;
        Profile = ProjectNativeProfile.Detect(compound);
        IsTemplate = compound.Streams.TryGetValue("\u0001CompObj", out var identifier)
            && OfficeOleCompoundObjectReader.ClipboardFormat(identifier) == "MSProject.MPT" + Profile.Version;
        var streams = session != null
            ? compound.Entries.Where(e => e.IsStream && !e.IsFallback).Select(e => (e.Path, Length: checked((int)e.Size)))
            : compound.Streams.Select(s => (Path: s.Key, s.Value.Length));
        Streams = new ReadOnlyCollection<ProjectNativeStreamInfo>(streams.OrderBy(e => e.Path, StringComparer.Ordinal)
            .Select(s => new ProjectNativeStreamInfo(s.Path, s.Length, Profile)).ToArray());
        ProjectNativeContent content = ProjectNativeContent.None;
        var classes = new Dictionary<string, Guid>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in compound.Entries) {
            content |= ProjectNativeStreamInfo.Identify(entry.Name);
            if (entry.IsFallback || entry.ObjectType != 1 || entry.ClassId == Guid.Empty) continue;
            if (classes.ContainsKey(entry.Path)) throw new InvalidDataException("Ambiguous Project compound storage class.");
            classes.Add(entry.Path, entry.ClassId);
        }
        StorageClassIds = new ReadOnlyDictionary<string, Guid>(classes);
        HasMacroStorage = (content & ProjectNativeContent.Macro) != 0;
        MacroProjects = ProjectNativeMacroInfo.Read(compound, session, token);
        PresentationRecords = ProjectNativePresentationInfo.Read(this, compound, session, token);
        HasSignatureStorage = (content & ProjectNativeContent.Signature) != 0;
        HasEmbeddedContent = (content & ProjectNativeContent.Embedded) != 0;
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
    /// <summary>Nonempty CLSIDs by nested storage path, as declared by the file. No class is resolved or activated.</summary>
    public IReadOnlyDictionary<string, Guid> StorageClassIds { get; }
    /// <summary>Inert metadata for each VBA directory, including unreadable directories and embedded projects.</summary>
    public IReadOnlyList<ProjectNativeMacroInfo> MacroProjects { get; }
    /// <summary>Names and local identifiers from recognized MPP14 presentation layouts. Unsupported families remain in Streams.</summary>
    public IReadOnlyList<ProjectNativePresentationInfo> PresentationRecords { get; }
    /// <summary>Whether conventional VBA storage names were found; macros are never executed.</summary>
    public bool HasMacroStorage { get; }
    /// <summary>Whether conventional signature stream names were found; signatures are not cryptographically verified.</summary>
    public bool HasSignatureStorage { get; }
    /// <summary>Whether conventional embedded-content storage names were found; content is not activated.</summary>
    public bool HasEmbeddedContent { get; }
}

/// <summary>Conventional compound names detected on a stream or its ancestors. No payload is executed or authenticated.</summary>
[Flags]
public enum ProjectNativeContent {
    /// <summary>No recognized marker. This does not certify the content as safe.</summary>
    None = 0,
    /// <summary>A VBA storage name.</summary>
    Macro = 1,
    /// <summary>A signature storage name.</summary>
    Signature = 2,
    /// <summary>An object pool or attachment storage name.</summary>
    Embedded = 4
}

/// <summary>A native source stream's identity and bounded size.</summary>
public sealed class ProjectNativeStreamInfo {
    internal ProjectNativeStreamInfo(string path, int length, ProjectNativeProfile profile) {
        Path = path;
        Length = length;
        var parts = path.Split('/');
        foreach (var part in parts) Content |= Identify(part);
        if (parts.Length >= 3 && parts[0] == profile.PresentationRoot) {
            Presentation = parts[1].ToUpperInvariant() switch {
                "CV_IEW" => ProjectPresentationKind.View,
                "CTABLE" => ProjectPresentationKind.Table,
                "CFILTER" => ProjectPresentationKind.Filter,
                "CGROUPING" => ProjectPresentationKind.Group,
                "CDRAWING" => ProjectPresentationKind.Drawing,
                "CREPORT" => ProjectPresentationKind.Report,
                _ => null
            };
        }
    }
    internal static ProjectNativeContent Identify(string name) {
        var result = ProjectNativeContent.None;
        if (name.IndexOf("VBA", StringComparison.OrdinalIgnoreCase) >= 0) result |= ProjectNativeContent.Macro;
        if (name.IndexOf("signature", StringComparison.OrdinalIgnoreCase) >= 0) result |= ProjectNativeContent.Signature;
        if (name.Equals("ObjectPool", StringComparison.OrdinalIgnoreCase) || name.Equals("Attachments", StringComparison.OrdinalIgnoreCase))
            result |= ProjectNativeContent.Embedded;
        return result;
    }
    /// <summary>Inert content markers inherited from the compound path.</summary>
    public ProjectNativeContent Content { get; }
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
    internal int? ExternalPredecessorUid;
    internal bool HasOpaqueSubprojects;
    internal bool ReproducedFromDisk;
    internal bool CanRecalculate => CanRebuildFromModel || ReproducedFromDisk;
    internal readonly HashSet<uint> LookupFields = new();
    internal bool HasSyntheticSummary;
    internal bool CreatedByOfficeIMO;
    internal Guid? GeneratedIdentitySeed;
    internal bool ProjectGuidOmitted;
    internal IReadOnlyList<OfficeDiagnostic> UnrepresentedValues = Array.Empty<OfficeDiagnostic>();
    internal ProjectNativeSource(byte[] bytes, ProjectNativeInfo info) { Bytes = bytes; Info = info; }
}
