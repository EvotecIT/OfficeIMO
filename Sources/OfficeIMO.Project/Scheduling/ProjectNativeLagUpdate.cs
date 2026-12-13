using System.Collections.ObjectModel;

namespace OfficeIMO.Project;

/// <summary>The finish-to-start bound one link sets in a forward pass.</summary>
internal readonly struct ProjectDependencyLagRestriction {
    internal ProjectDependencyLagRestriction(DateTime earliestSuccessorStart) { EarliestSuccessorStart = earliestSuccessorStart; }
    internal DateTime EarliestSuccessorStart { get; }
}

/// <summary>The stored values one lag edit changes in a native plan. The writer saves them only while the model still holds exactly these values.</summary>
internal sealed class ProjectNativeLagUpdate {
    internal ProjectNativeLagUpdate(ProjectNativeSource source, long revision, ProjectDependency dependency,
        Dictionary<string, object?> expectedValues) {
        Source = source;
        Revision = revision;
        Dependency = dependency;
        ExpectedValues = new ReadOnlyDictionary<string, object?>(expectedValues);
    }

    internal ProjectNativeSource Source { get; }
    internal long Revision { get; }
    internal ProjectDependency Dependency { get; }
    internal IReadOnlyDictionary<string, object?> ExpectedValues { get; }
}
