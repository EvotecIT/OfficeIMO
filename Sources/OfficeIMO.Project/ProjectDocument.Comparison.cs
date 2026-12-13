namespace OfficeIMO.Project;

public sealed partial class ProjectDocument {
    /// <summary>Compares typed values with another revision of this project in ordinal path order. Names are never used as identities.</summary>
    public IReadOnlyList<ProjectChange> Compare(ProjectDocument other, CancellationToken cancellationToken = default) {
        if (other == null) throw new ArgumentNullException(nameof(other));
        var current = new ProjectComparisonIndex(this, cancellationToken);
        var target = new ProjectComparisonIndex(other, cancellationToken);
        return current.ChangesTo(target, cancellationToken).ToList().AsReadOnly();
    }

    /// <summary>Combines independent edits to related revisions in a detached copy of this document.
    /// The caller owns the returned document. No schedule calculation or file write is performed.</summary>
    /// <exception cref="ProjectMergeConflictException">Changes require manual reconciliation.</exception>
    public ProjectDocument Merge(ProjectDocument ancestor, ProjectDocument incoming, CancellationToken cancellationToken = default) {
        if (ancestor == null) throw new ArgumentNullException(nameof(ancestor));
        if (incoming == null) throw new ArgumentNullException(nameof(incoming));
        var merge = new ProjectThreeWayMerge(ancestor, this, incoming, cancellationToken);
        var result = CreateAnalysisCopy(cancellationToken);
        try {
            merge.Apply(result);
            result.Validate(cancellationToken).ThrowIfErrors();
            return result;
        } catch {
            result.Dispose();
            throw;
        }
    }
}
