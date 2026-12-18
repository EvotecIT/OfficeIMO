using OfficeIMO.Provenance;

namespace OfficeIMO;

/// <summary>Selects which hidden-data categories <c>RemoveHiddenData</c> removes from a document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeHiddenDataOptions {
    private OfficeHiddenDataKinds _kinds = OfficeHiddenDataKinds.Default;
    private string _anonymousAuthor = "Author";

    /// <summary>Categories to remove. Defaults to <see cref="OfficeHiddenDataKinds.Default"/>; tracked changes, hidden content, provenance, attachments and bookmarks are opt-in.</summary>
    public OfficeHiddenDataKinds Kinds {
        get => _kinds;
        set {
            if ((value & ~OfficeHiddenDataKinds.All) != 0) throw new ArgumentOutOfRangeException(nameof(Kinds), value, "Unknown hidden-data category.");
            _kinds = value;
        }
    }

    /// <summary>Whether tracked changes are kept, accepted or rejected. Defaults to <see cref="OfficeTrackedChangesAction.Keep"/>.</summary>
    public OfficeTrackedChangesAction TrackedChanges { get; set; } = OfficeTrackedChangesAction.Keep;

    /// <summary>Name that replaces authors on retained comments and revisions when <see cref="OfficeHiddenDataKinds.PersonalIdentities"/> is selected. Defaults to <c>Author</c>.</summary>
    public string AnonymousAuthor {
        get => _anonymousAuthor;
        set {
            if (string.IsNullOrWhiteSpace(value)) throw new ArgumentException("The anonymous author name must not be empty; Office requires an author name on comments and revisions.", nameof(value));
            _anonymousAuthor = value.Trim();
        }
    }

    /// <summary>
    /// Which provenance carriers <see cref="OfficeHiddenDataKinds.Provenance"/> removes and the limits for reading them, with the same switches as
    /// <c>RemoveProvenance</c>: for example keep Content Credentials but drop AI-generated declarations by setting
    /// <see cref="OfficeProvenanceRemovalOptions.RemoveC2paManifests"/> to false. Its <see cref="OfficeProvenanceRemovalOptions.SignatureMutationPolicy"/>
    /// is not used here; the save decides how signatures are handled.
    /// </summary>
    public OfficeProvenanceRemovalOptions Provenance { get; } = new();

    /// <summary>
    /// When true, attachments that the removal takes out are returned in <see cref="OfficeHiddenDataResult.Quarantined"/> so the caller can
    /// inspect or store them; they are never written anywhere automatically. That covers attachments removed through
    /// <see cref="OfficeHiddenDataKinds.Attachments"/> and, in PDF, attached Content Credentials, which every removal takes out because the rewrite
    /// would leave them stale. Defaults to false. Formats that keep no attachments return an empty list.
    /// </summary>
    public bool QuarantineAttachments { get; set; }

    internal bool Removes(OfficeHiddenDataKinds kind) => kind != OfficeHiddenDataKinds.TrackedChanges && (Kinds & kind) == kind;

    internal string AnonymousInitials => AnonymousAuthor.Substring(0, 1).ToUpperInvariant();
}
