using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private const string BibliographyNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography";
    private const string HyperlinkRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

    /// <summary>Finds metadata, personal information and hidden data, the way Office's Document Inspector does, without changing the document.</summary>
    public OfficeHiddenDataReport InspectHiddenData() => CollectHiddenData(null);

    /// <summary>Removes the selected categories of metadata and hidden data, then reports what was found and what happened to each item. Save the document to keep the result.</summary>
    /// <param name="options">Categories to remove; defaults to <see cref="OfficeHiddenDataKind.Default"/>, which keeps tracked changes and hidden content.</param>
    public OfficeHiddenDataReport RemoveHiddenData(OfficeHiddenDataOptions? options = null) =>
        CollectHiddenData(options ?? new OfficeHiddenDataOptions());

    private OfficeHiddenDataReport CollectHiddenData(OfficeHiddenDataOptions? removal) => CollectOwnedHiddenData(Model, removal);

    private void CollectWordTrackedChanges(OfficeHiddenDataCollector collector) {
        IReadOnlyList<WordRevisionInfo> revisions = InspectReview().Revisions;
        if (revisions.Count == 0) return;
        OfficeTrackedChangesAction action = collector.Removal == null ? OfficeTrackedChangesAction.Keep : collector.TrackedChanges;
        if (action == OfficeTrackedChangesAction.AcceptAll) AcceptRevisions();
        else if (action == OfficeTrackedChangesAction.RejectAll) RejectRevisions();

        OfficeHiddenDataOutcome outcome = action switch {
            OfficeTrackedChangesAction.AcceptAll => OfficeHiddenDataOutcome.Accepted,
            OfficeTrackedChangesAction.RejectAll => OfficeHiddenDataOutcome.Rejected,
            _ => collector.Removal == null ? OfficeHiddenDataOutcome.Found : OfficeHiddenDataOutcome.Retained
        };
        string? note = outcome == OfficeHiddenDataOutcome.Retained ? OfficeHiddenDataCollector.TrackedChangesKeptText : null;
        foreach (WordRevisionInfo revision in revisions) {
            string text = revision.AffectedText.Length > 0 ? revision.AffectedText : revision.LocationText;
            collector.Record(OfficeHiddenDataKind.TrackedChanges, revision.LocationKind + " " + revision.PartUri,
                revision.RevisionType + " by " + (revision.Author ?? "unknown author"), text, outcome, note);
        }
    }
}
