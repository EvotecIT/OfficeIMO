using OfficeIMO.Provenance;

namespace OfficeIMO.Studio.Features.Sharing;

/// <summary>One kind of data that would leave with a file: how much there is, some of it, and whether a clean copy drops it unless the user says otherwise.</summary>
internal sealed record StudioShareItem(string Id, int Count, bool Selected, bool CanRemove, string[] Examples);

/// <summary>What a clean copy did with one kind of data. <see cref="Kept"/> counts what is still in the copy.</summary>
internal sealed record StudioShareOutcome(string Id, int Removed, int Kept, bool Chosen);

/// <summary>A copy without the chosen data, and what a second inspection of that copy found.</summary>
internal sealed record StudioShareCopy(byte[] Bytes, StudioShareOutcome[] Items) {
    internal bool IsComplete => Items.All(static item => !item.Chosen || item.Kept == 0);
}

/// <summary>A captured file and the hidden data in it, shared by native and desktop hosts. Hosts name the categories and publish the copy.</summary>
internal sealed record StudioShareSnapshot(byte[] Bytes, string FileName, string Format, StudioShareItem[] Items, bool HasWholeFileCredentials) {
    internal const int MaxInputBytes = 256 * 1024 * 1024;
    private const int MaxExamples = 5;

    /// <summary>The file name extensions, without a dot, that can be cleaned.</summary>
    internal static IReadOnlyList<string> Extensions { get; } = new[] {
        "docx", "docm", "dotx", "dotm", "xlsx", "xlsm", "xltx", "xltm", "pptx", "pptm", "potx", "potm", "ppsx", "ppsm",
        "vsdx", "odt", "ods", "odp", "epub", "pdf", "jpg", "jpeg", "png", "webp", "gif", "tif", "tiff", "heic", "heif", "avif"
    }.Where(static extension => OfficeDocument.SupportsHiddenData("file." + extension)).ToArray();

    private sealed record Category(string Id, OfficeHiddenDataKinds Kind, bool Selected, Func<OfficeHiddenDataFinding, bool>? Where = null, bool CanRemove = true) {
        internal bool Covers(OfficeHiddenDataFinding finding) => finding.Kind == Kind && (Where is null || Where(finding));
    }

    // Selected by default is what readers can't see. The rest changes the content or what the file says about itself.
    private static readonly Category[] Categories = [
        new("properties", OfficeHiddenDataKinds.DocumentProperties, true),
        new("custom-properties", OfficeHiddenDataKinds.CustomProperties, true),
        new("comments", OfficeHiddenDataKinds.Comments, true),
        new("people", OfficeHiddenDataKinds.PersonalIdentities, true),
        new("speaker-notes", OfficeHiddenDataKinds.SpeakerNotes, true),
        new("image-metadata", OfficeHiddenDataKinds.ImageMetadata, true),
        new("thumbnail", OfficeHiddenDataKinds.Thumbnail, true),
        new("active-content", OfficeHiddenDataKinds.ActiveContent, true),
        new("external-references", OfficeHiddenDataKinds.ExternalReferences, true),
        new("custom-xml", OfficeHiddenDataKinds.CustomXml, true),
        new("document-variables", OfficeHiddenDataKinds.DocumentVariables, true),
        new("printer-settings", OfficeHiddenDataKinds.PrinterSettings, true),
        new("revision-ids", OfficeHiddenDataKinds.RevisionIdentifiers, true),
        new("tracked-changes", OfficeHiddenDataKinds.TrackedChanges, false),
        new("hidden-content", OfficeHiddenDataKinds.HiddenContent, false),
        new("attachments", OfficeHiddenDataKinds.Attachments, false),
        new("bookmarks", OfficeHiddenDataKinds.Bookmarks, false),
        new("content-credentials", OfficeHiddenDataKinds.Provenance, false, IsCredential),
        new("ai-labels", OfficeHiddenDataKinds.Provenance, false, static finding => !IsCredential(finding) && DeclaresAi(finding)),
        // Removal only takes labels that declare AI, so any other origin label is reported and stays.
        new("source-labels", OfficeHiddenDataKinds.Provenance, false, static finding => !IsCredential(finding) && !DeclaresAi(finding), CanRemove: false)
    ];

    internal static IEnumerable<string> CategoryIds => Categories.Select(static category => category.Id);

    internal static StudioShareSnapshot Inspect(byte[] bytes, string fileName, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(bytes);
        if (bytes.Length is 0 or > MaxInputBytes) throw new ArgumentException("The file is empty or too large to clean.", nameof(bytes));
        if (!OfficeDocument.SupportsHiddenData(fileName)) throw new NotSupportedException("Files of this kind can't be cleaned.");
        OfficeHiddenDataReport report = OfficeDocument.InspectHiddenData(bytes, fileName);
        cancellationToken.ThrowIfCancellationRequested();
        bool isPdf = System.IO.Path.GetExtension(fileName).Equals(".pdf", StringComparison.OrdinalIgnoreCase);
        var items = new List<StudioShareItem>();
        foreach (Category category in Categories) {
            OfficeHiddenDataFinding[] findings = report.Findings.Where(category.Covers).ToArray();
            if (findings.Length == 0) continue;
            // Comments in a PDF include the highlights, drawings and text boxes readers see on its pages.
            bool selected = category.Selected && !(category.Kind == OfficeHiddenDataKinds.Comments && isPdf);
            items.Add(new StudioShareItem(category.Id, findings.Length, selected, category.CanRemove,
                findings.SelectMany(static finding => new[] { PdfCommentAuthor(finding), finding.Value }).OfType<string>().Distinct(StringComparer.Ordinal).Take(MaxExamples).ToArray()));
        }
        return new StudioShareSnapshot(bytes, fileName, report.Format, items.ToArray(), report.Findings.Any(static finding =>
            IsCredential(finding) && finding.Scope == OfficeHiddenDataScope.Package));
    }

    /// <summary>Makes a copy without the named categories and inspects that copy again, so what is reported as removed is really gone.</summary>
    internal StudioShareCopy Clean(IReadOnlyCollection<string> selected, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Category[] chosen = Categories.Where(category => category.CanRemove && selected.Contains(category.Id)).ToArray();
        if (chosen.Length == 0 || chosen.Length != selected.Distinct().Count()) throw new ArgumentException("Choose what to remove.", nameof(selected));
        var options = new OfficeHiddenDataOptions { Kinds = chosen.Aggregate(OfficeHiddenDataKinds.None, static (kinds, category) => kinds | category.Kind) };
        bool credentials = chosen.Any(static category => category.Id == "content-credentials");
        options.Provenance.RemoveC2paManifests = credentials;
        options.Provenance.RemoveExternalC2paReferences = credentials;
        options.Provenance.RemoveAiSourceMetadata = chosen.Any(static category => category.Id == "ai-labels");
        if ((options.Kinds & OfficeHiddenDataKinds.TrackedChanges) != 0) options.TrackedChanges = OfficeTrackedChangesAction.AcceptAll;

        OfficeHiddenDataResult result = OfficeDocument.RemoveHiddenData(Bytes, FileName, options);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] cleaned = result.ToBytes();
        OfficeHiddenDataReport after = OfficeDocument.InspectHiddenData(cleaned, FileName);
        cancellationToken.ThrowIfCancellationRequested();

        var outcomes = new List<StudioShareOutcome>();
        foreach (Category category in Categories) {
            int before = Items.FirstOrDefault(item => item.Id == category.Id)?.Count ?? 0;
            // A name replaced with the anonymous author is still an author name, but no longer anyone's.
            bool anonymized = chosen.Contains(category);
            int kept = after.Findings.Count(finding => category.Covers(finding) &&
                !(anonymized && finding.Kind == OfficeHiddenDataKinds.PersonalIdentities && finding.Value == options.AnonymousAuthor));
            if (before == 0 && kept == 0) continue;
            outcomes.Add(new StudioShareOutcome(category.Id, Math.Max(0, before - kept), kept, chosen.Contains(category)));
        }
        return new StudioShareCopy(cleaned, outcomes.ToArray());
    }

    /// <summary>The author of a comment on a PDF page, which has no finding of its own as in Office files.</summary>
    private static string? PdfCommentAuthor(OfficeHiddenDataFinding finding) {
        const string by = " annotation by ";
        int at = finding.Kind == OfficeHiddenDataKinds.Comments ? finding.Description.IndexOf(by, StringComparison.Ordinal) : -1;
        return at < 0 ? null : finding.Description[(at + by.Length)..];
    }

    private static bool IsCredential(OfficeHiddenDataFinding finding) =>
        finding.Provenance?.Carrier is OfficeProvenanceCarrierKind.C2paManifest or OfficeProvenanceCarrierKind.C2paExternalManifest;

    private static bool DeclaresAi(OfficeHiddenDataFinding finding) => finding.Provenance?.DigitalSourceKind is
        OfficeProvenanceDigitalSourceKind.TrainedAlgorithmicMedia or OfficeProvenanceDigitalSourceKind.CompositeWithTrainedAlgorithmicMedia;
}
