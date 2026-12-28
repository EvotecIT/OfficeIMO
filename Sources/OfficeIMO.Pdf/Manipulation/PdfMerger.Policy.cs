namespace OfficeIMO.Pdf;

internal static partial class PdfMerger {
    private static PdfMergeResult ApplyMergePolicy(
        byte[] merged,
        IReadOnlyList<ImportedSource> sources,
        int primarySourceIndex,
        PdfMergeOptions? options,
        PdfLoadOptions outputReadOptions,
        int[]? outputSourceIndexes = null,
        List<PdfTextEncodingDiagnostic>? undrawnText = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] assembled = merged;
        PdfMergePolicy policy = options?.Policy ?? new PdfMergePolicy();
        Guard.NotNull(policy, nameof(policy));
        if (outputSourceIndexes is not null && outputSourceIndexes.Length != sources.Sum(static source => source.PageObjectNumbers.Length)) {
            throw new InvalidOperationException("PDF merge output page ownership does not match the imported page count.");
        }

        var inventories = sources.Select((source, index) => new PdfMergeSourceInventory(
            index,
            source.PageObjectNumbers.Length,
            source.OutlineCount,
            source.NamedDestinationCount,
            source.PageLabelCount,
            source.FormFieldCount,
            source.Document.Attachments.Count,
            source.SourceSecurity,
            source.SourcePermissionPolicy)).ToArray();
        var decisions = new List<PdfMergeDecision>();
        PdfSourceEncryptionContext? primaryEncryption = PdfSourceEncryptionContext.Create(sources[primarySourceIndex].Document, cancellationToken);
        int encryptedSourceCount = inventories.Count(static source => source.HasEncryption);
        int ignoredRestrictionCount = inventories.Count(static source => source.PermissionRestrictionsIgnored);
        if (encryptedSourceCount > 0) {
            string action = "Imported " + encryptedSourceCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " authenticated encrypted source(s). " + (primaryEncryption is null
                    ? "The primary source is unencrypted, so the merged output is unencrypted."
                    : "Retained the primary source's passwords, permissions, and encryption settings on the merged output.");
            if (ignoredRestrictionCount > 0) {
                action += " Permission restrictions were explicitly ignored for " + ignoredRestrictionCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " source(s).";
            }
            decisions.Add(new PdfMergeDecision("Security", PdfMergeStructureMode.Combine, action, encryptedSourceCount));
        }
        if (options?.FlattenVisualAnnotations == true) {
            string action = "Flattened supported visual annotations before import; links, forms, and unsupported shapes remained live.";
            if (undrawnText is { Count: > 0 }) {
                action += " The flattened text leaves out characters no installed font shows: " +
                    string.Join(", ", undrawnText.Select(static diagnostic => diagnostic.CodePoint).Distinct()) + ".";
            }
            decisions.Add(new PdfMergeDecision("SourceAnnotations", PdfMergeStructureMode.Combine, action, droppedCount: undrawnText?.Sum(static diagnostic => diagnostic.OccurrenceCount) ?? 0));
        }
        if (options?.ResizePages != null) decisions.Add(new PdfMergeDecision("PageSizeNormalization", PdfMergeStructureMode.Combine, "Normalized every source page through the requested resize mode before import."));

        // Form imports rely on the source-to-output object map produced by the initial merge.
        // Apply them before any policy editor can rewrite and renumber the object graph.
        PdfLoadOptions currentReadOptions = outputReadOptions;
        merged = ApplyFormPolicy(merged, sources, primarySourceIndex, policy.Forms, policy.FormFieldCollisions, decisions, currentReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyCatalogStatePolicy(merged, sources, primarySourceIndex, policy.CatalogState, decisions, currentReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyMetadataPolicy(merged, sources, primarySourceIndex, policy.Metadata, decisions, currentReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyNamedDestinationPolicy(merged, sources, primarySourceIndex, policy.NamedDestinations, policy.NamedDestinationCollisions, decisions, currentReadOptions, outputSourceIndexes, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyPageLabelPolicy(merged, sources, primarySourceIndex, policy.PageLabels, decisions, currentReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyOutlinePolicy(merged, sources, primarySourceIndex, policy.Outlines, decisions, currentReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyAttachmentPolicy(merged, sources, primarySourceIndex, policy.Attachments, policy.AttachmentCollisions, decisions, currentReadOptions, outputSourceIndexes, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        merged = ApplyViewerPolicy(merged, sources, primarySourceIndex, policy.ViewerPreferences, decisions, currentReadOptions, outputSourceIndexes, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);

        if (primaryEncryption is not null) {
            byte[] plaintext = merged;
            merged = primaryEncryption.Protect(plaintext, out PdfGeneratedOutputGrowth encryptionGrowth,
                cancellationToken: cancellationToken, generatedReadOptions: currentReadOptions);
            currentReadOptions = PdfLoadOptions.ForGeneratedOutput(currentReadOptions, plaintext, merged, encryptionGrowth);
            PdfLoadOptions primaryOptions = sources[primarySourceIndex].Document.ReadOptions;
            currentReadOptions = PdfLoadOptions.WithAesCryptographyProvider(
                PdfLoadOptions.WithPassword(currentReadOptions, primaryOptions.Password), primaryOptions.AesCryptographyProvider);
        }
        currentReadOptions = RefreshOwnedOutputReadOptions(currentReadOptions, merged);
        // When no policy editor or encryption replaced the canonical assembler's clear-text output, it is read back
        // as such, which skips the raw marker scans meant for arbitrary input but keeps the full object parse.
        bool canonicalClearText = ReferenceEquals(merged, assembled) && primaryEncryption is null &&
            encryptedSourceCount == 0 && !inventories.Any(static source => source.HasSignatures);
        int expectedPageCount = sources.Sum(static source => source.PageObjectNumbers.Length);
        if (canonicalClearText) {
            // The writer's own clear-text output is read back once, when the document or the output evidence is
            // first used, instead of being parsed here only to be handed on.
            IReadOnlyList<PdfMergeDecision> appliedDecisions = decisions.AsReadOnly();
            return new PdfMergeResult(
                merged,
                PdfDocumentSource.FromOwnedRewrittenBytes(merged, currentReadOptions),
                expectedPageCount,
                readback => new PdfMergeReport(inventories, appliedDecisions, readback),
                currentReadOptions);
        }

        PdfReadDocument readback = PdfReadDocument.OpenOwned(merged, currentReadOptions, cancellationToken);
        if (readback.Pages.Count != expectedPageCount) {
            throw new InvalidOperationException("PDF merge post-save validation failed: output page count did not match the imported page count.");
        }

        return new PdfMergeResult(
            merged,
            new PdfMergeReport(inventories, decisions.AsReadOnly(), readback.Pages.Count, readback.Security),
            readback,
            currentReadOptions);
    }

    private static PdfLoadOptions RefreshOwnedOutputReadOptions(PdfLoadOptions readOptions, byte[] ownedOutput) =>
        PdfLoadOptions.WithMinimumInputBytes(readOptions, ownedOutput.LongLength);

    private static byte[] ApplyMetadataPolicy(
        byte[] merged,
        IReadOnlyList<ImportedSource> sources,
        int primarySourceIndex,
        PdfMergeStructureMode mode,
        List<PdfMergeDecision> decisions,
        PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        PdfDocumentProperties primary = sources[primarySourceIndex].Metadata;
        switch (mode) {
            case PdfMergeStructureMode.KeepPrimary:
                decisions.Add(new PdfMergeDecision("Metadata", mode, string.IsNullOrEmpty(primary.Title) && sources.Any(static source => !string.IsNullOrEmpty(source.Metadata.Title))
                    ? "Kept primary metadata, with the title of the first document that has one."
                    : "Kept primary metadata."));
                return merged;
            case PdfMergeStructureMode.Drop:
                decisions.Add(new PdfMergeDecision("Metadata", mode, "Removed document information and synchronized XMP metadata."));
                return PdfMetadataEditor.ReplaceMetadata(merged, new PdfDocumentProperties(), readOptions, cancellationToken);
            case PdfMergeStructureMode.RejectIncoming:
                int conflicts = sources.Where((source, index) => index != primarySourceIndex && HasMetadata(source.Metadata)).Count();
                if (conflicts > 0) throw Refusal("MergePolicy.Metadata", new InvalidOperationException("PDF merge policy rejected incoming metadata from " + conflicts + " source(s)."));
                decisions.Add(new PdfMergeDecision("Metadata", mode, "No incoming metadata was present."));
                return merged;
            case PdfMergeStructureMode.Combine:
                PdfDocumentProperties combined = CombineMetadata(primary, sources, primarySourceIndex);
                int supplied = sources.Where((source, index) => index != primarySourceIndex && HasMetadata(source.Metadata)).Count();
                decisions.Add(new PdfMergeDecision("Metadata", mode, "Filled empty primary metadata values from later sources.", supplied));
                return PdfMetadataEditor.ReplaceMetadata(merged, combined, readOptions, cancellationToken);
            default:
                throw new ArgumentOutOfRangeException(nameof(mode));
        }
    }

    private static byte[] ApplyOutlinePolicy(
        byte[] merged,
        IReadOnlyList<ImportedSource> sources,
        int primarySourceIndex,
        PdfMergeStructureMode mode,
        List<PdfMergeDecision> decisions,
        PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        int incomingCount = sources.Where((source, index) => index != primarySourceIndex).Sum(static source => source.OutlineCount);
        switch (mode) {
            case PdfMergeStructureMode.KeepPrimary:
                decisions.Add(new PdfMergeDecision("Outlines", mode, "Kept the primary outline tree.", droppedCount: incomingCount));
                return merged;
            case PdfMergeStructureMode.RejectIncoming:
                if (incomingCount > 0) throw Refusal("MergePolicy.Outlines", new InvalidOperationException("PDF merge policy rejected " + incomingCount + " incoming outline node(s)."));
                decisions.Add(new PdfMergeDecision("Outlines", mode, "No incoming outline nodes were present."));
                return merged;
            case PdfMergeStructureMode.Drop:
                merged = PdfBookmarkEditor.Edit(merged, session => RemoveAllBookmarks(session), readOptions, cancellationToken).ToBytes();
                decisions.Add(new PdfMergeDecision("Outlines", mode, "Removed all outline trees."));
                return merged;
            case PdfMergeStructureMode.Combine:
                var roots = BuildMergedOutlineRoots(sources);
                merged = PdfBookmarkEditor.EditAllowingBrokenSourceDestinations(merged, session => {
                    RemoveAllBookmarks(session);
                    foreach (MergedOutlineNode root in roots) AddBookmark(session, root, null);
                }, readOptions, cancellationToken: cancellationToken).ToBytes();
                decisions.Add(new PdfMergeDecision("Outlines", mode, "Appended source outline roots in source order and retargeted them to merged pages.", incomingCount));
                return merged;
            default:
                throw new ArgumentOutOfRangeException(nameof(mode));
        }
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<MergedOutlineNode> BuildMergedOutlineRoots(IReadOnlyList<ImportedSource> sources) {
        var result = new List<MergedOutlineNode>();
        int pageOffset = 0;
        foreach (ImportedSource source in sources) {
            foreach (PdfBookmarkItem outline in source.Document.Bookmarks) {
                ImportOutline(result, outline, pageOffset);
            }
            pageOffset += source.PageObjectNumbers.Length;
        }
        return result.AsReadOnly();
    }

    private static void ImportOutline(List<MergedOutlineNode> target, PdfBookmarkItem outline, int pageOffset) {
        var children = new List<MergedOutlineNode>();
        foreach (PdfBookmarkItem child in outline.Children) {
            ImportOutline(children, child, pageOffset);
        }
        if (!outline.PageNumber.HasValue) {
            target.AddRange(children);
            return;
        }
        target.Add(new MergedOutlineNode(outline.Title, outline.PageNumber.Value + pageOffset, outline.DestinationTop, outline.IsExpanded, children.AsReadOnly()));
    }

    private static void AddBookmark(PdfBookmarkEditSession session, MergedOutlineNode node, string? parentId) {
        PdfBookmarkNode added = session.Add(node.Title, node.PageNumber, parentId, node.DestinationTop, node.IsExpanded);
        foreach (MergedOutlineNode child in node.Children) AddBookmark(session, child, added.Id);
    }

    private static void RemoveAllBookmarks(PdfBookmarkEditSession session) {
        foreach (PdfBookmarkNode root in session.Roots.ToArray()) session.Remove(root.Id);
    }

    private static PdfDocumentProperties CombineMetadata(PdfDocumentProperties primary, IReadOnlyList<ImportedSource> sources, int primarySourceIndex) {
        string? title = primary.Title; string? author = primary.Author; string? subject = primary.Subject; string? keywords = primary.Keywords;
        for (int i = 0; i < sources.Count; i++) {
            if (i == primarySourceIndex) continue;
            PdfDocumentProperties incoming = sources[i].Metadata;
            if (string.IsNullOrEmpty(title)) title = incoming.Title;
            if (string.IsNullOrEmpty(author)) author = incoming.Author;
            if (string.IsNullOrEmpty(subject)) subject = incoming.Subject;
            if (string.IsNullOrEmpty(keywords)) keywords = incoming.Keywords;
        }
        return new PdfDocumentProperties { Title = title, Author = author, Subject = subject, Keywords = keywords };
    }

    private static bool HasMetadata(PdfDocumentProperties metadata) =>
        !string.IsNullOrEmpty(metadata.Title) || !string.IsNullOrEmpty(metadata.Author) ||
        !string.IsNullOrEmpty(metadata.Subject) || !string.IsNullOrEmpty(metadata.Keywords);

    private static int CountOutlines(IReadOnlyList<PdfBookmarkItem> outlines) {
        int count = 0;
        foreach (PdfBookmarkItem outline in outlines) count += 1 + CountOutlines(outline.Children);
        return count;
    }

    private sealed class MergedOutlineNode {
        internal MergedOutlineNode(string title, int pageNumber, double? destinationTop, bool isExpanded, IReadOnlyList<MergedOutlineNode> children) {
            Title = title; PageNumber = pageNumber; DestinationTop = destinationTop; IsExpanded = isExpanded; Children = children;
        }
        internal string Title { get; }
        internal int PageNumber { get; }
        internal double? DestinationTop { get; }
        internal bool IsExpanded { get; }
        internal IReadOnlyList<MergedOutlineNode> Children { get; }
    }
}
