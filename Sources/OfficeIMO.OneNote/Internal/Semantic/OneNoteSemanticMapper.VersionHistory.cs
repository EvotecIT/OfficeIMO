namespace OfficeIMO.OneNote;

internal static partial class OneNoteSemanticMapper {
    private const uint JcidVersionHistoryContent = 0x0006003C;
    private const uint JcidVersionProxy = 0x0006003D;
    private const uint VersionHistoryGraphSpaceContextNodes = 0x3400347B;
    private const uint CreationTimestamp = 0x14001D09;

    private static void MapVersionHistory(
        OneNotePage page,
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteExtendedGuid objectSpaceId,
        OneNoteRevisionStoreObject manifest,
        OneNoteRevisionStoreObject? metadata,
        OneNoteLoadOptions options,
        PageMappingState pageMapping) {
        OneNotePropertyValue? historyReference = FindProperty(manifest.PropertySet, VersionHistoryGraphSpaceContextNodes);
        // Removing version history can leave HasVersionPages set in preserved metadata.
        // A missing link alone does not distinguish an omission from that existing output.
        if (historyReference == null) return;
        if (historyReference.ReferencedIds.Count == 0) pageMapping.MarkUnavailable();
        foreach (OneNoteExtendedGuid historyContextId in historyReference.ReferencedIds) {
            string historyKey = OneNoteObjectSpaceMaterializer.GetSpaceKey(objectSpaceId, historyContextId);
            if (!pageMapping.TryVisitHistoryContainer(historyKey)) continue;
            OneNoteMaterializedObjectSpace? historySpace = materializer.TryGetSpace(objectSpaceId, historyContextId);
            OneNoteRevisionStoreObject? historyRoot = historySpace?.GetRoot(1);
            if (historySpace == null || historyRoot?.Jcid.Value != JcidVersionHistoryContent) {
                pageMapping.MarkUnavailable();
                continue;
            }

            IReadOnlyList<OneNoteExtendedGuid> proxyIds = GetReferences(historyRoot, ElementChildNodes);
            // Desktop and OneDrive OneNote also emit an empty container for unversioned pages.
            if (proxyIds.Count == 0 && ReadBoolean(metadata, OneNoteSchema.HasVersionPages) == true) {
                pageMapping.MarkUnavailable();
            }
            foreach (OneNoteExtendedGuid proxyId in proxyIds.Distinct()) {
                OneNoteRevisionStoreObject? proxy = historySpace.GetObject(proxyId);
                if (proxy?.Jcid.Value != JcidVersionProxy) {
                    pageMapping.MarkUnavailable();
                    continue;
                }

                IReadOnlyList<OneNoteExtendedGuid> versionContextIds = GetReferences(proxy, VersionHistoryGraphSpaceContextNodes);
                if (versionContextIds.Count == 0) pageMapping.MarkUnavailable();
                foreach (OneNoteExtendedGuid versionContextId in versionContextIds) {
                    OneNotePage? version = MapPage(materializer, objectSpaceId, versionContextId, true, options, pageMapping);
                    if (version == null) continue;

                    version.PreservationIds.VersionProxyId = proxy.Id;
                    version.CreatedUtc = ReadTime32(proxy, CreationTimestamp) ?? version.CreatedUtc;
                    version.LastModifiedUtc = ReadFileTime(proxy, LastModifiedTimestamp)
                        ?? ReadTime32(proxy, LastModifiedTime)
                        ?? version.LastModifiedUtc;
                    version.MostRecentAuthor = ReadReferencedAuthor(historySpace, proxy, AuthorMostRecent)
                        ?? version.MostRecentAuthor;
                    page.VersionHistoryList.Add(version);
                }
            }
        }
    }
}
