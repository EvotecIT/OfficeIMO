namespace OfficeIMO.OneNote;

internal static partial class OneNoteSemanticMapper {
    // Content objects form a tree, so each one belongs in one place on the page. Following every repeated
    // reference would copy shared branches at each level and grow exponentially with the nesting depth.
    private sealed class PlacedObjects {
        private readonly HashSet<OneNoteExtendedGuid> _ids = new HashSet<OneNoteExtendedGuid>();

        internal bool HasRepeats { get; private set; }

        internal bool TryPlace(OneNoteExtendedGuid id) {
            if (_ids.Add(id)) return true;
            HasRepeats = true;
            return false;
        }
    }

    private sealed class PageMappingState {
        private readonly OneNoteLoadOptions _options;
        private readonly HashSet<(string SpaceKey, bool IsHistoryContainer)> _visited = new();
        private readonly HashSet<string> _active = new HashSet<string>(StringComparer.Ordinal);
        internal bool HasUnavailableContent { get; private set; }

        internal PageMappingState(OneNoteLoadOptions options) {
            _options = options;
        }

        internal bool TryEnter(string key) {
            if (_visited.Contains((key, false))) return false;
            if (_active.Count >= _options.MaxPageRelationshipDepth) {
                throw OneNoteInput.Limit(
                    "ONENOTE_PAGE_GRAPH_DEPTH", nameof(OneNoteLoadOptions.MaxPageRelationshipDepth), _options.MaxPageRelationshipDepth,
                    "The conflict and version-history page relationship depth limit was exceeded.");
            }
            if (!TryVisit(key, isHistoryContainer: false)) return false;
            _active.Add(key);
            return true;
        }

        // A version page and its history container use different root types. Only a
        // repeated visit for the same role can bypass materialization.
        internal bool TryVisitHistoryContainer(string key) => TryVisit(key, isHistoryContainer: true);

        private bool TryVisit(string key, bool isHistoryContainer) {
            var visit = (key, isHistoryContainer);
            if (_visited.Contains(visit)) return false;
            if (_visited.Count >= _options.MaxPageGraphNodes) {
                throw OneNoteInput.Limit(
                    "ONENOTE_PAGE_GRAPH_LIMIT", nameof(OneNoteLoadOptions.MaxPageGraphNodes), _options.MaxPageGraphNodes,
                    "The distinct page object-space traversal limit was exceeded.");
            }
            _visited.Add(visit);
            return true;
        }

        internal void Exit(string key) => _active.Remove(key);

        internal bool HasRepeatedContent { get; private set; }

        internal void MarkRepeatedContent() => HasRepeatedContent = true;

        internal void MarkUnavailable() => HasUnavailableContent = true;
    }
}
