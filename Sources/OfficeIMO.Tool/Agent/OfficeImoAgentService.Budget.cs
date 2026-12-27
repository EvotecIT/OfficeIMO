namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    private static void TrimInspect(AgentInspectResult result, int maxCharacters) {
        var folders = result.Folders.ToList();
        var metadata = result.Metadata.ToList();
        var diagnostics = result.Diagnostics.ToList();
        result.Folders = folders;
        result.Metadata = metadata;
        result.Diagnostics = diagnostics;
        while (AgentJson.Measure(result) > maxCharacters) {
            result.Truncated = true;
            if (folders.Count > 0) {
                int remove = Math.Max(1, folders.Count / 2);
                folders.RemoveRange(folders.Count - remove, remove);
                continue;
            }
            if (metadata.Count > 0) {
                metadata.RemoveAt(metadata.Count - 1);
                continue;
            }
            if (diagnostics.Count > 0) {
                diagnostics.RemoveAt(diagnostics.Count - 1);
                continue;
            }
            if (!string.IsNullOrEmpty(result.Preview)) {
                result.Preview = Reduce(result.Preview);
                continue;
            }
            if (!string.IsNullOrEmpty(result.Title)) {
                result.Title = Reduce(result.Title);
                continue;
            }
            if (!string.IsNullOrEmpty(result.Author)) {
                result.Author = Reduce(result.Author);
                continue;
            }
            if (!string.IsNullOrEmpty(result.Subject)) {
                result.Subject = Reduce(result.Subject);
                continue;
            }
            if (result.Extraction?.ReduceOcrPages() == true) continue;
            if (!string.IsNullOrEmpty(result.Format)) {
                result.Format = Reduce(result.Format);
                continue;
            }
            if (!string.IsNullOrEmpty(result.Path)) {
                result.Path = Reduce(result.Path) ?? string.Empty;
                continue;
            }
            if (result.Extraction?.RemoveOcrPages() == true) continue;
            break;
        }
        EnsureWithinBudget(result, maxCharacters);
    }

    private static void TrimSearch(
        AgentSearchResult result,
        int maxCharacters,
        int cursor) {
        var hits = result.Results.ToList();
        result.Results = hits;
        var diagnostics = result.Diagnostics?.ToList();
        result.Diagnostics = diagnostics;
        while (AgentJson.Measure(result) > maxCharacters) {
            result.Truncated = true;
            if (diagnostics is { Count: > 0 }) {
                diagnostics.RemoveAt(diagnostics.Count - 1);
                continue;
            }
            AgentSearchHit? verbose = hits.FirstOrDefault(hit =>
                !string.IsNullOrEmpty(hit.Snippet) ||
                !string.IsNullOrEmpty(hit.Title) ||
                !string.IsNullOrEmpty(hit.Sender) ||
                !string.IsNullOrEmpty(hit.FolderId));
            if (verbose != null) {
                verbose.Snippet = null;
                verbose.Title = null;
                verbose.Sender = null;
                verbose.FolderId = null;
                continue;
            }
            if (hits.Count > 1) {
                hits.RemoveAt(hits.Count - 1);
                result.Returned = hits.Count;
                result.NextCursor = cursor + hits.Count <= MaximumSearchCursor ? cursor + hits.Count : null;
                if (!result.NextCursor.HasValue && result.Extraction != null) result.SearchLimitReached = true;
                continue;
            }
            if (!string.IsNullOrEmpty(result.Query)) {
                result.Query = Reduce(result.Query);
                continue;
            }
            if (hits.Count == 1 && hits[0].Location != null) {
                hits[0].Location = null;
                continue;
            }
            if (result.Extraction?.ReduceOcrPages() == true || result.Extraction?.RemoveOcrPages() == true) continue;
            break;
        }
        EnsureWithinBudget(result, maxCharacters);
    }

    private static void TrimFetch(
        AgentFetchResult result,
        int maxCharacters,
        int cursor) {
        var metadata = result.Metadata.ToList();
        var diagnostics = result.Diagnostics.ToList();
        result.Metadata = metadata;
        result.Diagnostics = diagnostics;
        string remainingContent = result.Content;
        // Reserve the cursor before measuring, so adding continuation cannot break the hard JSON bound.
        result.NextCursor = cursor + result.Content.Length < result.ContentLength || result.Content.Length > 0
            ? result.ContentLength : null;
        while (AgentJson.Measure(result) > maxCharacters) {
            result.Truncated = true;
            if (diagnostics.Count > 0) {
                diagnostics.RemoveAt(diagnostics.Count - 1);
                continue;
            }
            if (metadata.Count > 0) {
                metadata.RemoveAt(metadata.Count - 1);
                continue;
            }
            if (!string.IsNullOrEmpty(result.Title)) {
                result.Title = Reduce(result.Title);
                continue;
            }
            if (result.Content.Length > 0) {
                FitFetchContent(result, maxCharacters);
                if (result.Content.Length > 0) break;
            }
            if (result.Extraction?.ReduceOcrPages() == true) {
                result.Content = remainingContent;
                continue;
            }
            if (result.Location != null) {
                // Location is optional when the full citation consumes the minimum response budget.
                result.Location = null;
                result.Content = remainingContent;
                continue;
            }
            if (result.Extraction?.RemoveOcrPages() == true) {
                result.Content = remainingContent;
                continue;
            }
            break;
        }
        int returnedUntil = cursor + result.Content.Length;
        if (returnedUntil < result.ContentLength) {
            if (result.Content.Length == 0) throw new AgentUsageException("The output budget cannot fit content with its stable identifiers and safety evidence. Increase max output characters.");
            result.Truncated = true;
            result.NextCursor = returnedUntil;
        } else result.NextCursor = null;
        EnsureWithinBudget(result, maxCharacters);
    }

    private static void FitFetchContent(AgentFetchResult result, int maxCharacters) {
        string content = result.Content;
        int low = 0;
        int high = content.Length;
        while (low < high) {
            int middle = low + (high - low + 1) / 2;
            result.Content = Prefix(middle);
            if (AgentJson.Measure(result) <= maxCharacters) low = middle;
            else high = middle - 1;
        }
        result.Content = Prefix(low);

        string Prefix(int length) => content.Substring(0, SplitsSurrogatePair(content, length) ? length - 1 : length);
    }

    private static bool SplitsSurrogatePair(string text, int offset) =>
        offset > 0 && offset < text.Length && char.IsHighSurrogate(text[offset - 1]) && char.IsLowSurrogate(text[offset]);

    private static string? Reduce(string value) =>
        value.Length <= 1
            ? null
            : AgentJson.Limit(value, value.Length / 2);

    private static void EnsureWithinBudget<T>(T result, int maxCharacters) {
        int actual = AgentJson.Measure(result);
        if (actual <= maxCharacters) return;
        throw new AgentUsageException(
            "The output budget is too small for stable identifiers in this result. " +
            "Increase max output characters above " + maxCharacters + ".");
    }
}
