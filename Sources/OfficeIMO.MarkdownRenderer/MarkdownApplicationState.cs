namespace OfficeIMO.MarkdownRenderer;

/// <summary>Tracks application separately from registrations that a callback may partially install.</summary>
internal sealed class MarkdownApplicationState {
    private enum Status { Applying, Failed, Applied }
    private readonly Dictionary<string, Status> _states = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _ids = new();

    internal IReadOnlyList<string> AppliedIds => _ids;

    // Null allows detection of a contract supplied by an external registration.
    internal bool? Applied(string id) => _states.TryGetValue(id, out var status) ? status == Status.Applied : null;

    internal void Apply(string id, Action configure) {
        if (_states.TryGetValue(id, out var status) && status != Status.Failed) return;

        _states[id] = Status.Applying;
        try {
            configure();
            _ids.Add(id);
            _states[id] = Status.Applied;
        } catch {
            _states[id] = Status.Failed;
            throw;
        }
    }
}
