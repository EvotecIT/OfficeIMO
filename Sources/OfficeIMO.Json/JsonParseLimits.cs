namespace OfficeIMO.Json;

/// <summary>
/// Limits that <see cref="JsonDataParser"/> checks while it reads a relaxed syntax, so an input over one of them stops there.
/// The caller makes the exception from the name and value of the limit.
/// </summary>
internal sealed class JsonParseLimits {
    private readonly int _maxDepth, _maxNodes, _maxScalarLength;
    private readonly Func<string, int, Exception> _exceeded;
    private int _nodes;

    public JsonParseLimits(int maxDepth, int maxNodes, int maxScalarLength, Func<string, int, Exception> exceeded) {
        _maxDepth = maxDepth;
        _maxNodes = maxNodes;
        _maxScalarLength = maxScalarLength;
        _exceeded = exceeded;
    }

    /// <summary>Counts an object or array, where the outermost one has depth 1.</summary>
    public void Open(int depth) {
        if (depth > _maxDepth) throw _exceeded("MaxDepth", _maxDepth);
        AddNode();
    }

    /// <summary>Counts any other value.</summary>
    public void AddScalar(int length) {
        CheckLength(length);
        AddNode();
    }

    /// <summary>Checks the length of a string, number or property name.</summary>
    public void CheckLength(int length) {
        if (length > _maxScalarLength) throw _exceeded("MaxScalarLength", _maxScalarLength);
    }

    private void AddNode() {
        if (++_nodes > _maxNodes) throw _exceeded("MaxNodes", _maxNodes);
    }
}
