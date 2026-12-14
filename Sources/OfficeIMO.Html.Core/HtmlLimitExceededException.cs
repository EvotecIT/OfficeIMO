namespace OfficeIMO.Html;

/// <summary>
/// Thrown when HTML or CSS text reaches a limit of the parsers in this package. The package has no dependencies, so it
/// does not use the limit exception of the document libraries; OfficeIMO.Html and the packages built on it convert this
/// failure to that type.
/// </summary>
public sealed class HtmlLimitExceededException : IOException {
    /// <summary>Creates the failure. Parser providers throw it when they reach a limit they were given.</summary>
    /// <param name="owner">Component that enforces the limit.</param>
    /// <param name="limitName">Name of the limit, usually the option that sets it.</param>
    /// <param name="limit">Configured value, or null when it is not reported.</param>
    /// <param name="actual">Value reached, or null when it is not reported.</param>
    /// <param name="message">Message, or null for one built from the other values.</param>
    /// <param name="innerException">Cause of the failure.</param>
    public HtmlLimitExceededException(string owner, string limitName, long? limit, long? actual = null, string? message = null,
        Exception? innerException = null)
        : base(message ?? Describe(owner, limitName, limit, actual), innerException) {
        ArgumentException.ThrowIfNullOrWhiteSpace(owner);
        ArgumentException.ThrowIfNullOrWhiteSpace(limitName);
        Owner = owner;
        LimitName = limitName;
        Limit = limit;
        Actual = actual;
    }

    /// <summary>
    /// Component that enforces the limit: <c>html-parser</c>, <c>css-tokens</c>, <c>css-syntax</c>, <c>css-selector</c>,
    /// <c>css-math</c>, or the name a parser provider chose.
    /// </summary>
    public string Owner { get; }

    /// <summary>Name of the limit, usually the option that sets it.</summary>
    public string LimitName { get; }

    /// <summary>Configured value, or null when it is not reported.</summary>
    public long? Limit { get; }

    /// <summary>Value reached, or null when it is not reported.</summary>
    public long? Actual { get; }

    private static string Describe(string owner, string limitName, long? limit, long? actual) =>
        owner + " " + limitName + " limit exceeded" + (limit == null ? "." : actual == null ? " (" + limit + ")." : " (" + actual + " > " + limit + ").");
}

/// <summary>Owners of the limits in this package. The values match those of the shared limit exception.</summary>
internal static class HtmlLimitOwners {
    internal const string CssMath = "css-math";
    internal const string CssSelector = "css-selector";
    internal const string CssSyntax = "css-syntax";
    internal const string CssTokens = "css-tokens";
    internal const string HtmlParser = "html-parser";
}
