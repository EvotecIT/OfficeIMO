using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO;

/// <summary>
/// Thrown when an operation stops because it reached a configured resource limit. The input may be valid; the limit
/// protects the caller from using too much memory or time. Every save and conversion throws this type when its output reaches
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/>, and every load throws it when the input is larger than <c>MaxInputBytes</c>.
/// </summary>
/// <remarks>
/// <see cref="Owner"/> and <see cref="LimitName"/> identify the limit. To accept larger input you trust, raise the option
/// that <see cref="LimitName"/> names.
/// </remarks>
public sealed class OfficeLimitExceededException : IOException {
    private readonly string _reason;
    private string? _excerpt;

    /// <summary>Creates a limit failure.</summary>
    /// <param name="owner">The component whose limit was reached, such as <c>pdf</c>, <c>email</c> or <c>html</c>.</param>
    /// <param name="limitName">The limit that was reached, usually the name of the option that sets it.</param>
    /// <param name="limit">The configured value, when known.</param>
    /// <param name="actual">The value that was requested or reached, when known.</param>
    /// <param name="message">The message. <see langword="null"/> uses a message built from the other arguments.</param>
    /// <param name="innerException">The failure this limit translates, if any.</param>
    /// <param name="code">A stable diagnostic code, if the component has one for this limit.</param>
    /// <param name="detail">More about the failure, such as the resource or record that was being read.</param>
    /// <param name="position">Where in the text the limit was reached, if known.</param>
    public OfficeLimitExceededException(string owner, string limitName, long? limit, long? actual = null, string? message = null,
        Exception? innerException = null, string? code = null, string? detail = null, OfficeTextPosition? position = null)
        : base(WithPosition(message ?? Describe(owner, limitName, limit, actual), position), innerException) {
        ArgumentException.ThrowIfNullOrWhiteSpace(owner);
        ArgumentException.ThrowIfNullOrWhiteSpace(limitName);
        Owner = owner;
        LimitName = limitName;
        Limit = limit;
        Actual = actual;
        Code = code;
        Detail = detail;
        Position = position;
        _reason = message ?? Describe(owner, limitName, limit, actual);
    }

    /// <summary>Gets the component whose limit was reached, such as <c>pdf</c>, <c>email</c> or <c>html</c>.</summary>
    public string Owner { get; }

    /// <summary>Gets the limit that was reached, usually the name of the option that sets it.</summary>
    public string LimitName { get; }

    /// <summary>Gets the configured value, or <see langword="null"/> when the component does not report it.</summary>
    public long? Limit { get; }

    /// <summary>
    /// Gets the value that was requested or reached, or <see langword="null"/> when the component does not report it. A
    /// component that stops early reports the first value over the limit, not the full size of the input.
    /// </summary>
    public long? Actual { get; }

    /// <summary>Gets the stable diagnostic code, or <see langword="null"/> when the component has none for this limit.</summary>
    public string? Code { get; }

    /// <summary>Gets more about the failure, such as the resource or record that was being read.</summary>
    public string? Detail { get; }

    /// <summary>Gets where in the text the limit was reached, when the component tracks positions.</summary>
    public OfficeTextPosition? Position { get; }

    /// <summary>Gets the message, followed by the source line it refers to when the component added one.</summary>
    public override string Message => base.Message + _excerpt;

    /// <summary>The same limit reported as <paramref name="owner"/>'s, for shared code that does not know the format it reads.</summary>
    internal OfficeLimitExceededException WithOwner(string owner) =>
        new(owner, LimitName, Limit, Actual, _reason, this, Code, Detail, Position);

    /// <summary>Adds the source line that the message refers to. Returns false so it can run in an exception filter without catching.</summary>
    internal bool AttachExcerpt(string excerpt) {
        _excerpt ??= excerpt;
        return false;
    }

    /// <summary>
    /// Returns the failure as an error <see cref="OfficeDiagnostic"/>, so a caller can report it next to the findings of
    /// other files. The message leaves the position out, because the location has it.
    /// </summary>
    public OfficeDiagnostic ToDiagnostic() =>
        new OfficeDiagnostic(Code == null ? Owner + "-limit-exceeded" : OfficeDiagnosticCodeText.FromDottedCode(Code), OfficeDiagnosticSeverity.Error,
            _reason + _excerpt, Position is { Line: > 0 } position ? position.ToString() : null,
            Owner is OfficeLimitOwners.Toml or OfficeLimitOwners.Yaml ? Owner.ToUpperInvariant() : Owner);

    private static string WithPosition(string message, OfficeTextPosition? position) =>
        position is { Line: > 0 } at
            ? message + " (line " + at.Line.ToString(CultureInfo.InvariantCulture) + ", column " + at.Column.ToString(CultureInfo.InvariantCulture) + ")"
            : message;

    private static string Describe(string owner, string limitName, long? limit, long? actual) {
        string text = owner + " exceeds " + limitName;
        if (limit.HasValue) text += " (" + limit.Value.ToString(CultureInfo.InvariantCulture) + ")";
        if (actual.HasValue) text += ": " + actual.Value.ToString(CultureInfo.InvariantCulture);
        return text + ".";
    }
}
