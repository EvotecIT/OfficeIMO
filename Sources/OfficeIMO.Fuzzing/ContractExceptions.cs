namespace OfficeIMO.Fuzzing;

/// <summary>
/// Decides whether an exception from a parser is part of its documented contract for malformed input.
/// </summary>
/// <remarks>
/// Malformed input may be rejected with <see cref="InvalidDataException"/>, with <see cref="System.Xml.XmlException"/>
/// for malformed XML in XML-based formats, with <see cref="NotSupportedException"/> for a feature or variant the
/// reader does not support, or with an exception type that OfficeIMO itself declares (format, corruption, limit and
/// password exceptions). Encrypted legacy files opened without the right password are rejected with
/// <see cref="System.Security.Cryptography.CryptographicException"/>. An <see cref="IOException"/> that only wraps one
/// of these with context is accepted too.
/// Anything else - <see cref="NullReferenceException"/>, <see cref="IndexOutOfRangeException"/>,
/// <see cref="ArgumentOutOfRangeException"/>, <see cref="OverflowException"/>, <see cref="OutOfMemoryException"/>,
/// a bare <see cref="InvalidOperationException"/> and so on - is a parser defect.
/// </remarks>
internal static class ContractExceptions {
    public static bool IsExpected(Exception exception) {
        Exception current = Unwrap(exception);
        if (current is InvalidDataException or System.Xml.XmlException or NotSupportedException
            or System.Security.Cryptography.CryptographicException) return true;
        // Some loaders add context by wrapping the rejection in an IOException (the Excel package loader does).
        if (current.GetType() == typeof(IOException) && current.InnerException is { } inner && IsExpected(inner)) return true;
        Type type = current.GetType();
        return type.Namespace is { } ns && ns.StartsWith("OfficeIMO", StringComparison.Ordinal);
    }

    /// <summary>Returns the exception that describes the failure, skipping reflection and aggregate wrappers.</summary>
    public static Exception Unwrap(Exception exception) {
        Exception current = exception;
        while (true) {
            if (current is System.Reflection.TargetInvocationException { InnerException: { } inner }) {
                current = inner;
            } else if (current is AggregateException { InnerExceptions.Count: 1 } aggregate) {
                current = aggregate.InnerExceptions[0];
            } else {
                return current;
            }
        }
    }

    /// <summary>A stable bucket for de-duplicating findings: exception type plus the first OfficeIMO frame.</summary>
    public static string Bucket(Exception exception) {
        Exception current = Unwrap(exception);
        string frame = "unknown";
        string? trace = current.StackTrace;
        if (trace is not null) {
            foreach (string raw in trace.Split('\n')) {
                string line = raw.Trim();
                if (line.StartsWith("at OfficeIMO.", StringComparison.Ordinal)
                    && !line.StartsWith("at OfficeIMO.Fuzzing.", StringComparison.Ordinal)) {
                    int paren = line.IndexOf('(');
                    frame = (paren > 0 ? line.Substring(3, paren - 3) : line.Substring(3)).Trim();
                    break;
                }
            }
        }
        return current.GetType().Name + "@" + frame;
    }
}
