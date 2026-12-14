namespace OfficeIMO.Fuzzing;

/// <summary>
/// Decides whether an exception from a parser is part of its documented contract for malformed input.
/// </summary>
/// <remarks>
/// Load methods reject malformed input with <see cref="OfficeInvalidFileException"/>, and parsers below them with
/// <see cref="InvalidDataException"/> or <see cref="System.Xml.XmlException"/>. <see cref="NotSupportedException"/> covers a
/// feature or variant the reader does not support, and OfficeIMO declares its own limit, password and syntax exceptions. Damaged or changed encrypted content is rejected with
/// <see cref="System.Security.Cryptography.CryptographicException"/>.
/// Anything else - <see cref="NullReferenceException"/>, <see cref="IndexOutOfRangeException"/>,
/// <see cref="ArgumentOutOfRangeException"/>, <see cref="OverflowException"/>, <see cref="OutOfMemoryException"/>,
/// a bare <see cref="InvalidOperationException"/> and so on - is a parser defect.
/// </remarks>
internal static class ContractExceptions {
    public static bool IsExpected(Exception exception) {
        Exception current = Unwrap(exception);
        if (current is InvalidDataException or System.Xml.XmlException or NotSupportedException
            or System.Security.Cryptography.CryptographicException) return true;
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
