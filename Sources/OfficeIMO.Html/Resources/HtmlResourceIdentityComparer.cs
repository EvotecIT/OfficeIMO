namespace OfficeIMO.Html;

/// <summary>
/// Compares resource identities using URI component semantics: scheme and host are
/// case-insensitive, while path, query, user information, and relative references
/// remain case-sensitive. Content identifiers are case-insensitive.
/// </summary>
internal sealed class HtmlResourceIdentityComparer : IEqualityComparer<string> {
    internal static readonly HtmlResourceIdentityComparer Instance = new HtmlResourceIdentityComparer();

    private HtmlResourceIdentityComparer() { }

    // Inline data URIs can be megabytes long, and every resource-table lookup would parse and
    // escape them again. Strings are immutable, so a long instance keeps its computed hash.
    private const int CachedHashMinimumLength = 4096;
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<string, CachedHash> LongValueHashes = new();

    public bool Equals(string? left, string? right) {
        if (ReferenceEquals(left, right)) return true;
        if (left == null || right == null) return false;
        // Parsing is deterministic, so identical text is always the same identity.
        if (string.Equals(left, right, StringComparison.Ordinal)) return true;
        if (Uri.TryCreate(left, UriKind.Absolute, out Uri? leftUri)
            && Uri.TryCreate(right, UriKind.Absolute, out Uri? rightUri)) {
            return Equals(leftUri, rightUri);
        }
        return false;
    }

    public int GetHashCode(string value) {
        if (value.Length < CachedHashMinimumLength) return ComputeHashCode(value);
        return LongValueHashes.GetValue(value, static key => new CachedHash(ComputeHashCode(key))).Value;
    }

    private sealed class CachedHash {
        internal CachedHash(int value) => Value = value;
        internal int Value { get; }
    }

    private const string DataPrefix = "data:";
    private static readonly int DataAuthorityHash = AuthorityHash(new Uri("data:,", UriKind.Absolute));

    // A data URI made only of characters that URI parsing leaves alone is already in its escaped form,
    // so its hash needs no parse. It equals the hash of any other spelling of the same identity.
    private static bool IsCanonicalDataUri(string value) {
        if (!value.StartsWith(DataPrefix, StringComparison.Ordinal)) return false;
        int comma = value.IndexOf(',');
        // A leading slash can introduce an authority or a rooted path instead of a media type.
        if (comma < 0 || value[DataPrefix.Length] == '/' || HtmlInlinePayload.Base64End(value, comma + 1) != value.Length) return false;
        for (int index = DataPrefix.Length; index < comma; index++) {
            char current = value[index];
            if (!(current is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '/' or '+' or '-' or ';' or '=')) return false;
        }
        return true;
    }

    private static string Host(Uri uri) {
        try {
            return uri.IdnHost;
        } catch (UriFormatException) {
            // The host has no ASCII form, so it is compared as written.
            return uri.Host;
        }
    }

    private static int AuthorityHash(Uri uri) {
        unchecked {
            int hash = StringComparer.OrdinalIgnoreCase.GetHashCode(uri.Scheme);
            hash = (hash * 397) ^ StringComparer.OrdinalIgnoreCase.GetHashCode(Host(uri));
            hash = (hash * 397) ^ uri.Port;
            return (hash * 397) ^ StringComparer.Ordinal.GetHashCode(uri.UserInfo);
        }
    }

    private static int ComputeHashCode(string value) {
        if (IsCanonicalDataUri(value)) return unchecked((DataAuthorityHash * 397) ^ PathHash(value, DataPrefix.Length));
        if (!Uri.TryCreate(value, UriKind.Absolute, out Uri? uri)) {
            return StringComparer.Ordinal.GetHashCode(value);
        }
        if (uri.Scheme.Equals("cid", StringComparison.OrdinalIgnoreCase)) {
            return StringComparer.OrdinalIgnoreCase.GetHashCode(uri.AbsoluteUri);
        }
        unchecked {
            return (AuthorityHash(uri) * 397) ^ PathHash(uri.GetComponents(UriComponents.PathAndQuery, UriFormat.UriEscaped), 0);
        }
    }

    private static int PathHash(string text, int start) {
#if NET8_0_OR_GREATER
        return string.GetHashCode(text.AsSpan(start));
#else
        return StringComparer.Ordinal.GetHashCode(start == 0 ? text : text.Substring(start));
#endif
    }

    internal static bool Equals(Uri left, Uri right) {
        if (!left.Scheme.Equals(right.Scheme, StringComparison.OrdinalIgnoreCase)) return false;
        if (left.Scheme.Equals("cid", StringComparison.OrdinalIgnoreCase)) {
            return left.AbsoluteUri.Equals(right.AbsoluteUri, StringComparison.OrdinalIgnoreCase);
        }
        return Host(left).Equals(Host(right), StringComparison.OrdinalIgnoreCase)
            && left.Port == right.Port
            && left.UserInfo.Equals(right.UserInfo, StringComparison.Ordinal)
            && left.GetComponents(UriComponents.PathAndQuery, UriFormat.UriEscaped).Equals(
                right.GetComponents(UriComponents.PathAndQuery, UriFormat.UriEscaped),
                StringComparison.Ordinal);
    }
}

internal sealed class HtmlResourceSeenKeyComparer : IEqualityComparer<string> {
    internal static readonly HtmlResourceSeenKeyComparer Instance = new HtmlResourceSeenKeyComparer();

    private HtmlResourceSeenKeyComparer() { }

    public bool Equals(string? left, string? right) {
        if (ReferenceEquals(left, right)) return true;
        if (left == null || right == null) return false;
        int leftSeparator = left.IndexOf('\n');
        int rightSeparator = right.IndexOf('\n');
        if (leftSeparator < 0 || rightSeparator < 0) return string.Equals(left, right, StringComparison.Ordinal);
        return leftSeparator == rightSeparator
            && string.CompareOrdinal(left, 0, right, 0, leftSeparator) == 0
            && HtmlResourceIdentityComparer.Instance.Equals(left.Substring(leftSeparator + 1), right.Substring(rightSeparator + 1));
    }

    public int GetHashCode(string value) {
        int separator = value.IndexOf('\n');
        if (separator < 0) return StringComparer.Ordinal.GetHashCode(value);
        unchecked {
            int hash = StringComparer.Ordinal.GetHashCode(value.Substring(0, separator));
            return (hash * 397) ^ HtmlResourceIdentityComparer.Instance.GetHashCode(value.Substring(separator + 1));
        }
    }
}
