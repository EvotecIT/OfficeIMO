using System.Collections.Concurrent;
using System.Net;
using System.Net.Http;
using System.Net.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;

namespace OfficeIMO.Printing;

/// <summary>Credentials, trusted certificates and the authentication state a printer service shares between its IPP requests.</summary>
internal sealed class IppSecurity {
    private readonly ConcurrentDictionary<string, IppAuthenticator> _authenticators = new(StringComparer.Ordinal);

    internal IppSecurity(ICredentials? credentials, IEnumerable<string> fingerprints, bool requireEncryption = false, bool allowUnencryptedCredentials = false) {
        Credentials = credentials;
        RequireEncryption = requireEncryption;
        AllowUnencryptedCredentials = allowUnencryptedCredentials;
        Fingerprints = new HashSet<string>(fingerprints.Select(IppCertificateCheck.Normalize), StringComparer.Ordinal);
    }

    internal static IppSecurity None { get; } = new(null, []);

    internal ICredentials? Credentials { get; }
    /// <summary>Refuses connections that are neither TLS nor the scheduler on this computer.</summary>
    internal bool RequireEncryption { get; }
    /// <summary>Answers Digest and Basic challenges on unencrypted connections too.</summary>
    internal bool AllowUnencryptedCredentials { get; }
    internal IReadOnlyCollection<string> Fingerprints { get; }

    /// <summary>One authenticator per printer, so a challenge answered once is answered up front on the next request instead of after an upload.</summary>
    internal IppAuthenticator Authenticator(Uri httpUri, bool localScheduler) =>
        _authenticators.GetOrAdd((localScheduler ? "local|" : "") + httpUri.GetLeftPart(UriPartial.Path), _ => new IppAuthenticator(Credentials, localScheduler, AllowUnencryptedCredentials));
}

/// <summary>Accepts a printer certificate the system trusts, or one whose SHA-256 fingerprint the caller listed.</summary>
internal sealed class IppCertificateCheck {
    private readonly IReadOnlyCollection<string> _trusted;

    internal IppCertificateCheck(IReadOnlyCollection<string> trusted) => _trusted = trusted;

    /// <summary>Fingerprint of the last certificate refused, for the error message.</summary>
    internal string? RefusedFingerprint { get; private set; }

    internal bool Validate(X509Certificate2? certificate, SslPolicyErrors errors) {
        if (errors == SslPolicyErrors.None) return true;
        if (certificate is null) return false;
        string fingerprint = Fingerprint(certificate);
        if (_trusted.Contains(fingerprint)) return true;
        RefusedFingerprint = fingerprint;
        return false;
    }

    internal static string Fingerprint(X509Certificate2 certificate) {
        using SHA256 sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(certificate.RawData)).Replace("-", ":");
    }

    /// <summary>Upper-case hex pairs separated by colons; spaces, colons and dashes in the input are ignored.</summary>
    internal static string Normalize(string fingerprint) {
        if (fingerprint is null) throw new ArgumentException("A certificate fingerprint is required.");
        string hex = new(fingerprint.Where(character => character is not (' ' or ':' or '-')).Select(char.ToUpperInvariant).ToArray());
        if (hex.Length != 64 || hex.Any(character => !OfficeRuntimeCompatibility.IsAsciiHexDigit(character)))
            throw new ArgumentException($"'{fingerprint}' is not a SHA-256 certificate fingerprint of 64 hexadecimal digits.");
        return string.Join(":", Enumerable.Range(0, 32).Select(index => hex.Substring(index * 2, 2)));
    }
}

/// <summary>
/// Answers HTTP authentication challenges: Digest (RFC 7616) and Basic (RFC 7617) with the caller's credentials, and the CUPS
/// <c>Local</c> certificate and <c>PeerCred</c> schemes toward the local scheduler. Digest and Basic are answered only over TLS or to the local
/// scheduler unless the caller allows unencrypted credentials. Once a challenge is answered, later requests carry the answer up front.
/// </summary>
internal sealed class IppAuthenticator {
    private static readonly string[] LocalCertificatePaths = { "/private/var/run/cups/certs/0", "/var/run/cups/certs/0", "/run/cups/certs/0" };
    private readonly ICredentials? _credentials;
    private readonly bool _localScheduler;
    private readonly bool _allowUnencrypted;
    private readonly object _gate = new();
    private IppChallenge? _answered;
    private NetworkCredential? _credential;
    private int _nonceCount;

    internal IppAuthenticator(ICredentials? credentials, bool localScheduler, bool allowUnencrypted = false) {
        _allowUnencrypted = allowUnencrypted;
        _credentials = credentials;
        _localScheduler = localScheduler;
    }

    /// <summary>Paths tried for the CUPS local certificate; tests replace them.</summary>
    internal IReadOnlyList<string> CertificatePaths { get; set; } = LocalCertificatePaths;

    /// <summary>The Authorization header for the next request, or null before any challenge was answered, with the challenge it answers.</summary>
    internal string? Authorization(Uri requestUri, out IppChallenge? answered) {
        lock (_gate) {
            answered = _answered;
            return answered is null ? null : Answer(answered, requestUri);
        }
    }

    /// <summary>
    /// Chooses a challenge to answer from 401 response headers. Returns false with the reason when none can be answered, or when the
    /// same challenge was already answered and refused, so a wrong password is reported instead of retried. <paramref name="attempted"/> is
    /// the challenge the refused request answered, from <see cref="Authorization"/>, so concurrent requests judge only their own answer.
    /// </summary>
    internal bool Accept(IEnumerable<string> headers, Uri requestUri, IppChallenge? attempted, out IppRefusal refusal) {
        IReadOnlyList<IppChallenge> challenges = IppChallenge.Parse(headers);
        bool secure = requestUri.Scheme == Uri.UriSchemeHttps;
        bool credentialsAllowed = secure || _localScheduler || _allowUnencrypted;
        lock (_gate) {
            // A challenge that arrives although the request carried an answer means that answer was refused, unless a Digest nonce went stale.
            IppChallenge? previous = attempted;
            foreach (IppChallenge challenge in Rank(challenges)) {
                if (!CanAnswer(challenge, requestUri, credentialsAllowed, out NetworkCredential? credential)) continue;
                bool stale = challenge.Is("Digest") && string.Equals(challenge["stale"], "true", StringComparison.OrdinalIgnoreCase);
                if (previous is not null && previous.Scheme.Equals(challenge.Scheme, StringComparison.OrdinalIgnoreCase) && !stale) continue;
                // The nonce count runs per server nonce (RFC 7616 section 3.4): a request that missed an answer already in use keeps counting.
                bool sameNonce = _answered is not null && _answered.Is(challenge.Scheme) && challenge["nonce"] is { } nonce
                    && string.Equals(_answered["nonce"], nonce, StringComparison.Ordinal) && string.Equals(_answered["realm"], challenge["realm"], StringComparison.Ordinal);
                _answered = challenge;
                _credential = credential;
                if (!sameNonce) _nonceCount = 0;
                refusal = default;
                return true;
            }
            // Another request may have answered a newer challenge meanwhile; keep that answer.
            if (ReferenceEquals(_answered, attempted)) _answered = null;
            refusal = Refusal(challenges, previous, requestUri, credentialsAllowed);
            return false;
        }
    }

    /// <summary>CUPS's own local schemes first, then Digest with the strongest hash, then Basic.</summary>
    private static IEnumerable<IppChallenge> Rank(IReadOnlyList<IppChallenge> challenges) => challenges.OrderBy(challenge =>
        challenge.Is("Local") ? 0 : challenge.Is("PeerCred") ? 1
        : challenge.Is("Digest") ? (challenge["algorithm"]?.StartsWith("SHA-256", StringComparison.OrdinalIgnoreCase) == true ? 2 : 3)
        : challenge.Is("Basic") ? 4 : 9);

    private bool CanAnswer(IppChallenge challenge, Uri requestUri, bool credentialsAllowed, out NetworkCredential? credential) {
        credential = null;
        if (challenge.Is("Local")) return _localScheduler && ReadLocalCertificate() is not null;
        if (challenge.Is("PeerCred")) return _localScheduler && UserName() is not null;
        if (!credentialsAllowed) return false;
        if (challenge.Is("Digest")) {
            string algorithm = challenge["algorithm"] ?? "MD5";
            if (!(algorithm.Equals("MD5", StringComparison.OrdinalIgnoreCase) || algorithm.Equals("MD5-sess", StringComparison.OrdinalIgnoreCase) ||
                algorithm.Equals("SHA-256", StringComparison.OrdinalIgnoreCase) || algorithm.Equals("SHA-256-sess", StringComparison.OrdinalIgnoreCase))) return false;
            if (challenge["qop"] is { } qop && !qop.Split(',').Any(item => item.Trim().Equals("auth", StringComparison.OrdinalIgnoreCase))) return false;
            if (challenge["nonce"] is null) return false;
            credential = _credentials?.GetCredential(requestUri, "Digest");
            return credential is not null;
        }
        if (challenge.Is("Basic")) {
            credential = _credentials?.GetCredential(requestUri, "Basic");
            return credential is not null;
        }
        return false;
    }

    private IppRefusal Refusal(IReadOnlyList<IppChallenge> challenges, IppChallenge? previous, Uri requestUri, bool credentialsAllowed) {
        string offered = challenges.Count == 0 ? "an unnamed scheme" : string.Join(", ", challenges.Select(challenge => challenge.Scheme).Distinct(StringComparer.OrdinalIgnoreCase));
        if (previous is not null) return new(PrinterFailureReason.AuthenticationRequired, " It did not accept the supplied credentials.");
        if (_credentials is null)
            return new(PrinterFailureReason.AuthenticationRequired, $" It asks for {offered} authentication; supply credentials through PrintServiceOptions.Credentials.");
        if (!credentialsAllowed && challenges.Any(challenge => CanAnswer(challenge, requestUri, true, out _)))
            return new(PrinterFailureReason.EncryptionRequired, " The credentials were not sent because the connection is not encrypted. Use the printer's ipps:// URI, "
                + "or set PrintServiceOptions.AllowUnencryptedCredentials.");
        return new(PrinterFailureReason.AuthenticationRequired, $" It asks for {offered} authentication, which cannot be answered with the supplied credentials.");
    }

    private string Answer(IppChallenge challenge, Uri requestUri) {
        if (challenge.Is("Local")) return "Local " + ReadLocalCertificate();
        if (challenge.Is("PeerCred")) return "PeerCred " + UserName();
        NetworkCredential credential = _credential!;
        if (challenge.Is("Basic"))
            return "Basic " + Convert.ToBase64String(Encoding.UTF8.GetBytes(credential.UserName + ":" + credential.Password));
        return Digest(challenge, credential, "POST", requestUri.PathAndQuery, ++_nonceCount, CreateNonce());
    }

    /// <summary>The Digest response for one request (RFC 7616 section 3.4).</summary>
    internal static string Digest(IppChallenge challenge, NetworkCredential credential, string method, string target, int nonceCount, string clientNonce) {
        string algorithm = challenge["algorithm"] ?? "MD5";
        bool sha = algorithm.StartsWith("SHA-256", StringComparison.OrdinalIgnoreCase);
        bool session = algorithm.EndsWith("-sess", StringComparison.OrdinalIgnoreCase);
        string realm = challenge["realm"] ?? string.Empty, nonce = challenge["nonce"]!;
        string Hash(string value) {
            using HashAlgorithm hash = sha ? SHA256.Create() : MD5.Create();
            return BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(value))).Replace("-", string.Empty).ToLowerInvariant();
        }
        string first = Hash(credential.UserName + ":" + realm + ":" + credential.Password);
        if (session) first = Hash(first + ":" + nonce + ":" + clientNonce);
        string second = Hash(method + ":" + target);
        bool qop = challenge["qop"] is not null;
        string count = nonceCount.ToString("x8", System.Globalization.CultureInfo.InvariantCulture);
        string response = qop ? Hash(first + ":" + nonce + ":" + count + ":" + clientNonce + ":auth:" + second) : Hash(first + ":" + nonce + ":" + second);
        var header = new StringBuilder("Digest username=").Append(Quote(credential.UserName)).Append(", realm=").Append(Quote(realm))
            .Append(", nonce=").Append(Quote(nonce)).Append(", uri=").Append(Quote(target)).Append(", algorithm=").Append(algorithm)
            .Append(", response=").Append(Quote(response));
        if (challenge["opaque"] is { } opaque) header.Append(", opaque=").Append(Quote(opaque));
        if (qop) header.Append(", qop=auth, nc=").Append(count).Append(", cnonce=").Append(Quote(clientNonce));
        return header.ToString();
    }

    private static string Quote(string value) => "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";

    private static string CreateNonce() {
        var bytes = new byte[16];
        using (RandomNumberGenerator random = RandomNumberGenerator.Create()) random.GetBytes(bytes);
        return BitConverter.ToString(bytes).Replace("-", string.Empty).ToLowerInvariant();
    }

    private string? ReadLocalCertificate() {
        foreach (string path in CertificatePaths) {
            try {
                string value = File.ReadAllText(path).Trim();
                if (value.Length is > 0 and <= 1024 && value.All(OfficeRuntimeCompatibility.IsAsciiHexDigit)) return value;
            } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                // The certificate is readable only by the scheduler's system group; other users answer with PeerCred.
            }
        }
        return null;
    }

    private static string? UserName() {
        string name;
        try { name = Environment.UserName; } catch (PlatformNotSupportedException) { return null; }
        return name is { Length: > 0 and <= 255 } && name.All(character => character > ' ' && character < 0x7F) ? name : null;
    }
}

/// <summary>Why an authentication challenge was not answered.</summary>
internal readonly record struct IppRefusal(PrinterFailureReason Reason, string Message);

/// <summary>One challenge from a WWW-Authenticate header: a scheme and its parameters.</summary>
internal sealed class IppChallenge {
    private readonly Dictionary<string, string> _parameters;

    private IppChallenge(string scheme, Dictionary<string, string> parameters) {
        Scheme = scheme;
        _parameters = parameters;
    }

    internal string Scheme { get; }

    internal string? this[string name] => _parameters.TryGetValue(name, out string? value) ? value : null;

    internal bool Is(string scheme) => Scheme.Equals(scheme, StringComparison.OrdinalIgnoreCase);

    /// <summary>Parses header values that may each hold several comma-separated challenges, such as <c>Local trc="y", PeerCred, Basic realm="CUPS"</c>.</summary>
    internal static IReadOnlyList<IppChallenge> Parse(IEnumerable<string> headers) {
        var challenges = new List<IppChallenge>();
        foreach (string header in headers) {
            if (header is null || header.Length > 16384) continue;
            int at = 0;
            IppChallenge? current = null;
            while (at < header.Length) {
                SkipSeparators(header, ref at);
                string token = Token(header, ref at);
                if (token.Length == 0) {
                    at++;
                    continue;
                }
                SkipSpaces(header, ref at);
                if (at < header.Length && header[at] == '=' && current is not null && !(at + 1 < header.Length && header[at + 1] == '=')) {
                    at++;
                    SkipSpaces(header, ref at);
                    current._parameters[token.ToLowerInvariant()] = Value(header, ref at);
                    continue;
                }
                current = new IppChallenge(token, new Dictionary<string, string>(StringComparer.Ordinal));
                challenges.Add(current);
                // A token68 credential, such as Negotiate's, follows the scheme without a name; it is not needed to choose a scheme.
                int mark = at;
                string next = Token(header, ref at);
                SkipSpaces(header, ref at);
                if (next.Length > 0 && at < header.Length && header[at] == '=' && !(at + 1 < header.Length && header[at + 1] == '=')) at = mark;
                else if (next.Length > 0) while (at < header.Length && header[at] == '=') at++;
            }
        }
        return challenges;
    }

    private static void SkipSpaces(string text, ref int at) {
        while (at < text.Length && (text[at] == ' ' || text[at] == '\t')) at++;
    }

    private static void SkipSeparators(string text, ref int at) {
        while (at < text.Length && (text[at] == ' ' || text[at] == '\t' || text[at] == ',')) at++;
    }

    private static string Token(string text, ref int at) {
        int start = at;
        while (at < text.Length && text[at] > ' ' && text[at] < 0x7F && "()<>@,;:\\\"/[]?={}".IndexOf(text[at]) < 0) at++;
        return text.Substring(start, at - start);
    }

    private static string Value(string text, ref int at) {
        if (at < text.Length && text[at] == '"') {
            var value = new StringBuilder();
            at++;
            while (at < text.Length && text[at] != '"') {
                if (text[at] == '\\' && at + 1 < text.Length) at++;
                value.Append(text[at++]);
            }
            at++;
            return value.ToString();
        }
        return Token(text, ref at);
    }
}
