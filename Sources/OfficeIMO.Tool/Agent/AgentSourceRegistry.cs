using OfficeIMO.Email.Store;
using OfficeIMO.Email.Data;
using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class AgentSourceRegistry(AgentPathPolicy? pathPolicy = null) {
    private const string EmailDataPrefix = "officeimo-email-data:";
    private const string EmailStorePrefix = "officeimo-email-store:";
    private static readonly byte[] FingerprintSeparator = new byte[] { 0 };
    private readonly AgentPathPolicy _pathPolicy = pathPolicy ?? new AgentPathPolicy();
    private readonly ConcurrentDictionary<string, AgentSourceRegistration> _sources =
        new(StringComparer.Ordinal);

    internal AgentSourceRegistration Register(
        string path,
        CancellationToken cancellationToken = default) {
        if (!Directory.Exists(path) &&
            string.Equals(Path.GetExtension(path), ".dbx", StringComparison.OrdinalIgnoreCase)) {
            return RegisterEmailStore(path, OfficeImoAgentService.CreateEmailStoreOptions(), cancellationToken);
        }

        AgentSourceRegistration registration = Create(path, cancellationToken);
        // A default-bounded request must not discard an earlier confirmed iWork
        // admission if its own read later fails. The caller still uses its default.
        _sources.AddOrUpdate(registration.SourceId, registration, (_, existing) =>
            registration with { IWorkMaximumPackageBytes = existing.IWorkMaximumPackageBytes });
        return registration;
    }

    internal AgentSourceRegistration RegisterEmailData(string path, EmailDataOpenOptions openOptions,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(openOptions);
        AgentSourceRegistration registration = Create(path, cancellationToken, openOptions);
        _sources[registration.SourceId] = registration;
        return registration;
    }

    internal AgentSourceRegistration RegisterEmailStore(string path, EmailStoreReaderOptions storeOptions,
        CancellationToken cancellationToken = default) {
        var options = new EmailDataOpenOptions { Store = storeOptions, ExpectedKind = EmailDataArtifactKind.Store };
        AgentSourceRegistration registration = Create(path, cancellationToken, options, emailContentSearch: true);
        _sources[registration.SourceId] = registration;
        return registration;
    }

    internal AgentSourceRegistration Resolve(
        string sourceId,
        CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(sourceId) ||
            !_sources.TryGetValue(sourceId, out AgentSourceRegistration? registered)) {
            throw new AgentUsageException(
                "Unknown source id. Inspect or search the source again before fetching content.");
        }
        AgentSourceRegistration current = Create(registered.Path, cancellationToken, registered.EmailDataOptions,
            registered.EmailContentSearch, registered.IWorkMaximumPackageBytes, registered.Path);
        if (!string.Equals(current.SourceId, sourceId, StringComparison.Ordinal)) {
            _sources.TryRemove(sourceId, out _);
            throw new AgentUsageException(
                "The source changed after the id was issued. Inspect or search it again.");
        }
        return current;
    }

    internal string GetRegisteredPath(string sourceId) {
        if (string.IsNullOrWhiteSpace(sourceId) || !_sources.TryGetValue(sourceId, out var source))
            throw new AgentUsageException("Unknown source id. Inspect or search the source again before fetching content.");
        return source.Path;
    }

    internal AgentSourceRegistration Resolve(
        string sourceId,
        string path,
        CancellationToken cancellationToken = default) {
        bool contentSearch = sourceId.StartsWith(EmailStorePrefix, StringComparison.Ordinal);
        EmailDataOpenOptions? dataOptions = _sources.TryGetValue(sourceId, out var registered)
            ? registered.EmailDataOptions : contentSearch
                ? new EmailDataOpenOptions { Store = OfficeImoAgentService.CreateEmailStoreOptions(), ExpectedKind = EmailDataArtifactKind.Store }
                : sourceId.StartsWith(EmailDataPrefix, StringComparison.Ordinal) ? EmailDataOpenOptions.CreateForInspection() : null;
        AgentSourceRegistration current = Create(path, cancellationToken, dataOptions, contentSearch,
            registered?.IWorkMaximumPackageBytes, registered?.Path);
        if (!string.Equals(current.SourceId, sourceId, StringComparison.Ordinal)) {
            throw new AgentUsageException(
                "The supplied path does not match the source id, or the source changed. Search it again.");
        }
        _sources[sourceId] = current;
        return current;
    }

    private AgentSourceRegistration Create(
        string path,
        CancellationToken cancellationToken, EmailDataOpenOptions? dataOptions = null, bool emailContentSearch = false,
        long? iworkMaximumPackageBytes = null, string? expectedPath = null) {
        string fullPath = OfficeImoToolPathSafety.ResolveExistingLinks(path);
        // Reject relocated registered paths before inspecting their new targets.
        // The caller's prior authorization cannot admit a later link replacement.
        if (expectedPath != null && !string.Equals(fullPath, expectedPath, StringComparison.Ordinal))
            throw new AgentUsageException("The source path changed after the id was issued. Inspect or search it again.");
        bool isDirectory = Directory.Exists(fullPath);
        long? length = isDirectory ? null : new FileInfo(fullPath).Length;
        DateTime lastWriteUtc = isDirectory
            ? Directory.GetLastWriteTimeUtc(fullPath)
            : File.GetLastWriteTimeUtc(fullPath);
        string hash = CreateHash(
            fullPath,
            isDirectory,
            length,
            lastWriteUtc,
            cancellationToken, dataOptions, null, iworkMaximumPackageBytes);
        return new AgentSourceRegistration(
            (emailContentSearch ? EmailStorePrefix : dataOptions == null ? "officeimo:" : EmailDataPrefix) + hash.Substring(0, 24),
            fullPath,
            isDirectory,
            length,
            lastWriteUtc, dataOptions, emailContentSearch, iworkMaximumPackageBytes);
    }

    private string CreateHash(
        string fullPath,
        bool isDirectory,
        long? length,
        DateTime lastWriteUtc,
        CancellationToken cancellationToken, EmailDataOpenOptions? dataOptions, string? capturedIWorkContentHash,
        long? iworkMaximumPackageBytes = null) {
        using IncrementalHash fingerprint = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        Append(fingerprint, fullPath);
        Append(fingerprint, isDirectory ? "directory" : "file");
        bool iworkPackage = dataOptions is null && IsIWorkPackagePath(fullPath);
        Append(fingerprint, iworkPackage ? null : length?.ToString(System.Globalization.CultureInfo.InvariantCulture));
        // Native identities bind captured content. File length and timestamps do
        // not identify an in-place edit and are informational metadata only.
        if (!iworkPackage) Append(fingerprint, lastWriteUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture));
        if (dataOptions != null) {
            // Identity discovery uses the same bounded artifact owners as the inspector.
            using var opened = EmailDataArtifact.Open(fullPath, dataOptions, _pathPolicy.OpenMailFile, cancellationToken);
            Append(fingerprint, opened.Kind.ToString());
            if (opened.Store != null) Append(fingerprint, opened.Store.GetDurableSourceFingerprint(cancellationToken));
            else if (opened.AddressBook != null) Append(fingerprint, opened.AddressBook.GetDurableSourceFingerprint(cancellationToken));
            else {
                long maximum = opened.Email != null ? dataOptions.Email.MaxInputBytes : dataOptions.ContentLines.MaxInputBytes;
                using FileStream input = _pathPolicy.OpenFile(fullPath);
                var buffer = new byte[64 * 1024]; long total = 0; int read;
                while ((read = input.Read(buffer, 0, buffer.Length)) != 0) {
                    cancellationToken.ThrowIfCancellationRequested(); total = checked(total + read);
                    if (total > maximum) throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxInputBytes", maximum, message: "The mail-data source exceeds its bounded identity-read policy.");
                    fingerprint.AppendData(buffer, 0, read);
                }
            }
        } else if (iworkPackage) {
            Append(fingerprint, capturedIWorkContentHash ?? ComputeIWorkSourceHash(fullPath, isDirectory, iworkMaximumPackageBytes, cancellationToken));
        } else if (isDirectory) {
            using EmailStore session = EmailStore.Open(
                fullPath,
                cancellationToken: cancellationToken);
            Append(fingerprint, session.GetCatalogFingerprint(cancellationToken));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return Convert.ToHexString(fingerprint.GetHashAndReset()).ToLowerInvariant();
    }

    private static void Append(IncrementalHash fingerprint, string? value) {
        fingerprint.AppendData(Encoding.UTF8.GetBytes(value ?? string.Empty));
        fingerprint.AppendData(FingerprintSeparator);
    }
}

internal sealed record AgentSourceRegistration(
    string SourceId,
    string Path,
    bool IsDirectory,
    long? LengthBytes,
    DateTime LastWriteUtc,
    EmailDataOpenOptions? EmailDataOptions = null,
    bool EmailContentSearch = false,
    long? IWorkMaximumPackageBytes = null);
