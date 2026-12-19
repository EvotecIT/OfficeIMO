namespace OfficeIMO.OpenDocument;

public abstract partial class OdfDocument {
    /// <summary>Package entry paths currently stored in the document.</summary>
    public IReadOnlyList<string> PackageEntries => Package.Entries.Select(entry => entry.Name).ToList();

    /// <summary>Native non-XML/control payload paths in package order; excludes directory records, mimetype, XML and RDF metadata parts.</summary>
    public IReadOnlyList<string> BinaryPayloadEntries => Package.Entries.Where(entry => OdfPackage.IsBinaryPayloadPath(entry.Name))
        .Select(entry => entry.Name).ToList();

    /// <summary>Normalizes a package reference through the native owner without fetching or resolving filesystem targets.</summary>
    public static string NormalizePackageEntryPath(string reference) {
        ArgumentNullException.ThrowIfNull(reference);
        return OdfPackagePath.NormalizeHref(reference);
    }

    /// <summary>Declared content type of an already-loaded package entry. External references are never fetched.</summary>
    public string? GetPackageEntryContentType(string reference) => Package.GetRequiredEntry(NormalizePackageEntryPath(reference)).MediaType;

    /// <summary>Decoded or declared byte length of a package entry without expanding a deferred binary payload.</summary>
    public long GetPackageEntryLength(string reference) => Package.GetRequiredEntry(NormalizePackageEntryPath(reference)).ByteLength;

    /// <summary>Reports whether native entry bytes are deferred, fully loaded or checked by the supported ODF decryption profile.</summary>
    public OdfPackageEntryPayloadState GetPackageEntryPayloadState(string reference) =>
        Package.GetRequiredEntry(NormalizePackageEntryPath(reference)).PayloadState;

    /// <summary>Returns a defensive copy of one already-loaded package entry without resolving external links.</summary>
    public byte[] GetPackageEntryBytes(string path) => GetPackageEntryBytes(path, long.MaxValue);

    /// <summary>Returns an already-loaded entry within an explicit byte ceiling, checked before creating its defensive copy. External links are never resolved.</summary>
    public byte[] GetPackageEntryBytes(string path, long maxBytes) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentOutOfRangeException.ThrowIfNegative(maxBytes);
        string normalized = OdfPackagePath.NormalizeHref(path);
        if (normalized.Length == 0) throw new ArgumentException("Package entry path cannot be empty.", nameof(path));
        OdfPackageEntry entry = Package.GetRequiredEntry(normalized);
        if (entry.ByteLength > maxBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, nameof(maxBytes), maxBytes, message: "Package entry exceeds maxBytes.");
        byte[] bytes = entry.GetBytesForSave();
        if (bytes.LongLength > maxBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, nameof(maxBytes), maxBytes, message: "Package entry exceeds maxBytes.");
        return (byte[])bytes.Clone();
    }
}
