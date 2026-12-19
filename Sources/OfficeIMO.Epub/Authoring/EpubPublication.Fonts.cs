namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    private const string EncryptionPath = "META-INF/encryption.xml";
    private static readonly XNamespace Encryption = "http://www.w3.org/2001/04/xmlenc#";
    private static readonly XNamespace Container = "urn:oasis:names:tc:opendocument:xmlns:container";

    private HashSet<string> LocalFontPaths() => new HashSet<string>(Manifest
        .Where(item => item.Reference.ContainerPath != null)
        .GroupBy(item => item.Reference.ContainerPath!, StringComparer.Ordinal)
        .Where(group => group.All(item => EpubFontObfuscation.IsFontMediaType(item.MediaType)))
        .Select(group => group.Key), StringComparer.Ordinal);

    private string[] FindClearFonts() {
        var protectedPaths = new HashSet<string>(_encryption.Select(item => item.Path), StringComparer.Ordinal);
        return LocalFontPaths().Where(path => _entries.ContainsKey(path) && !protectedPaths.Contains(path))
            .OrderBy(path => path, StringComparer.Ordinal).ToArray();
    }

    private void EnsureEditableFont(EpubEncryptionInfo entry, HashSet<string> fontPaths) {
        if (_rootfilePaths.Length != 1 || !entry.IsFontObfuscation || !fontPaths.Contains(entry.Path))
            throw new NotSupportedException("Editing protected resources requires manifest fonts with recognized obfuscation in one rendition.");
    }

    private void ValidateFontIdentityChange(string identifier) {
        var paths = LocalFontPaths();
        foreach (EpubEncryptionInfo entry in _encryption) EnsureEditableFont(entry, paths);
        foreach (EpubEncryptionKind kind in _encryption.Select(entry => entry.Kind).Distinct()) {
            // Validate both keys before altering package identity.
            TransformFont(Array.Empty<byte>(), kind, _originalIdentifier);
            TransformFont(Array.Empty<byte>(), kind, identifier);
        }
    }

    private void ApplyFontObfuscation(Dictionary<string, byte[]> entries, string[] clearFonts, CancellationToken token) {
        string identifier = Identifier;
        if (_encryption.Count != 0 && identifier != _originalIdentifier) {
            ValidateFontIdentityChange(identifier);
            foreach (EpubEncryptionInfo entry in _encryption) {
                token.ThrowIfCancellationRequested();
                byte[] clear = TransformFont(entries[entry.Path], entry.Kind, _originalIdentifier);
                entries[entry.Path] = TransformFont(clear, entry.Kind, identifier);
            }
        }
        if (clearFonts.Length == 0) return;
        if (_rootfilePaths.Length != 1)
            throw new NotSupportedException("Adding obfuscation requires a single rendition so its font key is unambiguous.");
        XDocument descriptor = entries.TryGetValue(EncryptionPath, out byte[]? retained)
            ? ParseXml(retained, _maximumMetadataBytes, nameof(EpubPublicationLoadOptions.MaxMetadataBytes))
            : new XDocument(new XElement(Container + "encryption", new XAttribute(XNamespace.Xmlns + "enc", Encryption)));
        foreach (string path in clearFonts) {
            token.ThrowIfCancellationRequested();
            entries[path] = TransformFont(entries[path], EpubEncryptionKind.IdpfFontObfuscation, identifier);
            descriptor.Root!.Add(new XElement(Encryption + "EncryptedData",
                new XElement(Encryption + "EncryptionMethod", new XAttribute("Algorithm", EpubFontObfuscation.IdpfAlgorithm)),
                new XElement(Encryption + "CipherData", new XElement(Encryption + "CipherReference",
                    new XAttribute("URI", EncodePath(path))))));
        }
        entries[EncryptionPath] = SerializeXml(descriptor, Math.Min(_maximumMetadataBytes, _maximumEntryBytes), RetainedLimitName(long.MaxValue, metadata: true));
    }

    private static byte[] TransformFont(byte[] data, EpubEncryptionKind kind, string? identifier) {
        if (EpubFontObfuscation.TryTransform(data, kind, identifier, out byte[] result, out string? error)) return result;
        throw new NotSupportedException("Cannot transform obfuscated EPUB font: " + error + ".");
    }
}
