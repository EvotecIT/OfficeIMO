using OfficeIMO.Core.Internal;
namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    /// <summary>
    /// Atomically replaces selected XHTML/SVG documents after validating their identifiers and the
    /// resulting publication references. Use one batch when moving targets or repairing cross-document
    /// links. A rejected or cancelled batch leaves all retained content unchanged.
    /// </summary>
    public void SetContentXml(IReadOnlyDictionary<string, XDocument> documents, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(documents);
        cancellationToken.ThrowIfCancellationRequested();
        if (documents.Count == 0) return;
        CommitContentEdits(documents, cancellationToken, validatePublication: true);
    }

    // Stage every payload and the combined retention budget before committing any
    // document. This keeps cross-document semantic edits atomic without a ZIP round-trip.
    private void CommitContentEdits(IReadOnlyDictionary<string, XDocument> documents, CancellationToken token, bool validatePublication = false, Action<XElement>? packageEdit = null) {
        var edits = new List<(string Path, EpubManifestItem Item, XDocument Document)>(documents.Count);
        var selectedPaths = new HashSet<string>(StringComparer.Ordinal);
        long replacedBytes = 0;
        foreach (var pair in documents) {
            token.ThrowIfCancellationRequested();
            if (pair.Value == null) throw new ArgumentException("Content documents cannot be null.", nameof(documents));
            EpubManifestItem item = RequireManifestItem(pair.Key);
            string path = RequireLocalPath(item);
            EnsureResourceMutationAllowed(path);
            if (_encryption.Any(encryption => encryption.Path == path))
                throw new NotSupportedException("Encrypted/obfuscated content cannot be edited.");
            if (!selectedPaths.Add(path)) throw new InvalidDataException("Content edits select the same resource through multiple manifest declarations.");
            replacedBytes += _entries[path].LongLength;
            edits.Add((path, item, pair.Value));
        }
        // Credit all selected old payloads before staging so dictionary order cannot
        // reject a valid batch, then cap each serialization by the remaining space.
        long maximumStagedBytes = _maximumRetainedBytes - (RetainedPayloadBytes - replacedBytes);
        long stagedBytes = 0;
        var payloads = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var edit in edits) {
            token.ThrowIfCancellationRequested();
            ValidateContent(edit.Document, edit.Item.MediaType);
            HashSet<string> ids = EpubContentIdentifiers.Collect(edit.Document.Root!, edit.Path, true, token);
            EpubContentIdentifiers.ValidateReferences(edit.Document.Root!, ids, edit.Path, token);
            long allowance = Math.Min(_maximumEntryBytes, maximumStagedBytes - stagedBytes);
            if (allowance < 1) throw RetainedLimitExceeded(nameof(EpubPublicationLoadOptions.MaxExpandedBytes), "Content edits exceed the publication's retained-byte limit.");
            byte[] bytes = SerializeXml(edit.Document, allowance, RetainedLimitName(maximumStagedBytes - stagedBytes));
            payloads.Add(edit.Path, bytes);
            stagedBytes += bytes.LongLength;
        }
        long delta = stagedBytes - replacedBytes;
        // The package edit applies in place and is undone if validation, the budget or cancellation
        // rejects the batch, so a rejected batch leaves every document and declaration unchanged.
        EditPackage(() => {
            packageEdit?.Invoke(Root);
            if (validatePublication) ValidateContentEdits(edits, payloads, token);
        }, delta, token);
        foreach (var pair in payloads) _entries[pair.Key] = pair.Value;
        _retainedBytes += delta;
        MarkChanged();
    }

    /// <summary>Reads XML the caller supplies, reporting the reader's character limit as the publication's entry limit.</summary>
    private T ReadAuthoringXml<T>(Func<T> read) {
        try {
            return read();
        } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, nameof(EpubPublicationLoadOptions.MaxEntryBytes), _maximumEntryBytes,
                message: "Authored XHTML exceeds the configured entry limit.", innerException: exception);
        }
    }

    private IEnumerable<XNode> ParseAuthoringFragment(string xhtml) => ReadAuthoringXml(() => {
        string wrapped = "<div xmlns='" + Html.NamespaceName + "' xmlns:epub='" + Ops.NamespaceName + "'>" + xhtml + "</div>";
        using (var depthReader = XmlReader.Create(new StringReader(wrapped),
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = _maximumEntryBytes }))
            RequireAuthoringDepth(depthReader, CancellationToken.None);
        using (var reader = XmlReader.Create(new StringReader(wrapped),
            new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = _maximumEntryBytes }))
            return XElement.Load(reader, LoadOptions.PreserveWhitespace).Nodes().ToArray();
    });

    private static void RequireAuthoringDepth(XmlReader reader, CancellationToken token) {
        while (reader.Read()) {
            token.ThrowIfCancellationRequested();
            if (reader.Depth > 256) throw new InvalidDataException("Authored XHTML nesting exceeds 256 levels.");
        }
    }

    private XDocument EditableXhtml(string manifestId) {
        EpubManifestItem item = RequireManifestItem(manifestId);
        if (!HasMediaType(item.MediaType, "application/xhtml+xml")) throw new NotSupportedException("Semantic authoring requires XHTML content.");
        string path = RequireLocalPath(item);
        if (_encryption.Any(encryption => encryption.Path == path)) throw new NotSupportedException("Encrypted content cannot be edited.");
        XDocument document = GetContentXml(manifestId);
        ValidateContent(document, item.MediaType);
        return document;
    }

    private static XElement RequireContentElement(XDocument document, string id) {
        XElement[] matches = document.Root!.DescendantsAndSelf().Where(element =>
            (string?)element.Attribute("id") == id || (string?)element.Attribute(XNamespace.Xml + "id") == id).ToArray();
        if (matches.Length != 1) throw new InvalidDataException("Expected one content element with identifier: " + id);
        return matches[0];
    }
}
