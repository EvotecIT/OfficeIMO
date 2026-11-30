using System.Buffers;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private const string EmbeddedPackageRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "package";
    private const string EmbeddedObjectRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "oleObject";
    private const string VideoDataRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "video";
    private const string AudioDataRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";
    private const string MediaDataRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/media";

    // Sessions may read the same borrowed ZIP stream. Keep discovery and each selected read on one cursor at a time.
    private SemaphoreSlim? _payloadReadGate;
    private SemaphoreSlim PayloadReadGate => LazyInitializer.EnsureInitialized(ref _payloadReadGate, static () => new SemaphoreSlim(1, 1))!;

    private List<OfficeEmbeddedPayloadInfo>? GetPackagePayloads(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (IsSdkLoaded) return null;
        SemaphoreSlim gate = PayloadReadGate;
        gate.Wait(cancellationToken);
        try { return CollectPackagePayloads(cancellationToken); }
        finally { gate.Release(); }
    }

    private List<OfficeEmbeddedPayloadInfo>? CollectPackagePayloads(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (ReadablePackage is not { } package) return null;
        return CollectPackagePayloads(visit => TryVisitPackageGraph(package, cancellationToken, visit));
    }

    private static List<OfficeEmbeddedPayloadInfo>? CollectPackagePayloads(Func<Action<PackageGraphRelationship>, bool> visitGraph) {
        var found = new List<OfficeEmbeddedPayloadInfo>();
        if (!visitGraph(relationship => {
                OfficeEmbeddedPayloadKind? kind = ClassifyPayload(relationship.Type, relationship.Part, relationship.ContentType);
                if (kind == null) return;
                string owner = relationship.Owner ?? "/";
                string fileName = Path.GetFileName(relationship.Part.Replace('/', Path.DirectorySeparatorChar));
                found.Add(new OfficeEmbeddedPayloadInfo(owner + "#" + relationship.Id, kind.Value, owner,
                    relationship.Id, relationship.Part, relationship.ContentType, fileName, -1, sha256: null));
            })) return null;

        found.Sort(static (left, right) => {
            int owner = StringComparer.OrdinalIgnoreCase.Compare(left.OwnerPartUri, right.OwnerPartUri);
            return owner != 0 ? owner : StringComparer.Ordinal.Compare(left.RelationshipId, right.RelationshipId);
        });
        return found;
    }

    private readonly record struct PackageGraphRelationship(string? Owner, string Id, string Type, string Part, string ContentType);

    private static bool TryVisitPackageGraph(OfficeOpcEditablePackage package, CancellationToken cancellationToken,
        Action<PackageGraphRelationship> visit, string? root = null, bool validateForSave = false, bool allowUnknownPartTypes = false) {
        if (package.PartNames.Any(name => name.EndsWith(".piece", StringComparison.OrdinalIgnoreCase) &&
            OfficeOpcPieceAssembler.HasPieceSuffix(name))) return false;
        if (validateForSave && !HasUniqueContentTypeEntries(package.ContentTypes)) return false;
        return TryVisitPackageGraph(owner => ReadEditablePackageRelationships(package, owner, strictXml: validateForSave), package.GetPartName,
            package.GetContentType, cancellationToken, visit, root, validateForSave, allowUnknownPartTypes);
    }

    private static bool TryVisitPackageGraph(OfficeOpcPackage package, CancellationToken cancellationToken,
        Action<PackageGraphRelationship> visit, bool validateForSave = false, bool allowUnknownPartTypes = false) {
        if (package.HasInterleavedParts || validateForSave && package.HasDuplicateContentTypes) return false;
        try {
            return TryVisitPackageGraph(validateForSave ? package.GetStandardRelationships : package.GetRelationships,
                package.GetPartName, package.GetContentType, cancellationToken, visit, validateForSave: validateForSave, allowUnknownPartTypes: allowUnknownPartTypes);
        } catch (Exception exception) when (exception is InvalidDataException or IOException or System.Xml.XmlException
            or ArgumentException or NotSupportedException or InvalidOperationException or OverflowException) {
            // The existing SDK opener decides how to report or repair malformed relationships.
            return false;
        }
    }

    private static bool HasUniqueContentTypeEntries(OfficeXmlTree types) {
        const int ns = OfficeXmlNamespaces.ContentTypes;
        var defaults = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        for (int node = types.FindChild(types.Root, ns, "Default"); node != OfficeXmlTree.NoNode;
             node = types.FindNextSibling(node, ns, "Default")) {
            string? extension = types.GetAttribute(node, OfficeXmlNamespaces.None, "Extension");
            if (extension != null && !defaults.Add(extension)) return false;
        }
        for (int node = types.FindChild(types.Root, ns, "Override"); node != OfficeXmlTree.NoNode;
             node = types.FindNextSibling(node, ns, "Override")) {
            string? part = types.GetAttribute(node, OfficeXmlNamespaces.None, "PartName");
            if (part != null && !overrides.Add(PartIdentity(part))) return false;
        }
        return true;
    }

    private static bool TryVisitPackageGraph(Func<string?, IReadOnlyList<OfficeOpcRelationship>?> getRelationships,
        Func<string, string?> getPartName, Func<string, string?> getContentType, CancellationToken cancellationToken,
        Action<PackageGraphRelationship> visit, string? root = null, bool validateForSave = false, bool allowUnknownPartTypes = false,
        bool rejectInvalidTargets = false) {
        var visited = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        HashSet<string>? dataParts = null;
        var pending = new Queue<string?>();
        pending.Enqueue(root);
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            string? owner = pending.Dequeue();
            if (validateForSave) {
                string part = OfficeOpcPartNames.GetRelationshipsPartName(owner);
                if (getPartName(part) != null && getContentType(part) != OfficeOpcEditablePackage.RelationshipContentType) return false;
            }
            if (getRelationships(owner) is not { } relationships) return false;
            if (relationships.Count == 0) continue;
            var targets = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            for (int index = 0; index < relationships.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeOpcRelationship relationship = relationships[index];
                if (relationship.Id.Length == 0 || relationship.Type.Length == 0) return false;
                if (validateForSave) {
                    System.Xml.XmlConvert.VerifyNCName(relationship.Id);
                    if (!Uri.TryCreate(relationship.Type, UriKind.Absolute, out _) ||
                        relationship.Target.Length == 0 ||
                        !Uri.TryCreate(relationship.Target, UriKind.RelativeOrAbsolute, out Uri? targetUri)) return false;
                    if (!relationship.IsExternal) {
                        bool hyperlink = relationship.Type == PowerPointPartRef.HyperlinkRelationshipType;
                        if (targetUri.IsAbsoluteUri || hyperlink && (relationship.TargetPartName is not { } hyperlinkTarget ||
                            OfficeOpcPartNames.GetRelationshipSourceDirectory(hyperlinkTarget) != null)) {
                            if (hyperlink && rejectInvalidTargets)
                                throw new ArgumentException("An internal hyperlink must target a package part.", "target");
                            return false;
                        }
                    }
                }
                if (relationship.IsExternal) continue;
                bool reference = IsReferenceRelationship(relationship.Type);
                if (reference && (!validateForSave || relationship.Type == PowerPointPartRef.HyperlinkRelationshipType)) continue;
                if (relationship.TargetPartName is not { } target || getPartName(target) is not { } part) {
                    if (rejectInvalidTargets)
                        throw new InvalidOperationException($"The relationship '{relationship.Id}' does not target an existing part.");
                    return false;
                }
                string identity = OfficeOpcPackage.GetPartIdentity(part);
                if (reference) {
                    // The SDK clones referenced media data parts, which do not contribute child relationships.
                    string? dataType = getContentType(part);
                    if (dataType == null || !MatchesSubtypeSavePart(relationship.Type, dataType) || visited.ContainsKey(identity)) {
                        if (rejectInvalidTargets)
                            throw new InvalidDataException($"The media relationship '{relationship.Id}' has an incompatible target.");
                        return false;
                    }
                    (dataParts ??= new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance)).Add(identity);
                    visit(new PackageGraphRelationship(owner, relationship.Id, relationship.Type, part, dataType));
                    continue;
                }
                if (dataParts?.Contains(identity) == true) {
                    if (rejectInvalidTargets)
                        throw new InvalidDataException($"The part '{part}' is referenced as both media and a document part.");
                    return false;
                }
                if (!targets.Add(identity)) return false;
                if (visited.TryGetValue(identity, out string? previousType)) {
                    if (previousType != relationship.Type) return false;
                } else {
                    visited.Add(identity, relationship.Type);
                    pending.Enqueue(part);
                }

                string? contentType = getContentType(part);
                if (contentType == null || !CanFollowPackageGraphPart(relationship.Type, contentType) ||
                    validateForSave && !MatchesSubtypeSavePart(relationship.Type, contentType, allowUnknownPartTypes)) {
                    if (rejectInvalidTargets)
                        throw new InvalidDataException($"The part '{part}' has an incompatible content type for its relationship.");
                    return false;
                }
                visit(new PackageGraphRelationship(owner, relationship.Id, relationship.Type, part, contentType));
            }
        }
        return true;
    }

    private static IReadOnlyList<OfficeOpcRelationship>? ReadEditablePackageRelationships(OfficeOpcEditablePackage package, string? owner,
        bool strictXml = false, bool requireTransitionalTypes = false, bool rejectMalformed = false) {
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(owner);
        if (!package.PartExists(relationshipsPart)) return Array.Empty<OfficeOpcRelationship>();
        OfficeXmlTree tree = package.GetXml(relationshipsPart);
        const int ns = OfficeXmlNamespaces.PackageRelationships;
        if (tree.Root == OfficeXmlTree.NoNode || !tree.IsElement(tree.Root, ns, "Relationships") ||
            strictXml && !HasStandardRelationshipMarkup(new OfficeXmlNode(tree, tree.Root))) {
            if (rejectMalformed)
                throw new System.Xml.XmlException($"The part '{relationshipsPart}' contains invalid relationship markup.");
            return null;
        }
        var relationships = new List<OfficeOpcRelationship>();
        var ids = new HashSet<string>(StringComparer.Ordinal);
        string? directory = OfficeOpcPartNames.GetRelationshipSourceDirectory(relationshipsPart);
        for (int node = tree.FindChild(tree.Root, ns, "Relationship"); node != OfficeXmlTree.NoNode;
             node = tree.FindNextSibling(node, ns, "Relationship")) {
            string? type = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            string? id = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
            string? target = tree.GetAttribute(node, OfficeXmlNamespaces.None, "Target");
            if (string.IsNullOrEmpty(type) || string.IsNullOrEmpty(id) || target == null || !ids.Add(id!)) return null;
            string? mode = tree.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode");
            if (mode != null && mode != "Internal" && mode != "External") return null;
            string normalized = OfficeXmlNamespaces.NormalizeRelationshipType(type!);
            if (requireTransitionalTypes && normalized != type) return null;
            relationships.Add(new OfficeOpcRelationship(directory, id!, normalized, target, mode == "External"));
        }
        return relationships;
    }

    private static bool IsReferenceRelationship(string type) =>
        type == PowerPointPartRef.HyperlinkRelationshipType || type == AudioDataRelationshipType ||
        type == VideoDataRelationshipType || type == MediaDataRelationshipType;

    private static bool CanFollowPackageGraphPart(string relationship, string contentType) {
        string? expected = relationship switch {
            PowerPointPartRef.SlideRelationshipType => PowerPointPackageModel.SlideContentType,
            PowerPointPartRef.SlideLayoutRelationshipType => PowerPointPackageModel.SlideLayoutContentType,
            PowerPointPartRef.SlideMasterRelationshipType => PowerPointPackageModel.SlideMasterContentType,
            PowerPointPartRef.ThemeRelationshipType => PowerPointPackageModel.ThemeContentType,
            NotesSlideRelationshipType => NotesSlideContentType,
            VbaProjectRelationshipType => VbaProjectContentType,
            _ => null
        };
        return expected == null || string.Equals(expected, contentType, StringComparison.OrdinalIgnoreCase);
    }

    private static OfficeEmbeddedPayloadKind? ClassifyPayload(string relationship, string partUri, string contentType) {
        if (relationship == EmbeddedPackageRelationshipType) return OfficeEmbeddedPayloadKind.EmbeddedPackage;
        if (relationship == EmbeddedObjectRelationshipType ||
            contentType.IndexOf("oleObject", StringComparison.OrdinalIgnoreCase) >= 0) return OfficeEmbeddedPayloadKind.OleObject;
        if (partUri.IndexOf("/activeX/", StringComparison.OrdinalIgnoreCase) >= 0 ||
            contentType.IndexOf("activeX", StringComparison.OrdinalIgnoreCase) >= 0) return OfficeEmbeddedPayloadKind.ActiveX;
        return partUri.IndexOf("/embeddings/", StringComparison.OrdinalIgnoreCase) >= 0 ? OfficeEmbeddedPayloadKind.Other : null;
    }

    private OfficeEmbeddedPayloadSource CreatePackagePayloadSource(OfficeEmbeddedPayloadInfo info) =>
        new(info, token => OpenPackagePayloadStream(info.PartUri, token), executeCancelableRead: (action, cancellationToken) => {
            SemaphoreSlim gate = PayloadReadGate;
            gate.Wait(cancellationToken);
            try { action(); }
            finally { gate.Release(); }
        });

    private Stream OpenPackagePayloadStream(string part, CancellationToken cancellationToken) {
        ThrowIfDisposed();
        cancellationToken.ThrowIfCancellationRequested();
        if (ReadablePackage is { } package) return package.OpenPartContentStream(part, cancellationToken);
        return PowerPointPartRef.Package(this, part).OpenRead();
    }

    private OfficeEmbeddedPayloadInfo ReadPackagePayloadInfo(OfficeEmbeddedPayloadInfo info, bool includeSha256) {
        SemaphoreSlim gate = PayloadReadGate;
        gate.Wait();
        try { return ReadPackagePayloadDetails(info, includeSha256); }
        finally { gate.Release(); }
    }

    private OfficeEmbeddedPayloadInfo ReadPackagePayloadDetails(OfficeEmbeddedPayloadInfo info, bool includeSha256) {
        long length;
        string? hash = null;
        if (!includeSha256 && ReadablePackage is { } package && package.TryGetBinaryLength(info.PartUri, out length)) {
            return new OfficeEmbeddedPayloadInfo(info.Id, info.Kind, info.OwnerPartUri, info.RelationshipId, info.PartUri,
                info.ContentType, info.SuggestedFileName, length, hash);
        }

        using Stream stream = OpenPackagePayloadStream(info.PartUri, default);
        return ReadPayloadContent(info, stream, includeSha256);
    }

    private static OfficeEmbeddedPayloadInfo ReadPayloadContent(OfficeEmbeddedPayloadInfo info, Stream stream, bool includeSha256) {
        using IncrementalHash? sha = includeSha256 ? IncrementalHash.CreateHash(HashAlgorithmName.SHA256) : null;
        long length = 0;
        byte[] buffer = ArrayPool<byte>.Shared.Rent(81920);
        try {
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) {
                length = checked(length + read);
                sha?.AppendData(buffer, 0, read);
            }
        } finally {
            ArrayPool<byte>.Shared.Return(buffer);
        }
        string? hash = sha == null ? null : BitConverter.ToString(sha.GetHashAndReset()).Replace("-", string.Empty).ToLowerInvariant();
        return new OfficeEmbeddedPayloadInfo(info.Id, info.Kind, info.OwnerPartUri, info.RelationshipId, info.PartUri,
            info.ContentType, info.SuggestedFileName, length, hash);
    }
}
