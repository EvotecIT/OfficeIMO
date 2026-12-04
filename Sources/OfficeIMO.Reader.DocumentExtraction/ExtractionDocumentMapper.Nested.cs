using System.Globalization;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.Documents;

namespace OfficeIMO.Reader.DocumentExtraction;

internal sealed partial class ExtractionDocumentMapper {
    private const string AttachmentSummaryKind = "email-attachment";

    private void AddNestedDocuments(string identifier) {
        if (_result.NestedDocuments.Count == 0) return;

        var ancestors = new HashSet<OfficeDocumentReadResult>(ReferenceEqualityComparer.Instance) { _result };
        var pending = new Stack<NestedScope>();
        pending.Push(new NestedScope(_result, _memberPath, null, "member:"));
        while (pending.TryPeek(out NestedScope? scope)) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (scope.NextMember == scope.Document.NestedDocuments.Count) {
                pending.Pop();
                ancestors.Remove(scope.Document);
                continue;
            }

            int memberIndex = scope.NextMember++;
            OfficeDocumentNestedResult nested = scope.Document.NestedDocuments[memberIndex];
            if (!ancestors.Add(nested.Document)) {
                throw new InvalidDataException("A nested Reader result contains a cycle.");
            }

            string prefix = scope.Prefix + memberIndex.ToString(CultureInfo.InvariantCulture) + "/";
            string? path = RebasePath(nested.Path, scope.Document.Source.Path, scope.MemberPath);
            var mapper = new ExtractionDocumentMapper(nested.Document, identifier, _options, _cancellationToken,
                path, prefix);
            ExtractionDocument mapped = mapper.Build();

            var payload = new AIContent { RawRepresentation = nested.Document };
            AddProperty(payload, OfficeIMOExtractionPropertyNames.SourcePath, path);
            AddProperty(payload, OfficeIMOExtractionPropertyNames.MemberMetadata, mapped.Metadata);
            var section = new ExtractionDocumentSection(payload);
            foreach (ExtractionDocumentSection child in mapped.Sections) section.Elements.Add(child);
            foreach (ExtractionDocumentSourcePage frame in mapped.SourcePages) _document.SourcePages.Add(frame);
            if (scope.Section == null) _document.Sections.Add(section);
            else scope.Section.Elements.Add(section);
            pending.Push(new NestedScope(nested.Document, path, section, prefix));
        }
    }

    private HashSet<string> CollectNestedPaths() {
        var paths = new HashSet<string>(StringComparer.Ordinal);
        if (_result.NestedDocuments.Count == 0) return paths;

        var ancestors = new HashSet<OfficeDocumentReadResult>(ReferenceEqualityComparer.Instance) { _result };
        var pending = new Stack<NestedScope>();
        pending.Push(new NestedScope(_result, _memberPath, null, string.Empty));
        while (pending.TryPeek(out NestedScope? scope)) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (scope.NextMember == scope.Document.NestedDocuments.Count) {
                pending.Pop();
                ancestors.Remove(scope.Document);
                continue;
            }

            OfficeDocumentNestedResult nested = scope.Document.NestedDocuments[scope.NextMember++];
            string? path = RebasePath(nested.Path, scope.Document.Source.Path, scope.MemberPath);
            if (!string.IsNullOrEmpty(path)) paths.Add(path);
            if (ancestors.Add(nested.Document)) {
                if (nested.Document.Kind == ReaderInputKind.Email) {
                    CollectAttachmentSummaries(nested.Document, path);
                    CollectNestedImages(nested.Document, path);
                }
                pending.Push(new NestedScope(nested.Document, path, null, string.Empty));
            }
        }
        return paths;
    }

    private void CollectAttachmentSummaries(OfficeDocumentReadResult document, string? memberPath) {
        foreach (OfficeDocumentContentItem item in document.EnumerateContent()) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (GetAttachmentSummary(item, document.Source.Path, memberPath) is AttachmentSummary summary &&
                ReaderNestedContent.IsDescendantPath(summary.Path, memberPath)) {
                _nestedAttachmentSummaries.Add(summary);
            }
        }
    }

    private void CollectNestedImages(OfficeDocumentReadResult document, string? memberPath) {
        foreach (OfficeDocumentAsset asset in document.Assets) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (IsImage(asset) && GetNestedImage(asset, document.Source.Path, memberPath) is NestedImage image &&
                ReaderNestedContent.IsDescendantPath(image.Path, memberPath)) {
                _nestedImages.Add(image);
            }
        }
    }

    private bool IsFlattenedNestedContent(OfficeDocumentContentItem item) {
        // The enclosing email's attachment summary can share the child's path without being part of that child.
        if (item.Block?.Kind == AttachmentSummaryKind) {
            return _nestedAttachmentSummaries.Count != 0 &&
                GetAttachmentSummary(item, _result.Source.Path, _memberPath) is AttachmentSummary summary &&
                _nestedAttachmentSummaries.Contains(summary);
        }
        return IsNestedPath(ItemLocation(item)?.Path);
    }

    private bool IsFlattenedNestedImage(OfficeDocumentAsset asset) =>
        _nestedImages.Count != 0 &&
        GetNestedImage(asset, _result.Source.Path, _memberPath) is NestedImage image &&
        _nestedImages.Contains(image);

    private static NestedImage? GetNestedImage(OfficeDocumentAsset asset, string? nativeRoot, string? memberPath) {
        if (string.IsNullOrWhiteSpace(asset.Id)) return null;
        string? path = RebasePath(asset.Location.Path, nativeRoot, memberPath);
        if (string.IsNullOrEmpty(path)) return null;
        string? sourceObject = RebasePath(asset.SourceObjectId, nativeRoot, memberPath);
        string? anchor = asset.Location.BlockAnchor;
        // An asset ID is local to one result. Require evidence that the two results share the same occurrence.
        if (string.IsNullOrWhiteSpace(sourceObject) && string.IsNullOrWhiteSpace(asset.PayloadHash) &&
            string.IsNullOrWhiteSpace(anchor)) return null;
        return new NestedImage(path, asset.Id, sourceObject, asset.PayloadHash, anchor);
    }

    private static AttachmentSummary? GetAttachmentSummary(OfficeDocumentContentItem item, string? nativeRoot, string? memberPath) {
        if (item.Block is not { Kind: AttachmentSummaryKind, Text: { Length: > 0 } text } ||
            ItemLocation(item) is not { Path: { Length: > 0 } path, BlockAnchor: { Length: > 0 } anchor }) return null;
        return new AttachmentSummary(RebasePath(path, nativeRoot, memberPath)!, anchor, text);
    }

    private readonly record struct AttachmentSummary(string Path, string Anchor, string Text);
    private readonly record struct NestedImage(string Path, string Id, string? SourceObject, string? PayloadHash, string? BlockAnchor);

    private bool IsNestedPath(string? path) =>
        RebasePath(path, _result.Source.Path, _memberPath) is string effectivePath && _nestedPaths.Contains(effectivePath);

    private static string? RebasePath(string? path, string? nativeRoot, string? memberPath) {
        // An attachment's Reader may emit paths rooted at its local filename. Match the parent's
        // flattened projection by replacing only that source root at a known container boundary.
        if (string.IsNullOrEmpty(memberPath) || string.IsNullOrEmpty(nativeRoot) ||
            string.Equals(path, memberPath, StringComparison.Ordinal) ||
            ReaderNestedContent.IsDescendantPath(path, memberPath)) return path;
        if (string.Equals(path, nativeRoot, StringComparison.Ordinal)) return memberPath;
        return ReaderNestedContent.IsDescendantPath(path, nativeRoot) ? memberPath + path![nativeRoot.Length..] : path;
    }

    private sealed class NestedScope {
        internal NestedScope(OfficeDocumentReadResult document, string? memberPath, ExtractionDocumentSection? section, string prefix) {
            Document = document;
            MemberPath = memberPath;
            Section = section;
            Prefix = prefix;
        }

        internal OfficeDocumentReadResult Document { get; }
        internal string? MemberPath { get; }
        internal ExtractionDocumentSection? Section { get; }
        internal string Prefix { get; }
        internal int NextMember { get; set; }
    }
}
