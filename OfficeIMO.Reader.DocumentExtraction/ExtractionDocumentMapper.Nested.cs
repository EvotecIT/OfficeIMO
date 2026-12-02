using System.Globalization;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.Documents;

namespace OfficeIMO.Reader.DocumentExtraction;

internal sealed partial class ExtractionDocumentMapper {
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

    private static HashSet<string> CollectNestedPaths(OfficeDocumentReadResult root, string? memberPath, CancellationToken token) {
        var paths = new HashSet<string>(StringComparer.Ordinal);
        if (root.NestedDocuments.Count == 0) return paths;

        var ancestors = new HashSet<OfficeDocumentReadResult>(ReferenceEqualityComparer.Instance) { root };
        var pending = new Stack<NestedScope>();
        pending.Push(new NestedScope(root, memberPath, null, string.Empty));
        while (pending.TryPeek(out NestedScope? scope)) {
            token.ThrowIfCancellationRequested();
            if (scope.NextMember == scope.Document.NestedDocuments.Count) {
                pending.Pop();
                ancestors.Remove(scope.Document);
                continue;
            }

            OfficeDocumentNestedResult nested = scope.Document.NestedDocuments[scope.NextMember++];
            string? path = RebasePath(nested.Path, scope.Document.Source.Path, scope.MemberPath);
            if (!string.IsNullOrEmpty(path)) paths.Add(path);
            if (ancestors.Add(nested.Document)) {
                pending.Push(new NestedScope(nested.Document, path, null, string.Empty));
            }
        }
        return paths;
    }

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
