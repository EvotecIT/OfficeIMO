using System.Globalization;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.Documents;

namespace OfficeIMO.Reader.DocumentExtraction;

internal sealed partial class ExtractionDocumentMapper {
    private void AddNestedDocuments(string identifier) {
        if (_result.NestedDocuments.Count == 0) return;

        var ancestors = new HashSet<OfficeDocumentReadResult>(ReferenceEqualityComparer.Instance) { _result };
        var pending = new Stack<NestedScope>();
        pending.Push(new NestedScope(_result, null, "member:"));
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
            var mapper = new ExtractionDocumentMapper(nested.Document, identifier, _options, _cancellationToken,
                nested.Path, prefix);
            ExtractionDocument mapped = mapper.Build();

            var payload = new AIContent { RawRepresentation = nested.Document };
            AddProperty(payload, OfficeIMOExtractionPropertyNames.SourcePath, nested.Path);
            AddProperty(payload, OfficeIMOExtractionPropertyNames.MemberMetadata, mapped.Metadata);
            var section = new ExtractionDocumentSection(payload);
            foreach (ExtractionDocumentSection child in mapped.Sections) section.Elements.Add(child);
            foreach (ExtractionDocumentSourcePage frame in mapped.SourcePages) _document.SourcePages.Add(frame);
            if (scope.Section == null) _document.Sections.Add(section);
            else scope.Section.Elements.Add(section);
            pending.Push(new NestedScope(nested.Document, section, prefix));
        }
    }

    private static HashSet<string> CollectNestedPaths(OfficeDocumentReadResult root, CancellationToken token) {
        var paths = new HashSet<string>(StringComparer.Ordinal);
        if (root.NestedDocuments.Count == 0) return paths;

        var seen = new HashSet<OfficeDocumentReadResult>(ReferenceEqualityComparer.Instance) { root };
        var pending = new Stack<OfficeDocumentReadResult>();
        pending.Push(root);
        while (pending.TryPop(out OfficeDocumentReadResult? document)) {
            foreach (OfficeDocumentNestedResult nested in document.NestedDocuments) {
                token.ThrowIfCancellationRequested();
                if (!string.IsNullOrEmpty(nested.Path)) paths.Add(nested.Path);
                if (seen.Add(nested.Document)) pending.Push(nested.Document);
            }
        }
        return paths;
    }

    private bool IsNestedPath(string? path) => path != null && _nestedPaths.Contains(path);

    private sealed class NestedScope {
        internal NestedScope(OfficeDocumentReadResult document, ExtractionDocumentSection? section, string prefix) {
            Document = document;
            Section = section;
            Prefix = prefix;
        }

        internal OfficeDocumentReadResult Document { get; }
        internal ExtractionDocumentSection? Section { get; }
        internal string Prefix { get; }
        internal int NextMember { get; set; }
    }
}
