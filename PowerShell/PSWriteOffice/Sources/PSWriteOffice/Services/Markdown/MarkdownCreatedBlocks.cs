using System.Management.Automation;
using System.Runtime.CompilerServices;
using OfficeIMO.Markdown;

namespace PSWriteOffice.Services.Markdown;

/// <summary>Finds the top-level blocks a Markdown Add- command created, for -PassThru.</summary>
internal sealed class MarkdownCreatedBlocks {
    private readonly HashSet<IMarkdownBlock> _before;

    private MarkdownCreatedBlocks(MarkdownDocument document) {
        _before = new HashSet<IMarkdownBlock>(document.Blocks, ReferenceComparer.Instance);
    }

    /// <summary>Records the document's blocks before a change, or returns null when -PassThru is not requested.</summary>
    internal static MarkdownCreatedBlocks? Track(MarkdownDocument document, bool passThru) =>
        passThru ? new MarkdownCreatedBlocks(document) : null;

    /// <summary>Writes every top-level block the change added, in document order.</summary>
    internal void Write(Cmdlet cmdlet, MarkdownDocument document) {
        foreach (IMarkdownBlock block in document.Blocks) {
            if (!_before.Contains(block)) cmdlet.WriteObject(block);
        }
    }

    private sealed class ReferenceComparer : IEqualityComparer<IMarkdownBlock> {
        internal static readonly ReferenceComparer Instance = new();
        public bool Equals(IMarkdownBlock? x, IMarkdownBlock? y) => ReferenceEquals(x, y);
        public int GetHashCode(IMarkdownBlock obj) => RuntimeHelpers.GetHashCode(obj);
    }
}
