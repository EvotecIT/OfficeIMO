using OfficeIMO.Core.Internal;

namespace OfficeIMO.AsciiDoc;

/// <summary>
/// Parsed AsciiDoc document with a lossless syntax tree and typed editable top-level blocks.
/// </summary>
public sealed partial class AsciiDocDocument {
    private readonly IReadOnlyList<AsciiDocBlock> _blocks;
    private readonly List<AsciiDocBlock> _editableBlocks;
    private bool _structureWasModified;
    private readonly IReadOnlyList<AsciiDocDiagnostic> _diagnostics;

    internal AsciiDocDocument(
        AsciiDocSourceText source,
        AsciiDocSyntaxTree syntaxTree,
        IReadOnlyList<AsciiDocBlock> blocks,
        IReadOnlyList<AsciiDocDiagnostic> diagnostics,
        AsciiDocDocumentProfile profile) {
        Source = source;
        SyntaxTree = syntaxTree;
        _editableBlocks = blocks.ToList();
        _blocks = _editableBlocks.AsReadOnly();
        _diagnostics = diagnostics;
        Profile = profile;
    }

    /// <summary>Original source text and line mapping.</summary>
    public AsciiDocSourceText Source { get; }

    /// <summary>Lossless syntax tree.</summary>
    public AsciiDocSyntaxTree SyntaxTree { get; }

    /// <summary>Selected bounded document profile.</summary>
    public AsciiDocDocumentProfile Profile { get; }

    /// <summary>Typed top-level source blocks, including trivia and comments.</summary>
    public IReadOnlyList<AsciiDocBlock> Blocks => _blocks;

    /// <summary>Parser and recovery diagnostics.</summary>
    public IReadOnlyList<AsciiDocDiagnostic> Diagnostics => _diagnostics;

    /// <summary>True when the parser reported an error diagnostic and recovered.</summary>
    public bool HasErrors => _diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    /// <summary>True when any editable block or list item has changed.</summary>
    public bool IsModified => _structureWasModified || Blocks.Any(static block => block.IsModified);

    internal bool IsStructureModified => _structureWasModified;

    /// <summary>Parses an AsciiDoc string into the typed document model. Recovery diagnostics are on <see cref="Diagnostics"/>.</summary>
    /// <param name="text">AsciiDoc source text.</param>
    /// <param name="options">Parser settings and limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels parsing.</param>
    public static AsciiDocDocument Parse(string text, AsciiDocLoadOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => AsciiDocParser.Parse(text, options, cancellationToken),
            (document, elapsed) => CreateReadReport(document, "AsciiDoc", elapsed), static _ => { });

    /// <summary>
    /// Loads an AsciiDoc file with its lossless syntax and recovery diagnostics, using <see cref="AsciiDocLoadOptions.Encoding"/> or
    /// Unicode BOM detection with a UTF-8 default. Retains decoded characters and line endings, not original encoding or BOM bytes.
    /// </summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Parser settings, limits and encoding, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static AsciiDocDocument Load(string path, AsciiDocLoadOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            cancellationToken.ThrowIfCancellationRequested();
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            AsciiDocDocument document = LoadCore(stream, options, cancellationToken);
            document.FilePath = Path.GetFullPath(path);
            return document;
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    private static OfficeConversionReport CreateReadReport(AsciiDocDocument document, string source, TimeSpan elapsed) =>
        new OfficeConversionReport(source, "AsciiDoc", itemsWritten: document.Blocks.Count, elapsed: elapsed,
            diagnostics: document.Diagnostics.Select(static diagnostic => new OfficeDiagnostic(diagnostic.Code,
                diagnostic.Severity switch {
                    OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                    OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                    _ => OfficeDiagnosticSeverity.Information
                }, diagnostic.Message, format: "AsciiDoc")));

    /// <summary>Enumerates blocks of a requested semantic type.</summary>
    public IEnumerable<TBlock> BlocksOfType<TBlock>() where TBlock : AsciiDocBlock => Blocks.OfType<TBlock>();

    /// <summary>Builds the effective document attribute set in source order.</summary>
    public AsciiDocDocumentAttributes GetAttributes(IReadOnlyDictionary<string, string>? initialValues = null) {
        AsciiDocDocumentAttributes attributes = AsciiDocDocumentAttributes.Create(initialValues);
        foreach (AsciiDocAttributeEntry entry in GetAttributeEntries()) {
            attributes = attributes.Apply(entry);
        }
        return attributes;
    }

    /// <summary>Enumerates source blocks with immutable attribute snapshots in document order.</summary>
    public IEnumerable<AsciiDocBlockContext> GetBlockContexts(IReadOnlyDictionary<string, string>? initialValues = null, bool expandAssignmentValues = true) {
        return GetBlockContexts(initialValues, expandAssignmentValues, 64, default);
    }

    /// <summary>Enumerates attribute snapshots with bounded compound traversal and cooperative cancellation.</summary>
    public IEnumerable<AsciiDocBlockContext> GetBlockContexts(IReadOnlyDictionary<string, string>? initialValues, bool expandAssignmentValues, int maxNestingDepth, System.Threading.CancellationToken cancellationToken = default) {
        return EnumerateBlockContexts(AsciiDocDocumentAttributes.Create(initialValues), expandAssignmentValues, maxNestingDepth, cancellationToken);
    }

    // Each enumeration has its own expansion budget, and the snapshots it hands out carry none.
    private IEnumerable<AsciiDocBlockContext> EnumerateBlockContexts(AsciiDocDocumentAttributes attributes,
        bool expandAssignmentValues, int maxNestingDepth, System.Threading.CancellationToken cancellationToken) {
        foreach (AsciiDocBlockContext context in GetBlockContextsFromSnapshot(attributes.WithExpansionBudget(), expandAssignmentValues, maxNestingDepth, cancellationToken))
            yield return new AsciiDocBlockContext(context.Block, context.Attributes.WithBudget(null));
    }

    internal IEnumerable<AsciiDocBlockContext> GetBlockContextsFromSnapshot(AsciiDocDocumentAttributes attributes,
        bool expandAssignmentValues, int maximumNestingDepth, System.Threading.CancellationToken cancellationToken = default) {
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumNestingDepth, 1);
        foreach (AsciiDocBlock block in Blocks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (block is AsciiDocAttributeEntry entry) attributes = attributes.Apply(entry, expandAssignmentValues);
            yield return new AsciiDocBlockContext(block, attributes);
            if (block is AsciiDocDelimitedBlock compound && compound.GetBody(cancellationToken) is AsciiDocDocument body) {
                if (maximumNestingDepth == 1) throw AsciiDocDocument.Limit("MaxNestingDepth", null, "AsciiDoc attribute traversal exceeds MaxNestingDepth.");
                foreach (AsciiDocAttributeEntry child in body.GetAttributeEntries(maximumNestingDepth - 1, cancellationToken)) attributes = attributes.Apply(child, expandAssignmentValues);
            }
        }
    }

    /// <summary>Enumerates attribute entries in source order, including compound bodies, with a bounded traversal depth.</summary>
    public IEnumerable<AsciiDocAttributeEntry> GetAttributeEntries(int maxNestingDepth = 64, System.Threading.CancellationToken cancellationToken = default) {
        ArgumentOutOfRangeException.ThrowIfLessThan(maxNestingDepth, 1);
        return EnumerateAttributeEntries(this, maxNestingDepth, 0, cancellationToken);
    }

    private static IEnumerable<AsciiDocAttributeEntry> EnumerateAttributeEntries(AsciiDocDocument document, int maximumDepth, int depth, System.Threading.CancellationToken token) {
        if (depth >= maximumDepth) throw AsciiDocDocument.Limit("MaxNestingDepth", null, "AsciiDoc attribute traversal exceeds MaxNestingDepth.");
        foreach (AsciiDocBlock block in document.Blocks) {
            token.ThrowIfCancellationRequested();
            if (block is AsciiDocAttributeEntry entry) yield return entry;
            if (block is AsciiDocDelimitedBlock compound && compound.GetBody(token) is AsciiDocDocument body)
                foreach (AsciiDocAttributeEntry child in EnumerateAttributeEntries(body, maximumDepth, depth + 1, token)) yield return child;
        }
    }

    /// <summary>Writes this document as AsciiDoc text, in preserve mode unless <see cref="AsciiDocSaveOptions.Mode"/> says otherwise.</summary>
    /// <param name="options">Writer settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write before it starts.</param>
    public string ToAsciiDoc(AsciiDocSaveOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        AsciiDocSaveOptions effective = AsciiDocSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Complete(options, "AsciiDoc", () => WriteText(effective));
    }

    private string WriteText(AsciiDocSaveOptions options) =>
        OfficeOutputBytes.Check(AsciiDocWriter.Write(this, options), options.EffectiveEncoding, options);
}
