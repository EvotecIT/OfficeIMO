using OfficeIMO.Core.Internal;

namespace OfficeIMO.Latex;

/// <summary>Parsed LaTeX document with lossless syntax and bounded profile semantics.</summary>
public sealed partial class LatexDocument {
    private readonly LatexTokenCollection _tokens;
    private readonly IReadOnlyList<LatexDiagnostic> _diagnostics;
    private readonly IReadOnlyList<LatexCommand> _commands;
    private readonly IReadOnlyList<LatexEnvironment> _environments;
    private readonly IReadOnlyList<LatexMath> _math;
    private readonly IReadOnlyList<LatexHeading> _headings;
    private readonly IReadOnlyList<LatexParagraph> _paragraphs;
    private readonly IReadOnlyList<LatexList> _lists;
    private readonly IReadOnlyList<LatexFigure> _figures;
    private readonly IReadOnlyList<LatexTable> _tables;
    private readonly IReadOnlyList<LatexCitation> _citations;
    private readonly IReadOnlyList<LatexReference> _references;
    private readonly IReadOnlyList<LatexLabel> _labels;
    private readonly IReadOnlyList<LatexTheorem> _theorems;
    private readonly IReadOnlyList<LatexFootnote> _footnotes;
    private readonly IReadOnlyList<LatexMacroDefinition> _macroDefinitions;
    private readonly LatexLoadOptions _options;

    internal LatexDocument(
        LatexSourceText source,
        LatexSyntaxTree syntaxTree,
        LatexTokenCollection tokens,
        IReadOnlyList<LatexDiagnostic> diagnostics,
        LatexLoadOptions options,
        CancellationToken cancellationToken) {
        Source = source;
        SyntaxTree = syntaxTree;
        _tokens = tokens;
        _diagnostics = diagnostics;
        Profile = options.Profile;
        _options = options;

        LatexSemanticModel model = LatexSemanticBuilder.Build(source, syntaxTree, options.Profile, cancellationToken);
        _commands = model.Commands;
        _environments = model.Environments;
        _math = model.Math;
        _headings = model.Headings;
        _paragraphs = model.Paragraphs;
        _lists = model.Lists;
        _figures = model.Figures;
        _tables = model.Tables;
        _citations = model.Citations;
        _references = model.References;
        _labels = model.Labels;
        _theorems = model.Theorems;
        _footnotes = model.Footnotes;
        _macroDefinitions = model.MacroDefinitions;
        DocumentClassCommand = Commands.FirstOrDefault(static command => string.Equals(command.Name, "documentclass", StringComparison.Ordinal) && LatexSemanticBuilder.IsActiveSyntax(command.Syntax));
        Body = Environments.FirstOrDefault(static environment => string.Equals(environment.Name, "document", StringComparison.Ordinal) && LatexSemanticBuilder.IsActiveSyntax(environment.Syntax));
    }

    /// <summary>Original decoded source.</summary>
    public LatexSourceText Source { get; }
    /// <summary>Lossless syntax tree.</summary>
    public LatexSyntaxTree SyntaxTree { get; }
    /// <summary>Selected bounded profile.</summary>
    public LatexDocumentProfile Profile { get; }
    /// <summary>All exact tokens.</summary>
    public IReadOnlyList<LatexToken> Tokens => _tokens;
    internal IReadOnlyList<LatexTokenView> TokenViews => _tokens.Views;
    /// <summary>Parser and recovery diagnostics.</summary>
    public IReadOnlyList<LatexDiagnostic> Diagnostics => _diagnostics;
    /// <summary>Commands including unknown commands.</summary>
    public IReadOnlyList<LatexCommand> Commands => _commands;
    /// <summary>Nested environments.</summary>
    public IReadOnlyList<LatexEnvironment> Environments => _environments;
    /// <summary>Inline and display math regions.</summary>
    public IReadOnlyList<LatexMath> Math => _math;
    /// <summary>Part/chapter/section headings.</summary>
    public IReadOnlyList<LatexHeading> Headings => _headings;
    /// <summary>Paragraph source regions in the document body.</summary>
    public IReadOnlyList<LatexParagraph> Paragraphs => _paragraphs;
    /// <summary>Itemize, enumerate, and description lists.</summary>
    public IReadOnlyList<LatexList> Lists => _lists;
    /// <summary>Figure environments and included graphics.</summary>
    public IReadOnlyList<LatexFigure> Figures => _figures;
    /// <summary>Tabular environments.</summary>
    public IReadOnlyList<LatexTable> Tables => _tables;
    /// <summary>Citation commands.</summary>
    public IReadOnlyList<LatexCitation> Citations => _citations;
    /// <summary>Cross-reference commands.</summary>
    public IReadOnlyList<LatexReference> References => _references;
    /// <summary>Label declarations.</summary>
    public IReadOnlyList<LatexLabel> Labels => _labels;
    /// <summary>Theorem-like environments.</summary>
    public IReadOnlyList<LatexTheorem> Theorems => _theorems;
    /// <summary>Source-backed footnote commands with editable bodies and optional explicit marks, in source order.</summary>
    public IReadOnlyList<LatexFootnote> Footnotes => _footnotes;
    /// <summary>Document-local new/renew/provide command definitions.</summary>
    public IReadOnlyList<LatexMacroDefinition> MacroDefinitions => _macroDefinitions;
    /// <summary>Document class command, when present.</summary>
    public LatexCommand? DocumentClassCommand { get; }
    /// <summary>Main document environment, when present.</summary>
    public LatexEnvironment? Body { get; }
    /// <summary>Document class name.</summary>
    public string? DocumentClassName => DocumentClassCommand?.GetRequiredArgument(0)?.Content;
    /// <summary>True for article, report, or book documents with a document environment.</summary>
    public bool IsRecognizedProfile => Profile == LatexDocumentProfile.OfficeIMO && Body != null &&
        (string.Equals(DocumentClassName, "article", StringComparison.Ordinal) ||
         string.Equals(DocumentClassName, "report", StringComparison.Ordinal) ||
         string.Equals(DocumentClassName, "book", StringComparison.Ordinal));
    /// <summary>True when an editable semantic region changed.</summary>
    public bool IsModified => GetSourceEdits().Any(static edit => edit.IsModified);

    // Rebind semantics once at the conversion boundary after validated source edits.
    internal LatexDocument GetCurrentView(CancellationToken cancellationToken = default) =>
        IsModified ? LatexParser.Parse(ToLatex(), _options, cancellationToken) : this;

    /// <summary>Parses LaTeX source into the typed document model without executing it. Recovery diagnostics are on <see cref="Diagnostics"/>.</summary>
    /// <param name="source">LaTeX source text.</param>
    /// <param name="options">Parser settings and limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels parsing.</param>
    public static LatexDocument Parse(string source, LatexLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => LatexParser.Parse(source, options, cancellationToken),
            (document, elapsed) => CreateReadReport(document, "LaTeX", elapsed), static _ => { });

    /// <summary>Loads a LaTeX file, decoding it with <see cref="LatexLoadOptions.Encoding"/> or Unicode BOM detection with a UTF-8 default.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Parser settings, limits and encoding, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static LatexDocument Load(string path, LatexLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            LatexDocument document = LoadCore(stream, options, cancellationToken);
            document.FilePath = Path.GetFullPath(path);
            return document;
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    /// <summary>True when the parser reported an error diagnostic and recovered.</summary>
    public bool HasErrors => _diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    private static OfficeConversionReport CreateReadReport(LatexDocument document, string source, TimeSpan elapsed) =>
        new OfficeConversionReport(source, "LaTeX", itemsWritten: document.Paragraphs.Count + document.Headings.Count, elapsed: elapsed,
            diagnostics: document.Diagnostics.Select(static diagnostic => new OfficeDiagnostic(diagnostic.Code,
                diagnostic.Severity switch {
                    OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                    OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                    _ => OfficeDiagnosticSeverity.Information
                }, diagnostic.Message, format: "LaTeX")));

    /// <summary>Writes the document as LaTeX text, in preserve mode unless <see cref="LatexSaveOptions.Mode"/> says otherwise.</summary>
    /// <param name="options">Writer settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write before it starts.</param>
    public string ToLatex(LatexSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        LatexSaveOptions effective = LatexSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Complete(options, "LaTeX", () => WriteText(effective));
    }

    private string WriteText(LatexSaveOptions options) =>
        OfficeOutputBytes.Check(LatexWriter.Write(this, options), options.EffectiveEncoding, options);

    /// <summary>Explicitly expands structurally safe simple definitions when enabled by parse options.</summary>
    public LatexMacroExpansionResult ExpandSimpleMacros(string value) {
        if (_options.MacroExpansion != LatexMacroExpansion.SafeSimpleDefinitions) {
            throw new InvalidOperationException("Safe simple macro expansion was not enabled in LatexLoadOptions.");
        }
        return LatexSimpleMacroExpander.Expand(value, GetCurrentView().MacroDefinitions, _options.MaxExpansionDepth,
            _options.MaxExpansionLength, _options.MaxExpansionInputLength,
            _options.MaxExpansionTokenCount, _options.VerbatimEnvironmentNames);
    }

    internal IEnumerable<ILatexSourceEdit> GetSourceEdits() {
        foreach (LatexCommand command in Commands) {
            for (int index = 0; index < command.Arguments.Count; index++) yield return command.Arguments[index];
        }
        foreach (LatexEnvironment environment in Environments) yield return environment;
        foreach (LatexMath math in Math.Where(static math => math.Environment == null)) yield return math;
        foreach (LatexParagraph paragraph in Paragraphs) yield return paragraph;
        foreach (LatexList list in Lists) {
            foreach (LatexListItem item in list.Items) yield return item;
        }
        foreach (LatexTable table in Tables) {
            foreach (LatexTableCell cell in table.Rows.SelectMany(static row => row.Cells)) yield return cell;
        }
    }
}
