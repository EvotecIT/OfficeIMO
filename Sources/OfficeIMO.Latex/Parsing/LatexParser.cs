namespace OfficeIMO.Latex;

/// <summary>Lossless, non-executing LaTeX parser.</summary>
internal static class LatexParser {
    /// <summary>Parses tokens, nested syntax, and the bounded OfficeIMO profile.</summary>
    public static LatexDocument Parse(
        string source,
        LatexLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        options = (options ?? new LatexLoadOptions()).Clone();
        options.OnReport = null;
        cancellationToken.ThrowIfCancellationRequested();
        LatexTokenizer.Validate(source, options);
        var sourceText = new LatexSourceText(source, cancellationToken);
        LatexTokenCollection tokens = LatexTokenizer.Tokenize(sourceText, options, cancellationToken);
        var diagnostics = new List<LatexDiagnostic>();
        var structural = new LatexStructuralParser(sourceText, tokens.Views, options, diagnostics, cancellationToken);
        LatexSyntaxTree syntaxTree = structural.Parse();
        if (!syntaxTree.IsLossless) {
            diagnostics.Add(new LatexDiagnostic(
                "LATEX900",
                OfficeDiagnosticSeverity.Error,
                "Parser did not retain contiguous complete source coverage.",
                syntaxTree.Root.Span));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return new LatexDocument(sourceText, syntaxTree, tokens, diagnostics, options, cancellationToken);
    }
}
