namespace OfficeIMO.Latex.Tests;

public sealed class LatexTokenizerTests {
    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    [InlineData("\r")]
    public void DenseInlineVerbatimStopsAtEachDelimiterBeforeTheLineEnding(string ending) {
        string repeated = string.Concat(Enumerable.Repeat("\\verb|x%{}| \\verb*+y+ ", 32));
        string source = repeated + "\\verb!unfinished" + ending + "\\section{Next}";
        IReadOnlyList<LatexToken> tokens = LatexTokenizer.Tokenize(source);
        Assert.Equal(source, string.Concat(tokens.Select(static token => token.Text)));
        LatexToken[] opaque = tokens.Where(static token => token.Kind == LatexTokenKind.Verbatim).ToArray();
        Assert.Equal(65, opaque.Length);
        Assert.All(opaque.Take(64), static token => Assert.True(token.IsTerminated));
        Assert.Equal("\\verb!unfinished", opaque[64].Text);
        Assert.False(opaque[64].IsTerminated);
        Assert.Contains(tokens, static token => token.Kind == LatexTokenKind.Command && token.Value == "section");
    }

    [Fact]
    public void Tokenizer_CoversCommandsCommentsEscapesMathAndMixedLineEndingsExactly() {
        const string source = "\\section{A} % comment\r\nText \\% $x_1$ $$y^2$$\r";

        IReadOnlyList<LatexToken> tokens = LatexTokenizer.Tokenize(source);

        Assert.Equal(source, string.Concat(tokens.Select(static token => token.Text)));
        Assert.Contains(tokens, token => token.Kind == LatexTokenKind.Command && token.Value == "section");
        Assert.Contains(tokens, token => token.Kind == LatexTokenKind.Command && token.Value == "%");
        Assert.Contains(tokens, token => token.Kind == LatexTokenKind.Comment && token.Text == "% comment");
        Assert.Equal(4, tokens.Count(token => token.Kind == LatexTokenKind.MathShift));
        Assert.Contains(tokens, token => token.Kind == LatexTokenKind.Subscript);
        Assert.Contains(tokens, token => token.Kind == LatexTokenKind.Superscript);
        Assert.Equal(new[] { "\r\n", "\r" }, tokens.Where(token => token.Kind == LatexTokenKind.LineEnding).Select(token => token.Text));
    }

    [Fact]
    public void TokenLimit_IsEnforcedWithoutPartialResult() {
        var options = new LatexLoadOptions { MaxTokenCount = 2 };

        Assert.Throws<OfficeLimitExceededException>(() => LatexTokenizer.Tokenize("a b c", options));
    }

    [Fact]
    public void Tokenizer_TreatsInlineAndEnvironmentVerbatimAsOpaqueSource() {
        const string source = "\\verb|\\section{Fake}|\\begin{verbatim}\\section{AlsoFake}\\end{verbatim}";

        IReadOnlyList<LatexToken> tokens = LatexTokenizer.Tokenize(source);

        Assert.Equal(source, string.Concat(tokens.Select(static token => token.Text)));
        Assert.Equal(2, tokens.Count);
        Assert.All(tokens, static token => Assert.Equal(LatexTokenKind.Verbatim, token.Kind));
        Assert.All(tokens, static token => Assert.True(token.IsTerminated));
    }

    [Theory]
    [InlineData("\\begin {verbatim}\\section{Fake}\\end {verbatim}")]
    [InlineData("\\begin% opening\n{verbatim}\\section{Fake}\\end% closing\n{verbatim}")]
    public void Tokenizer_AllowsTexTriviaAroundOpaqueEnvironmentNames(string source) {
        LatexToken token = Assert.Single(LatexTokenizer.Tokenize(source));

        Assert.Equal(source, token.Text);
        Assert.Equal(LatexTokenKind.Verbatim, token.Kind);
        Assert.Equal("verbatim", token.Value);
        Assert.True(token.IsTerminated);
    }

    [Fact]
    public void UnterminatedInlineVerbStopsAtTheCurrentLine() {
        const string source = "\\verb|abc\n\\section{Next}|";

        IReadOnlyList<LatexToken> tokens = LatexTokenizer.Tokenize(source);

        Assert.Equal(source, string.Concat(tokens.Select(static token => token.Text)));
        LatexToken verb = tokens[0];
        Assert.Equal(LatexTokenKind.Verbatim, verb.Kind);
        Assert.Equal("\\verb|abc", verb.Text);
        Assert.False(verb.IsTerminated);
        Assert.Contains(tokens, token => token.Kind == LatexTokenKind.Command && token.Value == "section");
    }
}
