namespace OfficeIMO.Latex.Markdown.Tests;

public sealed class LatexMarkdownConversionTests {
    private const string Source =
        "\\documentclass{article}\n" +
        "\\title{Guide}\n\\author{Author}\n" +
        "\\begin{document}\n\\maketitle\n" +
        "\\section{Start}\\label{sec:start}\n" +
        "Text with \\textbf{bold}, \\ref{sec:start}, \\cite{key}, and $x^2$.\n\n" +
        "\\begin{itemize}\n\\item One\n\\item Two\n\\end{itemize}\n" +
        "\\begin{figure}\n\\includegraphics{plot.png}\n\\caption{Plot}\n\\label{fig:plot}\n\\end{figure}\n" +
        "\\begin{tabular}{ll}\nName & Value\\\\\nA & B\\\\\n\\end{tabular}\n" +
        "\\begin{theorem}[Result]Proof text.\\end{theorem}\n" +
        "\\begin{equation}E=mc^2\\end{equation}\n" +
        "\\end{document}\n";

    [Fact]
    public void TechnicalLatex_ConvertsToTypedMarkdownWithExplicitMathAndCitationLoss() {
        var result = LatexDocument.Parse(Source).ToMarkdown(null, out OfficeIMO.OfficeConversionReport conversionReport1);
        var resultReport = (LatexToMarkdownReport)conversionReport1;

        Assert.Equal("Guide", result.Blocks.OfType<HeadingBlock>().First().Text);
        Assert.Contains(result.Blocks.OfType<HeadingBlock>(), heading => heading.Text == "Start");
        ParagraphBlock paragraph = Assert.Single(result.Blocks.OfType<ParagraphBlock>(), block =>
            block.Inlines.Nodes.OfType<BoldSequenceInline>().Any());
        Assert.Contains(paragraph.Inlines.Nodes, node => node is LinkInline);
        Assert.Equal("x^2", Assert.Single(paragraph.Inlines.Nodes.OfType<MathInline>()).Source);
        Assert.Single(result.Blocks.OfType<UnorderedListBlock>());
        ImageBlock image = Assert.Single(result.Blocks.OfType<ImageBlock>());
        Assert.Equal("plot.png", image.Path);
        Assert.Equal("Plot", image.Caption);
        Assert.Single(result.Blocks.OfType<TableBlock>());
        Assert.Single(result.Blocks.OfType<CalloutBlock>());
        Assert.Single(result.Blocks.OfType<SemanticFencedBlock>());
        Assert.Contains(resultReport.Diagnostics, diagnostic => diagnostic.Code == "LATEXMD102");
        Assert.Equal(Source, LatexDocument.Parse(Source).ToLatex());
    }

    [Fact]
    public void LatexProjection_UsesExistingWordBridge() {
        var conversion = LatexDocument.Parse(Source).ToMarkdown(null);

        using var word = conversion.ToWord();
        string text = string.Join(" ", word.Paragraphs.Select(paragraph => paragraph.Text));

        Assert.Contains("Guide", text, StringComparison.Ordinal);
        Assert.Contains("Start", text, StringComparison.Ordinal);
        Assert.Contains("bold", text, StringComparison.Ordinal);
        Assert.True(word.Tables.Count > 0);
    }

    [Fact]
    public void DirectPdfAdapter_PreservesProjectionDiagnosticsAndProducesPdf() {
        OfficeConversionReport report = null!;
        using OfficeIMO.Pdf.PdfDocument pdf = LatexDocument.Parse(Source).ToPdf(new LatexPdfExportOptions { OnReport = r => report = r });
        byte[] bytes = pdf.ToBytes();

        Assert.True(bytes.Length > 100);
        Assert.Equal("%PDF-", Encoding.ASCII.GetString(bytes, 0, 5));
        // The projection finding reaches the final report once; the PDF stage does not repeat it.
        Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "LATEXMD102");
        Assert.True(report.HasLoss);
    }

    [Fact]
    public void RepresentativeMarkdown_GeneratesRecognizedLosslessLatexProfile() {
        const string markdown =
            "---\ntitle: Guide\nauthor: Author\n---\n\n" +
            "# Guide\n\n## Start\n\nParagraph with **bold** and [section](#start).\n\n" +
            "- One\n- Two\n\n" +
            "| Name | Value |\n| --- | --- |\n| A | B |\n\n" +
            "![Plot](plot.png)\n";
        MarkdownDocument document = MarkdownDocument.Parse(markdown);

        var result = document.ToLatex(null, out OfficeIMO.OfficeConversionReport conversionReport3);
        var resultReport = (MarkdownToLatexReport)conversionReport3;

        Assert.Contains("\\documentclass{article}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\usepackage{graphicx}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\usepackage{hyperref}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\title{Guide}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\section{Start}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\begin{itemize}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\begin{tabular}{ll}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\begin{figure}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.True(result.IsRecognizedProfile);
        Assert.Equal(resultReport.GeneratedSource, result.ToLatex());
        Assert.Single(result.Lists);
        Assert.Single(result.Tables);
        Assert.Single(result.Figures);
    }

    [Fact]
    public void StructuredMarkdownTableSpans_GenerateMulticolumnAndMultirow() {
        const string asciidocLikeMarkdown = "| H1 | H2 |\n| --- | --- |\n| A | B |\n| C | D |\n";
        TableBlock table = Assert.Single(MarkdownDocument.Parse(asciidocLikeMarkdown).Blocks.OfType<TableBlock>());
        TableCell cell = table.GetCell(0, 0)!;
        cell.ColumnSpan = 2;
        cell.RowSpan = 2;
        MarkdownDocument document = MarkdownDocument.Create();
        document.Add(table);

        var result = document.ToLatex(null, out OfficeIMO.OfficeConversionReport conversionReport4);
        var resultReport = (MarkdownToLatexReport)conversionReport4;

        Assert.Contains("\\usepackage{multirow}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\multicolumn{2}{l}{", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Contains("\\multirow{2}{*}{", resultReport.GeneratedSource, StringComparison.Ordinal);
    }

    [Fact]
    public void MergedTableCells_SurviveMarkdownAndLatex() {
        const string html = "<table><thead><tr><th rowspan='2'>Region</th><th colspan='2'>Units</th><th>All</th></tr><tr><th>2025</th><th>2026</th><th></th></tr></thead>" +
            "<tbody><tr><td rowspan='2'>North</td><td>1</td><td>2</td><td rowspan='3'>9</td></tr><tr><td>3</td><td>4</td></tr><tr><td colspan='3'>Total</td></tr></tbody></table>";
        MarkdownDocument source = OfficeIMO.Markdown.Html.HtmlMarkdownConverterExtensions.ToMarkdown(OfficeIMO.Html.HtmlConversionDocument.Parse(html));

        LatexDocument latex = source.ToLatex(null, out OfficeIMO.OfficeConversionReport written);

        Assert.False(written.HasLoss);
        string generated = latex.ToLatex().Replace("\r\n", "\n");
        Assert.Contains("\\begin{tabular}{llll}\n" +
            "\\textbf{Region} & \\multicolumn{2}{l}{\\textbf{Units}} & \\textbf{All} \\\\\n" +
            " & \\textbf{2025} & \\textbf{2026} &  \\\\\n\\hline\n" +
            "\\multirow{2}{*}{North} & 1 & 2 & \\multirow{3}{*}{9} \\\\\n" +
            " & 3 & 4 &  \\\\\n" +
            "\\multicolumn{3}{l}{Total} &  \\\\\n\\end{tabular}", generated, StringComparison.Ordinal);

        MarkdownDocument back = latex.ToMarkdown(null, out OfficeIMO.OfficeConversionReport read);
        Assert.DoesNotContain(read.Diagnostics, static finding => finding.Code is "LATEXMD109" or "LATEXMD216");
        Assert.Equal(((IMarkdownBlock)source.Blocks[0]).RenderHtml(),
            System.Text.RegularExpressions.Regex.Replace(((IMarkdownBlock)back.Blocks.OfType<TableBlock>().Single()).RenderHtml(), " (?:style|align|class)=\"[^\"]*\"|</?strong>", string.Empty));
    }

    [Fact]
    public void LatexTableRulesAndMergedCells_AreReadAsWritten() {
        const string source = "\\documentclass{article}\n\\usepackage{multirow,booktabs}\n\\begin{document}\n\\begin{tabular}{lcr}\n\\toprule\n" +
            "\\textbf{A} & \\textbf{B} & \\textbf{C} \\\\ \\midrule\n\\multirow{3}{*}{x} & \\multicolumn{2}{|c|}{\\emph{y}} \\\\ \\cline{2-3}\n & 1 & 2 \\\\\nz & 3 & 4 \\\\ \\bottomrule\n" +
            "\\end{tabular}\n\\end{document}\n";

        MarkdownDocument markdown = LatexDocument.Parse(source).ToMarkdown(null, out OfficeIMO.OfficeConversionReport report);

        TableBlock table = Assert.Single(markdown.Blocks.OfType<TableBlock>());
        Assert.Equal(new[] { "| A | B | C |", "| :--- | :---: | ---: |", "| x | *y* |  |", "|  | 1 | 2 |", "| z | 3 | 4 |" },
            markdown.ToMarkdown().Replace("\r\n", "\n").Replace("**", string.Empty).Trim().Split('\n').SkipWhile(static line => !line.StartsWith("|", StringComparison.Ordinal)));
        Assert.Equal(2, table.RowCells[0][1].ColumnSpan);
        // The cell can't cover "z", which has its own place in the column.
        Assert.Equal(2, table.RowCells[0][0].RowSpan);
        Assert.Single(report.Diagnostics, static finding => finding.Code == "LATEXMD216");
    }

    [Fact]
    public void LatexHeaderKeepsRowsThatMergedCellsCover() {
        const string source = "\\documentclass{article}\n\\begin{document}\n\\begin{tabular}{ll}\n\\textbf{A} & \\textbf{B} \\\\\n" +
            "\\multirow{2}{*}{\\textbf{C}} & \\multirow{2}{*}{\\textbf{D}} \\\\\n & \\\\\n\\hline\nx & \\multirow{2}{*}{y} \\\\\n\\end{tabular}\n\\end{document}\n";

        MarkdownDocument markdown = LatexDocument.Parse(source).ToMarkdown(null, out OfficeIMO.OfficeConversionReport report);

        TableBlock table = Assert.Single(markdown.Blocks.OfType<TableBlock>());
        string head = ((IMarkdownBlock)table).RenderHtml().Split(new[] { "</thead>" }, StringSplitOptions.None)[0];
        Assert.Equal(3, head.Split(new[] { "<tr>" }, StringSplitOptions.None).Length - 1);
        Assert.Equal(2, table.RowCells[0][0].RowSpan);
        // The last row has no row below it that its merged cell could cover.
        Assert.Equal(1, table.RowCells[2][1].RowSpan);
        Assert.Single(report.Diagnostics, static finding => finding.Code == "LATEXMD216");
    }

    [Theory]
    [InlineData("\\multicolumn{2}{c}{wide}", 0)]
    [InlineData("\\multicolumn{2}{|c|}{wide}", 1)]
    [InlineData("\\multicolumn{2}{p{3cm}}{wide}", 1)]
    [InlineData("\\multicolumn{2}{l}{\\multirow{2}{3cm}{wide}}", 1)]
    [InlineData("\\multicolumn{2}{l}{\\multirow[c]{2}{*}{wide}}", 0)]
    [InlineData("\\multicolumn{2}{l}{\\multirow{2}{*}[5pt]{wide}}", 1)]
    public void MergedCellFormatsThatMarkdownCannotHold_AreReported(string cell, int losses) {
        string source = "\\documentclass{article}\n\\begin{document}\n\\begin{tabular}{ll}\n\\textbf{A} & \\textbf{B} \\\\\n" + cell + " \\\\\n & \\\\\n\\end{tabular}\n\\end{document}\n";

        MarkdownDocument markdown = LatexDocument.Parse(source).ToMarkdown(null, out OfficeIMO.OfficeConversionReport report);

        Assert.Equal(2, markdown.Blocks.OfType<TableBlock>().Single().RowCells[0][0].ColumnSpan);
        Assert.Equal(losses, report.Diagnostics.Count(static finding => finding.Code == "LATEXMD215"));
    }

    [Fact]
    public void CommentsInACoveredCellAreNotContent() {
        const string source = "\\documentclass{article}\n\\begin{document}\n\\begin{tabular}{ll}\n\\textbf{A} & \\textbf{B} \\\\\n" +
            "% the merged cell\n\\multirow{2}{*}{x} % ends here\n & y \\\\\n% covered\n & z \\\\\n\\end{tabular}\n\\end{document}\n";

        TableBlock table = Assert.Single(LatexDocument.Parse(source).ToMarkdown(null).Blocks.OfType<TableBlock>());

        Assert.Equal(2, table.RowCells[0][0].RowSpan);
        Assert.Equal(new[] { "x", "y" }, table.Rows[0]);
        Assert.Equal(new[] { "z" }, table.Rows[1]);
    }

    [Fact]
    public void UnsupportedMarkdown_IsVisibleInVerbatimAndDiagnosed() {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHorizontalRule();

        var result = document.ToLatex(null, out OfficeIMO.OfficeConversionReport conversionReport5);
        var resultReport = (MarkdownToLatexReport)conversionReport5;

        Assert.Contains("\\begin{verbatim}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.Equal(LatexMarkdownConversionOutcome.SourceFallback, Assert.Single(resultReport.NativeDiagnostics).Outcome);
    }

    [Fact]
    public void MarkdownFootnoteReference_UsesDefinitionBodyAndDoesNotEmitDefinitionFallback() {
        MarkdownDocument document = MarkdownDocument.Parse("Text[^1].\n\n[^1]: real **text**\n");

        var result = document.ToLatex(null, out OfficeIMO.OfficeConversionReport conversionReport6);
        var resultReport = (MarkdownToLatexReport)conversionReport6;

        Assert.Contains("\\footnote{real \\textbf{text}}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.DoesNotContain("\\footnote{1}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.DoesNotContain("\\begin{verbatim}", resultReport.GeneratedSource, StringComparison.Ordinal);
        Assert.DoesNotContain(resultReport.NativeDiagnostics, diagnostic => diagnostic.Feature == nameof(FootnoteDefinitionBlock));
    }
}
