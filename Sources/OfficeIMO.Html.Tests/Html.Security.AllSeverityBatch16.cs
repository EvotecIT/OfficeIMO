using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml;
using Xunit;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeIMO.Tests;

public sealed class HtmlAllSeverityBatch16SecurityTests {
    [Fact]
    public void WordToHtmlDropsInvalidTableColorTokens() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
        cell.ShadingFillValue = "ffffff;background-image:url(https://tracker.invalid/pixel)";
        cell.Borders.LeftStyle = OfficeIMO.Word.WordBorderStyle.Single;
        cell.Borders.LeftSize = OfficeLength.Points(0.125);
        cell.Borders.LeftColorValue = "ffffff;position:fixed";

        string html = document.ToHtml();

        Assert.DoesNotContain("background-image", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("position:fixed", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("border-left:0.125pt solid black", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WordToHtmlQuotesDocumentControlledRunFonts() {
        const string hostileFont = "Arial;background-image:url(https://tracker.invalid/pixel)";
        using WordDocument document = WordDocument.Create();
        WordParagraph plain = document.AddParagraph("plain");
        plain.FontFamily = hostileFont;
        WordParagraph equationAdjacent = document.AddParagraph("before ");
        equationAdjacent.FontFamily = hostileFont;
        equationAdjacent.AddEquation("<m:oMath xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'><m:r><m:t>x</m:t></m:r></m:oMath>");

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeFontStyles = true });

        Assert.DoesNotContain(";background-image:url", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("font-family:", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WordToHtmlIgnoresMissingAndDuplicateStyleIds() {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, stylesXml => {
            Styles styles = stylesXml;
            styles.Append(
                new Style { Type = StyleValues.Paragraph, StyleId = "Collision" },
                new Style { Type = StyleValues.Paragraph, StyleId = "collision" },
                new Style { Type = StyleValues.Paragraph });
        });
        document.AddParagraph("styled").StyleId("Collision");

        Exception? exception = Record.Exception(() =>
            document.ToHtml(new WordHtmlExportOptions { IncludeParagraphClasses = true }));

        Assert.Null(exception);
    }

    [Fact]
    public void WordToHtmlKeepsDistinctParagraphsWithEqualPublicValues() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("same-content");
        document.AddParagraph("same-content");

        string html = document.ToHtml();

        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(html, ">same-content</p>").Count);
    }

    [Fact]
    public void WordToHtmlExpandsDeepTableCellWrappersWithoutRecursion() {
        // Each wrapper nests two elements; this is as deep as a part may nest (1,024 elements) under the cell.
        const int depth = 505;
        byte[] package;
        using (WordDocument created = WordDocument.Create()) {
            created.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "deep-table-cell";
            package = created.ToBytes();
        }
        // Written as text: building or copying a tree this deep with the SDK recurses once per level.
        var nested = new System.Text.StringBuilder();
        for (int index = 0; index < depth; index++) nested.Append("<w:sdt><w:sdtPr/><w:sdtContent>");
        nested.Append("<w:p><w:r><w:t>deep-table-cell</w:t></w:r></w:p>");
        for (int index = 0; index < depth; index++) nested.Append("</w:sdtContent></w:sdt>");
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            int text = xml.IndexOf("deep-table-cell", StringComparison.Ordinal);
            int start = xml.LastIndexOf("<w:p>", text, StringComparison.Ordinal) is int plain and >= 0
                && plain > xml.LastIndexOf("<w:p ", text, StringComparison.Ordinal)
                ? plain : xml.LastIndexOf("<w:p ", text, StringComparison.Ordinal);
            int end = xml.IndexOf("</w:p>", text, StringComparison.Ordinal) + "</w:p>".Length;
            xml = xml.Substring(0, start) + nested + xml.Substring(end);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        stream.Position = 0;
        using WordDocument document = WordDocument.Load(stream);

        string html = document.ToHtml(new WordHtmlExportOptions {
            MaxDocumentElements = 100_000
        });

        Assert.Contains("deep-table-cell", html, StringComparison.Ordinal);
    }

    [Fact]
    public void WordToHtmlRejectsDeepOmmlBeforeRecursiveProjection() {
        // Stay below the Open XML SDK's own recursive parent-context limit while remaining
        // well above the converter contract exercised below.
        const int depth = 256;
        using WordDocument document = WordDocument.Create();
        var equation = new M.OfficeMath();
        OpenXmlCompositeElement parent = equation;
        for (int index = 0; index < depth; index++) {
            var numerator = new M.Numerator();
            parent.Append(new M.Fraction(
                numerator,
                new M.Denominator(new M.Run(new M.Text("1")))));
            parent = numerator;
        }
        parent.Append(new M.Run(new M.Text("x")));
        document.AddParagraph().Edit(xml => xml.Append(equation));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                MaxDocumentElements = 100_000,
                MaxEquationNestingDepth = 64
            }));

        Assert.Equal("word-equation-depth-limit-exceeded", exception.Code);
        Assert.Equal("MaxEquationNestingDepth", exception.LimitName);
    }
}
