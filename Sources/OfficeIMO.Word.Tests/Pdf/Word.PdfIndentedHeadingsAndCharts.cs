using OfficeIMO.Word;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_IndentedHeadingLinesUpWithIndentedBody() {
        using WordDocument document = WordDocument.Create();
        var heading = document.AddParagraph("Headline");
        heading.Style = WordParagraphStyles.Heading1;
        heading.IndentationBefore = OfficeLength.Points((720) / 20d);
        var body = document.AddParagraph("Bodytext");
        body.IndentationBefore = OfficeLength.Points((720) / 20d);

        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double headingLeft = words.First(word => word.Text == "Headline").BoundingBox.Left;
        double bodyLeft = words.First(word => word.Text == "Bodytext").BoundingBox.Left;
        Assert.InRange(headingLeft - bodyLeft, -2D, 2D);
    }

    [Fact]
    public void SaveAsPdf_DirectStartIndentOverridesTheStyleStartIndent() {
        byte[] package;
        using (var stream = new MemoryStream()) {
            using (WordDocument created = WordDocument.Create(stream)) created.Save();
            package = stream.ToArray();
        }
        package = PackageEntries.RewriteAll(package, (name, xml) => name switch {
            "word/styles.xml" => xml.Replace("</w:styles>",
                "<w:style w:type=\"paragraph\" w:styleId=\"Wide\"><w:name w:val=\"Wide\"/><w:pPr><w:ind w:start=\"720\"/></w:pPr></w:style></w:styles>"),
            "word/document.xml" => xml.Replace("<w:body>", "<w:body>" +
                "<w:p><w:r><w:t>Margin</w:t></w:r></w:p>" +
                "<w:p><w:pPr><w:pStyle w:val=\"Wide\"/></w:pPr><w:r><w:t>Styled</w:t></w:r></w:p>" +
                "<w:p><w:pPr><w:pStyle w:val=\"Wide\"/><w:ind w:start=\"0\"/></w:pPr><w:r><w:t>Reset</w:t></w:r></w:p>"),
            _ => null
        });

        using WordDocument document = WordDocument.Load(new MemoryStream(package));
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double margin = words.First(word => word.Text == "Margin").BoundingBox.Left;
        Assert.InRange(words.First(word => word.Text == "Styled").BoundingBox.Left - margin, 34D, 38D);
        Assert.InRange(words.First(word => word.Text == "Reset").BoundingBox.Left - margin, -1D, 1D);
    }
}
