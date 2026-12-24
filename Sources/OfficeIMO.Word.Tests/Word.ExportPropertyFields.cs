using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    /// <summary>Values that are only in memory reach the export, which shows what saving would and leaves the document alone.</summary>
    [Theory]
    [InlineData("pdf")]
    [InlineData("html")]
    [InlineData("markdown")]
    [InlineData("chunks")]
    public void Export_ShowsPropertyFieldsAsTheSavedFileDoes(string format) {
        using WordDocument document = WordDocument.Create();
        document.Properties.Title = "Quarterly";
        document.CustomProperties.Set("Client", new OfficeCustomProperty("Contoso"));
        document.SetDocumentVariable("Region", "North");
        document.AddParagraph("Title: ").AddField(WordFieldType.Title);
        document.AddParagraph("Client: ").AddField(WordFieldType.DocProperty, parameters: ["Client"]);
        document.AddParagraph("Region: ").AddField(WordFieldType.DocVariable, parameters: ["Region"], advanced: true);
        document.AddParagraph("Subject: ").AddField(WordFieldType.Subject);
        string before = Describe(document);

        string text = Export(document, format);

        Assert.Contains("Quarterly", text);
        Assert.Contains("Contoso", text);
        Assert.Contains("North", text);
        Assert.Equal(before, Describe(document));
        using (WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()))) Assert.Equal(Export(saved, format), text);

        // A field filled by a save follows a later change too.
        document.Properties.Title = "Annual";
        Assert.Contains("Annual", Export(document, format));
        Assert.Contains("Quarterly", Describe(document));
    }

    private static string Describe(WordDocument document) =>
        string.Join("|", document.InspectFields().Select(field => field.ResultText + field.IsDirty));

    private static string Export(WordDocument document, string format) => format switch {
        "pdf" => string.Concat(PdfDocument.Load(document.ToPdf().ToBytes()).Pages.Select(page => page.ExtractText())),
        "html" => document.ToHtml(),
        "markdown" => document.ToMarkdown().ToMarkdown(),
        _ => string.Concat(document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown))
    };
}
