using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void HtmlExportElementLimitCountsTheStylesPart() {
        string path = Path.Combine(AppContext.BaseDirectory, "WordLayoutFixtures", "native-word-report.docx");
        byte[] package = File.ReadAllBytes(path);
        long styleElements;
        using (var input = new MemoryStream(package, writable: false))
        using (WordprocessingDocument raw = WordprocessingDocument.Open(input, false)) {
            using Stream styles = raw.MainDocumentPart!.StyleDefinitionsPart!.GetStream();
            styleElements = XDocument.Load(styles).Descendants().LongCount();
        }

        // The styles part alone exceeds this budget, so the limit trips while counting it, loaded or not.
        foreach (bool loadStylesFirst in new[] { false, true }) {
            using var input = new MemoryStream(package, writable: false);
            using WordDocument document = WordDocument.Load(input, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            if (loadStylesFirst) _ = WordPartXml.Styles(document);
            var exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ToHtml(new WordHtmlExportOptions { MaxDocumentElements = styleElements - 1 }));
            Assert.Equal("word-element-limit-exceeded", exception.Code);
            Assert.Equal("MaxDocumentElements", exception.LimitName);
            Assert.EndsWith("; Source=/word/styles.xml", exception.Detail, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void StylesOfANewDocumentFollowLibraryStylesAddedToIt() {
        using WordDocument document = WordDocument.Create();
        int before = document.Styles.Count;
        WordTableStyle added = Enum.GetValues(typeof(WordTableStyle)).Cast<WordTableStyle>()
            .First(style => style != WordTableStyle.OfficeIMOModern && !document.Styles.Contains(WordTableStyles.GetStyleId(style)));
        string styleId = WordTableStyles.GetStyleId(added);

        document.AddTable(2, 2, added);

        // When the process-wide cache of extended default catalogs admits the style, its definition is written into
        // the still-unloaded part and the catalog must read the part again. When the cache is full, the style is
        // appended to the loaded DOM instead. Either way the catalog sees it.
        Assert.True(document.Styles.Contains(styleId));
        Assert.True(document.Styles.Count > before);
    }

}
