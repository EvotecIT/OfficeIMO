using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void DocumentTheme_ChangedColoursAndFontsReachEveryThemeReference() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            WordStyle accent = document.Styles.AddParagraphStyle("AccentHeading");
            accent.ThemeColor = WordThemeColor.Accent2;
            accent.ThemeFont = WordThemeFont.Major;
            WordParagraph styled = document.AddParagraph("Theme text").SetStyle(accent);
            styled.AddText(" accent run").ThemeColor = WordThemeColor.Accent1;
            styled.Borders.BottomStyle = WordBorderStyle.Single;
            styled.Borders.BottomThemeColor = WordThemeColor.Accent1;

            document.Theme.SetColor(WordThemeColor.Accent1, OfficeColor.Parse("#123456"))
                .SetColor(WordThemeColor.Accent2, OfficeColor.Parse("#ABCDEF"));
            document.Theme.MajorFont = "Georgia";
            document.Theme.MinorFont = "Verdana";
            document.Theme.Name = "Contoso";
            document.Save();
        }

        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        Assert.Equal("Contoso", reopened.Theme.Name);
        Assert.Equal(OfficeColor.Parse("#123456"), reopened.Theme.GetColor(WordThemeColor.Accent1));
        Assert.Equal("Georgia", reopened.Theme.MajorFont);
        Assert.Equal("Verdana", reopened.Theme.MinorFont);

        WordStyle style = reopened.Styles["AccentHeading"];
        Assert.Equal(OfficeColor.Parse("#ABCDEF"), style.Color);
        Assert.Equal("Georgia", style.FontFamily);
        // The literal values stored beside each theme selection follow the theme for applications that ignore it.
        Assert.Equal("ABCDEF", style.Node.WChild("rPr").WChild("color").WVal());
        Assert.Equal("Georgia", style.Node.WChild("rPr").WChild("rFonts").WAttr("ascii"));
        Paragraph paragraph = reopened._wordprocessingDocument.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single();
        Assert.All(paragraph.Descendants<Color>().Where(color => color.ThemeColor != null), color => Assert.Equal("123456", color.Val!.Value));
        Assert.Equal("123456", paragraph.ParagraphProperties!.ParagraphBorders!.BottomBorder!.Color!.Value);
        Assert.Empty(new OpenXmlValidator().Validate(reopened._wordprocessingDocument));
    }

    [Fact]
    public void DocumentTheme_IgnoresMatchingExtensionColorsAndInsertsBeforeTheExtensionList() {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace extension = "urn:officeimo:theme-extension-test";
        using var source = new MemoryStream();
        using (WordDocument original = WordDocument.Create()) original.Save(source);
        using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry part = archive.GetEntry("word/theme/theme1.xml")!;
            XElement root;
            using (Stream input = part.Open()) root = XElement.Load(input);
            XElement scheme = root.Element(a + "themeElements")!.Element(a + "clrScheme")!;
            scheme.Element(a + "accent6")!.Remove();
            scheme.Element(a + "extLst")?.Remove();
            scheme.Add(new XElement(a + "extLst", new XElement(a + "ext", new XAttribute("uri", extension.NamespaceName),
                new XElement(extension + "colors", new XElement(a + "accent6",
                    new XElement(a + "srgbClr", new XAttribute("val", "AABBCC")))))));
            part.Delete();
            using Stream output = archive.CreateEntry("word/theme/theme1.xml").Open();
            root.Save(output);
        }
        source.Position = 0;
        using WordDocument document = WordDocument.Load(source);
        Assert.Null(document.Theme.GetColor(WordThemeColor.Accent6));
        document.Theme.SetColor(WordThemeColor.Accent6, OfficeColor.Parse("123456"));
        using var saved = new MemoryStream(document.ToBytes());
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var result = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream theme = result.GetEntry("word/theme/theme1.xml")!.Open();
        XElement written = XElement.Load(theme).Element(a + "themeElements")!.Element(a + "clrScheme")!;
        Assert.Equal("123456", (string?)written.Element(a + "accent6")?.Element(a + "srgbClr")?.Attribute("val"));
        XElement extensions = written.Elements().Last();
        Assert.Equal(a + "extLst", extensions.Name);
        Assert.Equal("AABBCC", (string?)extensions.Descendants(a + "srgbClr").Single().Attribute("val"));
    }

    [Fact]
    public void DocumentTheme_FallbacksSurviveAddingALibraryStyle() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using WordDocument document = WordDocument.Create();
        WordTableStyle additional = Enum.GetValues(typeof(WordTableStyle)).Cast<WordTableStyle>()
            .First(style => style != WordTableStyle.OfficeIMOModern && !document.Styles.Contains(WordTableStyles.GetStyleId(style)));

        document.Theme.SetColor(WordThemeColor.Accent1, OfficeColor.Parse("123456"));
        Assert.Empty(document.OpenXmlSdkFallbacks);
        string before = ReadHeadingColor(document.ToBytes());

        document.AddTable(2, 2, additional);

        Assert.Equal(before, ReadHeadingColor(document.ToBytes()));

        string ReadHeadingColor(byte[] bytes) {
            using var stream = new MemoryStream(bytes);
            using var package = new ZipArchive(stream, ZipArchiveMode.Read);
            using Stream part = package.GetEntry("word/styles.xml")!.Open();
            XElement style = XElement.Load(part).Elements(w + "style")
                .Single(element => (string?)element.Attribute(w + "styleId") == "Heading7");
            return (string)style.Descendants(w + "color").Single().Attribute(w + "val")!;
        }
    }

    [Fact]
    public void DocumentTheme_ImportCopiesTheThemeOfAWordTemplate() {
        using WordDocument template = WordDocument.Load(Path.Combine(_directoryDocuments, "ExampleTemplate.dotx"),
            new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.Styles.AddCharacterStyle("Accent").ThemeColor = WordThemeColor.Accent1;
            document.Theme.Import(template);
            Assert.Throws<InvalidOperationException>(() => template.Theme.MajorFont = "Georgia");
            document.Save();
        }

        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        Assert.Equal(template.Theme.Name, reopened.Theme.Name);
        Assert.Equal(OfficeColor.Parse("#5B9BD5"), reopened.Theme.GetColor(WordThemeColor.Accent1));
        Assert.Equal(template.Theme.GetColor(WordThemeColor.Text1), reopened.Theme.GetColor(WordThemeColor.Dark1));
        Assert.Equal("Calibri Light", reopened.Theme.MajorFont);
        Assert.Equal("Calibri", reopened.Theme.MinorFont);
        Assert.Equal(OfficeColor.Parse("#5B9BD5"), reopened.Styles["Accent"].Color);
        Assert.Empty(new OpenXmlValidator().Validate(reopened._wordprocessingDocument));
    }
}
