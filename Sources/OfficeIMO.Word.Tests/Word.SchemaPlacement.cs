using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests;

/// <summary>Word silently ignores settings written at a place the format does not allow, so these check the saved markup.</summary>
public sealed class WordSchemaPlacementTests {
    private static readonly byte[] Pixel = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP4/w8AAv8B/h10yjMAAAAASUVORK5CYII=");

    private static void WithSaved(WordDocument document, Action<MainDocumentPart> check) {
        using var stream = new MemoryStream(document.ToBytes(), writable: false);
        using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package).Select(error => error.Description));
        check(package.MainDocumentPart!);
    }

    [Fact]
    public void SectionSettingsKeepTheirOrderWhateverIsSetFirst() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Text");
        WordSection section = document.Sections[0];
        section.VerticalAlignment = OfficeSectionVerticalAlignment.Center;
        section.PageSetup.DifferentFirstPage = true;
        section.ColumnCount = 2;
        section.PageSetup.Margins.Type = WordMargin.Narrow;
        section.Borders.TopStyle = WordBorderStyle.Single;

        WithSaved(document, main => {
            SectionProperties saved = main.Document!.Body!.GetFirstChild<SectionProperties>()!;
            Assert.NotNull(saved.GetFirstChild<PageBorders>()?.TopBorder);
            Assert.NotNull(saved.GetFirstChild<TitlePage>());
        });
    }

    [Fact]
    public void ABackgroundPictureIsSavedAsTheVmlFillWordReads() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Text");
        document.Background.Image(new MemoryStream(Pixel));
        document.Background.Image(new MemoryStream(Pixel), OfficeLength.Points(300), OfficeLength.Points(200));

        WithSaved(document, main => {
            V.Background background = Assert.IsType<V.Background>(Assert.Single(main.Document!.DocumentBackground!.ChildElements));
            V.Fill fill = Assert.Single(background.Elements<V.Fill>());
            Assert.Equal("300pt,200pt", fill.Size!.Value);
            Assert.IsType<ImagePart>(main.GetPartById(fill.RelationshipId!.Value!));
        });
    }

    [Fact]
    public void ADrawingShapeKeepsItsRotation() {
        using WordDocument document = WordDocument.Create();
        WordShape shape = document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(100), OfficeLength.Points(40));
        Assert.Null(shape.Rotation);
        shape.Rotation = 30.5;

        WithSaved(document, main => Assert.Equal(1830000, Assert.Single(main.Document!.Descendants<A.Transform2D>()).Rotation!.Value));
        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordShape reopened = Assert.Single(loaded.Paragraphs, paragraph => paragraph.IsShape).Shape!;
        Assert.Equal(30.5, reopened.Rotation);
        reopened.Rotation = null;
        Assert.Null(reopened.Rotation);
    }

    [Theory]
    [InlineData(OfficeCalloutKind.Info)]
    [InlineData(OfficeCalloutKind.Success)]
    [InlineData(OfficeCalloutKind.Warning)]
    [InlineData(OfficeCalloutKind.Danger)]
    public void CalloutTextIsReadableOnItsFill(OfficeCalloutKind kind) {
        foreach (OfficeTheme theme in new[] { OfficeTheme.Default, OfficeTheme.Dark }) {
            using WordDocument document = WordDocument.Create();
            document.AddCallout(kind, "Title", "Body", theme);
            WordParagraph[] texts = document.Paragraphs.Where(paragraph => paragraph.Text.Length > 0).ToArray();
            Assert.Equal(2, texts.Length);
            Assert.All(texts, text => {
                double ratio = OfficeColorContrast.ContrastRatio(text.Color!.Value, text.ParagraphFillColor!.Value);
                Assert.True(ratio >= 4.5, $"{kind}: {text.Color} on {text.ParagraphFillColor} has contrast {ratio:0.0}");
            });
        }
    }
}
