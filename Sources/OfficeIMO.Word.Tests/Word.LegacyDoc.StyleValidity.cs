using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO;
using OfficeIMO.Word;
using System;
using System.IO;
using System.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void LegacyDoc_LoadReportsProhibitedStyleHighlightAndRetainsSupportedFormatting() {
        byte[] bytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleRunFormattingAndDirectExplicitOffRunFormatting(
            includeProhibitedStyleHighlight: true);

        using WordDocument document = WordDocument.Load(new MemoryStream(bytes), options: null, out OfficeConversionReport report);

        OfficeDiagnostic warning = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "doc-stylesheet-invalid");
        Assert.Equal(OfficeDiagnosticSeverity.Warning, warning.Severity);
        Assert.Equal(OfficeConversionLossKind.Approximation, warning.LossKind);
        Assert.Contains("highlight", warning.Message);
        WordParagraph run = Assert.Single(document.Paragraphs);
        Assert.Equal("direct off", run.Text);
        Assert.Equal(WordHighlightColor.None, run.Highlight);
        Style style = Assert.Single(WordPartXml.Styles(document).Elements<Style>(),
            candidate => candidate.StyleId == run.StyleId);
        Assert.NotNull(style.StyleRunProperties!.Bold);
        Assert.Equal(UnderlineValues.Single, style.StyleRunProperties.GetFirstChild<Underline>()?.Val?.Value);
        Assert.Null(style.StyleRunProperties.GetFirstChild<Highlight>());
        Assert.Empty(document.ValidateDocument());

        using var output = new MemoryStream();
        Assert.Throws<OfficeConversionException>(() => document.Save(output));
        Assert.Equal(0, output.Length);
        document.Save(output, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        output.Position = 0;
        using WordDocument reopened = WordDocument.Load(output);
        Assert.Equal("direct off", Assert.Single(reopened.Paragraphs).Text);
        Assert.Empty(reopened.ValidateDocument());

        OfficeDiagnostic omission = Assert.Single(report.Diagnostics,
            diagnostic => diagnostic.Code == "doc-style-highlight-unsupported");
        Assert.Equal(OfficeConversionLossKind.Omission, omission.LossKind);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void LegacyDoc_SaveRejectsStyleHighlightBeforeWritingDestination(bool customStyle, bool explicitNone) {
        using WordDocument document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Direct highlight remains supported");
        run.Highlight = WordHighlightColor.Yellow;
        string styleId = customStyle ? "HighlightedStyle" : "Normal";
        if (customStyle) {
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(new StyleName { Val = "Highlighted style" }, new BasedOn { Val = "Normal" },
                new StyleRunProperties(new Bold())) {
                Type = StyleValues.Paragraph, StyleId = "HighlightedStyle", CustomStyle = true
            }));
            run.Edit(p => p.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "HighlightedStyle" }));
        } else {
            Assert.Single(WordPartXml.Styles(document).Elements<Style>(), candidate => candidate.StyleId == "Normal");
        }

        using (WordDocument valid = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })))) {
            Assert.Equal(WordHighlightColor.Yellow, Assert.Single(valid.Paragraphs).Highlight);
        }
        WordPartXml.EditStyles(document, styles => {
            Style style = Assert.Single(styles.Elements<Style>(), candidate => candidate.StyleId == styleId);
            style.StyleRunProperties ??= new StyleRunProperties();
            style.StyleRunProperties.Append(new Highlight { Val = explicitNone ? HighlightColorValues.None : HighlightColorValues.Yellow });
        });
        byte[] original = { 17, 34, 51, 68 };
        using var destination = new MemoryStream();
        destination.Write(original, 0, original.Length);
        destination.Position = 2;

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
            document.Save(destination, new WordSaveOptions { Format = WordFileFormat.Doc }));

        Assert.Contains("highlight is not permitted in DOC styles", exception.Message);
        Assert.Equal(original, destination.ToArray());
        Assert.Equal(2, destination.Position);
    }
}
