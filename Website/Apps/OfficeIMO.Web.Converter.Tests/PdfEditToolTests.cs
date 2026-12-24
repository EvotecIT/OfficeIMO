using System.Text.Json;
using OfficeIMO.Pdf;
using OfficeIMO.Web.Converter.Engine;
using OfficeIMO.Web.Converter.Models;
using Xunit;

namespace OfficeIMO.Web.Converter.Tests;

/// <summary>Runs the tools that write on a PDF the way the page calls them, then reopens the result.</summary>
public sealed class PdfEditToolTests {
    private static readonly byte[] Pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==");

    [Fact]
    public void ImagesBecomePagesInTheListedOrder() {
        var session = new ToolSession();
        session.Stage(0, Pixel, "first.png");
        session.Stage(1, Pixel, "second.png");
        ToolResultDocument result = PdfTool.Run(session, "images-to-pdf", "run", Options(("paper", "letter"), ("margin", "small")));

        Assert.True(result.Ok, result.Verdict.Title);
        Assert.Equal(2, PageTexts(session.Artifact(0)).Length);
        Assert.Equal("images.pdf", result.Artifacts[0].FileName);

        session.Stage(1, "not a picture"u8.ToArray(), "notes.png");
        var error = Assert.Throws<InvalidDataException>(() => PdfTool.Run(session, "images-to-pdf", "run", Options()));
        Assert.Contains("notes.png", error.Message);
    }

    [Fact]
    public void PageNumbersKeepCountingPastASkippedFirstPage() {
        ToolSession session = Session("page-tools-sample.pdf");
        int pages = PageTexts(session.Input().Bytes).Length;
        ToolResultDocument result = PdfTool.Run(session, "page-numbers", "run", Options(
            ("wording", "Strona {n} z {total}: żółć"), ("start", "5"), ("skipFirst", "true"), ("position", "top-right")));

        Assert.True(result.Ok, result.Verdict.Title);
        string[] text = PageTexts(session.Artifact(0));
        Assert.Equal(pages, text.Length);
        Assert.DoesNotContain("Strona", text[0]);
        Assert.Contains($"Strona 6 z {pages + 4}: żółć", text[1]);
        Assert.Throws<ArgumentException>(() => PdfTool.Run(session, "page-numbers", "run", Options(("wording", "Page"))));
    }

    [Fact]
    public void WatermarkWritesNonLatinWordsOnTheChosenPagesOnly() {
        ToolSession session = Session("page-tools-sample.pdf");
        ToolResultDocument result = PdfTool.Run(session, "watermark", "run", Options(("text", "Zażółć"), ("pages", "2")));

        Assert.True(result.Ok, result.Verdict.Title);
        string[] text = PageTexts(session.Artifact(0));
        Assert.DoesNotContain("Zażółć", text[0]);
        Assert.Contains("Zażółć", text[1]);

        session.Stage(1, Pixel, "logo.png");
        Assert.True(PdfTool.Run(session, "watermark", "run", Options(("kind", "picture"), ("layer", "behind"))).Ok);
        Assert.Throws<InvalidOperationException>(() => PdfTool.Run(session, "watermark", "run", Options()));
    }

    [Fact]
    public void SignatureLandsInItsBoxAndSaysWhatItIsNot() {
        ToolSession session = Session("page-tools-sample.pdf");
        session.Stage(1, Pixel, "signature.png");
        ToolResultDocument result = PdfTool.Run(session, "sign", "run", Options(
            ("placements", """[{"page":2,"x":0.5,"y":0.75,"width":0.25,"height":0.1}]""")));

        Assert.True(result.Ok, result.Verdict.Title);
        Assert.Contains("not a certificate signature", result.Verdict.Detail);
        using PdfDocument signed = PdfDocument.Load(session.Artifact(0));
        PdfImagePlacement image = signed.Images.GetPlacements(OfficePageSelector.Parse("2")).Last();
        PdfPageInteractionMap page = signed.GetEditingInteractions(2);
        Assert.Equal(0.5, image.X / page.Width, 2);
        Assert.Equal(0.15, image.Y / page.Height, 2); // PDF coordinates start at the bottom: 1 - 0.75 - 0.1
        Assert.Equal(0.25, image.Width / page.Width, 2);
        Assert.Equal(0.1, image.Height / page.Height, 2);

        Assert.Throws<ArgumentException>(() => PdfTool.Run(session, "sign", "run", Options(
            ("placements", """[{"page":1,"x":0.9,"y":0.5,"width":0.25,"height":0.1}]"""))));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FormValuesAreReadPlacedAndFilled(bool flatten) {
        ToolSession session = Session("equipment-inspection-form.pdf");
        PdfFormView form = PdfTool.Run(session, "fill-form", "fields", Options()).Form!;
        PdfFormFieldView text = form.Fields.First(field => field.Kind == "text" && !field.ReadOnly);
        PdfFormFieldView box = form.Fields.First(field => field.Kind == "checkbox");
        Assert.All(form.Fields.SelectMany(field => field.Widgets), widget => {
            Assert.InRange(widget.Place.X, 0, 1);
            Assert.InRange(widget.Place.Y + widget.Place.Height, 0, 1);
        });

        string values = JsonSerializer.Serialize(new Dictionary<string, string[]> { [text.Name] = ["Łódź"], [box.Name] = [box.Widgets[0].On!] });
        ToolResultDocument result = PdfTool.Run(session, "fill-form", "run", Options(("values", values), ("flatten", flatten ? "true" : "false")));

        Assert.True(result.Ok, result.Verdict.Title);
        session.Stage(0, session.Artifact(0), "filled.pdf");
        PdfFormView filled = PdfTool.Run(session, "fill-form", "fields", Options()).Form!;
        if (flatten) {
            Assert.Empty(filled.Fields);
            Assert.Contains("Łódź", string.Concat(PageTexts(session.Input().Bytes)));
        } else {
            Assert.Equal(["Łódź"], filled.Fields.Single(field => field.Name == text.Name).Values);
            Assert.Equal([box.Widgets[0].On!], filled.Fields.Single(field => field.Name == box.Name).Values);

            // An already filled form can be locked without changing an answer.
            ToolResultDocument locked = PdfTool.Run(session, "fill-form", "run", Options(("values", "{}"), ("flatten", "true")));
            Assert.True(locked.Ok, locked.Verdict.Title);
            Assert.Contains("Łódź", string.Concat(PageTexts(session.Artifact(0))));
        }
    }

    private static string[] PageTexts(byte[] pdf) {
        using PdfDocument document = PdfDocument.Load(pdf);
        return Enumerable.Range(1, document.Inspect().PageCount)
            .Select(page => document.Pages.Extract(OfficePageSelector.Parse(page.ToString(System.Globalization.CultureInfo.InvariantCulture))).ExtractText()).ToArray();
    }

    private static ToolSession Session(string sample) {
        var session = new ToolSession();
        session.Stage(0, File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "samples", sample)), sample);
        return session;
    }

    private static ToolOptions Options(params (string Key, string Value)[] values) =>
        ToolOptions.Parse(JsonSerializer.Serialize(values.ToDictionary(static value => value.Key, static value => value.Value)));
}
