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
    public void LongWordsAreFittedOrRefusedInsteadOfCutOff() {
        ToolSession session = Session("page-tools-sample.pdf");
        int pages = PageTexts(session.Input().Bytes).Length;
        ToolResultDocument numbered = PdfTool.Run(session, "page-numbers", "run", Options(
            ("wording", "Acme Holdings, contract 12/2026, page {n} of {total}"), ("size", "36")));
        Assert.Contains($"contract 12/2026, page {pages} of {pages}", PageTexts(session.Artifact(0))[^1]);
        Assert.Contains("smaller", numbered.Verdict.Detail);
        AssertTextStaysOnThePage(session.Artifact(0), $"Acme Holdings, contract 12/2026, page 1 of {pages}");
        var error = Assert.Throws<ArgumentException>(() => PdfTool.Run(session, "page-numbers", "run", Options(
            ("wording", string.Concat(Enumerable.Repeat("Acme Holdings ", 20)) + "{n}"))));
        Assert.Contains("shorter", error.Message);

        string words = string.Concat(Enumerable.Repeat("Confidential draft ", 6)) + "END";
        Assert.Throws<ArgumentException>(() => PdfTool.Run(session, "watermark", "run", Options(("text", words), ("size", "small"), ("direction", "straight"))));
        PdfTool.Run(session, "watermark", "run", Options(("text", words), ("size", "large"), ("direction", "straight")));
        Assert.Contains("draft END", PageTexts(session.Artifact(0))[0]);
        AssertTextStaysOnThePage(session.Artifact(0), words);
    }

    [Fact]
    public void DiagonalWatermarkStaysOnTheSmallestPage() {
        PdfDocument wide = PdfDocument.Create(new PdfCreateOptions { PageSize = new OfficePageSize(OfficeLength.Points(960), OfficeLength.Points(540)) });
        wide.Paragraph(paragraph => paragraph.AddText("Slide"));
        var session = new ToolSession();
        session.Stage(0, wide.ToBytes(), "slides.pdf");
        session.Stage(1, Pixel, "logo.png");
        PdfTool.Run(session, "watermark", "run", Options(("kind", "picture"), ("size", "large")));

        using PdfDocument marked = PdfDocument.Load(session.Artifact(0));
        PdfImagePlacement image = Assert.Single(marked.Images.GetPlacements(OfficePageSelector.Parse("1")));
        Assert.InRange(image.Y, 0, 540);
        Assert.InRange(image.Y + image.Height, 0, 540);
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

    [Fact]
    public void ExistingPolishAnswersCanBeLockedAndAListCleared() {
        // The viewer is asked to draw the answers, so locking them has to.
        byte[] form = "%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [4 0 R 5 0 R] /DA (/Helv 12 Tf 0 g) >> >> endobj\n2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Annots [4 0 R 5 0 R] >> endobj\n4 0 obj << /Type /Annot /Subtype /Widget /FT /Tx /T (city) /V <FEFF014100F30064017A> /Rect [20 100 280 130] /P 3 0 R /F 4 >> endobj\n5 0 obj << /Type /Annot /Subtype /Widget /FT /Ch /Ff 2097152 /T (tags) /Opt [(red) (blue)] /V [(red) (blue)] /Rect [20 20 280 90] /P 3 0 R /F 4 >> endobj\ntrailer << /Root 1 0 R /Size 6 >>\n%%EOF"u8.ToArray();
        var session = new ToolSession();
        session.Stage(0, form, "form.pdf");
        PdfTool.Run(session, "fill-form", "run", Options(("flatten", "true")));
        Assert.Contains("Łódź", PageTexts(session.Artifact(0))[0]);

        PdfTool.Run(session, "fill-form", "run", Options(("values", """{"tags":[]}""")));
        using PdfDocument cleared = PdfDocument.Load(session.Artifact(0));
        Assert.All(cleared.Forms.GetForInteraction().Fields.Single(static field => field.Name == "tags").Values, Assert.Empty);
    }

    [Fact]
    public void ChoiceLabelsWholeCharactersAndUndrawnCheckboxesCanBeFilled() {
        // The dropdown stores PL and shows Łódź, the text field takes two characters, and the checkbox has no drawing.
        byte[] form = "%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R 5 0 R 6 0 R] /DA (/Helv 12 Tf 0 g) >> >> endobj\n2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Annots [4 0 R 5 0 R 6 0 R] >> endobj\n4 0 obj << /Type /Annot /Subtype /Widget /FT /Ch /Ff 131072 /T (city) /Opt [[(PL) <FEFF014100F30064017A>] [(DE) (Berlin)]] /Rect [20 100 280 130] /P 3 0 R /F 4 >> endobj\n5 0 obj << /Type /Annot /Subtype /Widget /FT /Tx /T (code) /MaxLen 2 /Rect [20 60 280 90] /P 3 0 R /F 4 >> endobj\n6 0 obj << /Type /Annot /Subtype /Widget /FT /Btn /T (agree) /Rect [20 20 40 40] /P 3 0 R /F 4 >> endobj\ntrailer << /Root 1 0 R /Size 7 >>\n%%EOF"u8.ToArray();
        var session = new ToolSession();
        session.Stage(0, form, "form.pdf");
        string on = PdfTool.Run(session, "fill-form", "fields", Options()).Form!.Fields.Single(static field => field.Name == "agree").Widgets[0].On!;
        string values = JsonSerializer.Serialize(new Dictionary<string, string[]> { ["city"] = ["PL"], ["code"] = ["A\U0001F5F8"], ["agree"] = [on] });

        ToolResultDocument result = PdfTool.Run(session, "fill-form", "run", Options(("values", values)));

        Assert.True(result.Ok, result.Verdict.Title);
        session.Stage(0, session.Artifact(0), "filled.pdf");
        PdfFormView filled = PdfTool.Run(session, "fill-form", "fields", Options()).Form!;
        Assert.Equal(["PL"], filled.Fields.Single(static field => field.Name == "city").Values);
        Assert.Equal(["A\U0001F5F8"], filled.Fields.Single(static field => field.Name == "code").Values);
        Assert.Equal([on], filled.Fields.Single(static field => field.Name == "agree").Values);
        PdfTool.Run(session, "fill-form", "run", Options(("flatten", "true")));
        Assert.Contains("Łódź", PageTexts(session.Artifact(0))[0]);

        ArgumentException tooLong = Assert.Throws<ArgumentException>(() => PdfTool.Run(session, "fill-form", "run", Options(("values", """{"code":["ABC"]}"""))));
        Assert.Contains("up to 2 characters", tooLong.Message);
    }

    private static void AssertTextStaysOnThePage(byte[] pdf, string added) {
        using PdfDocument document = PdfDocument.Load(pdf);
        PdfPageInteractionMap page = document.Render.Interactions(1);
        // Text wholly outside the page has no region, so the added words have to be found among them.
        Assert.Contains(added.Replace(" ", string.Empty), string.Concat(page.TextRegions.Select(static region => region.Text)).Replace(" ", string.Empty));
        Assert.All(page.TextRegions, region => {
            Assert.InRange(region.Quad.Left, 0, page.Width);
            Assert.InRange(region.Quad.Right, 0, page.Width);
            Assert.InRange(region.Quad.Top, 0, page.Height);
            Assert.InRange(region.Quad.Bottom, 0, page.Height);
        });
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
