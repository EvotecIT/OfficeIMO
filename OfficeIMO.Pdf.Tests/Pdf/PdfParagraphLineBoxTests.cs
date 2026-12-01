using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfParagraphLineBoxTests {
    private const string Arabic = "تم اجتياز جميع الفحوصات المجدولة.";

    [Fact]
    public void ParagraphInATallerFaceKeepsTheSpacingToTheNextParagraph() {
        string typography = Path.Combine(AppContext.BaseDirectory, "Typography");
        var options = new PdfCreateOptions()
            .UseFontFamily("Carlito", Path.Combine(typography, "Carlito-Regular.ttf"))
            .RegisterNamedFontFamily(PdfEmbeddedFontFamily.FromFiles("Noto Sans Arabic",
                Path.Combine(typography, "NotoSansArabic-Regular.ttf")));

        byte[] bytes = PdfDocument.Create(pdf => pdf.Content(content => content
            .AddParagraph(paragraph => paragraph.AddText("First paragraph."))
            .AddParagraph(paragraph => paragraph.AddText("Second paragraph."))
            .AddParagraph(paragraph => paragraph.AddText(Arabic).SetFontFamily("Noto Sans Arabic"))
            .AddParagraph(paragraph => paragraph.AddText("Closing paragraph."))), options).ToBytes();

        double[] baselines = PdfDocument.Load(bytes).Pages[0].GetTextSpans()
            .Select(static span => Math.Round(span.Y, 2))
            .Distinct()
            .OrderByDescending(static y => y)
            .ToArray();
        Assert.Equal(4, baselines.Length);
        double regularPitch = baselines[0] - baselines[1];
        // The taller face lowers its own baseline; the line box must grow with it so the paragraph after it
        // keeps at least the regular pitch instead of moving into the taller face's descent.
        Assert.True(baselines[2] - baselines[3] >= regularPitch,
            $"Pitch after the Arabic paragraph {baselines[2] - baselines[3]:0.##} is below the regular pitch {regularPitch:0.##}.");
    }
}
