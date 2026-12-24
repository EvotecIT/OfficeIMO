using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfFormSubsetAppearanceTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void FillingBeyondTheOriginalSubsetKeepsTextVisibleAfterFlattening(bool cff, bool appendRevision) {
        string fontPath = cff
            ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!
            : Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf");
        Assert.True(File.Exists(fontPath), "The bundled form font fixture must be available.");
        using PdfDocument source = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .UseFontFamily("Form body", fontPath)
            .Paragraph(p => p.AddText("ABC abc"))
            .TextField("inspector", width: OfficeLength.Points(280))
            .TextField("date", width: OfficeLength.Points(180))
            .TextField("notes", width: OfficeLength.Points(450), height: OfficeLength.Points(48), style: new PdfFormFieldStyle { IsMultiline = true })
            .TextField("code", width: OfficeLength.Points(180), style: new PdfFormFieldStyle { IsComb = true, MaxLength = 4 })
            .ChoiceField("disposition", new[] { "Awaiting", "Return to pool" }, value: "Awaiting");
        byte[] original = source.ToBytes();
        var values = new Dictionary<string, string> {
            ["inspector"] = "Marta Nowak",
            ["date"] = "2026-09-17",
            ["notes"] = "Ready for the next booking.",
            ["code"] = "ZX91",
            ["disposition"] = "Return to pool"
        };
        using PdfDocument filled = appendRevision
            ? PdfDocument.Load(original).Edited(copy => copy.Forms.AppendRevision(values,
                new PdfIncrementalFormFieldUpdateOptions { GenerateAppearanceStreams = true }))
            : source.Edited(copy => copy.Forms.Fill(values));
        Assert.Equal("Marta Nowak", filled.Inspect().FormFields.Single(field => field.Name == "inspector").Value);
        using PdfDocument flattened = filled.Edited(copy => copy.Forms.Flatten());
        // Read the painted appearance independently: logical field values alone cannot prove visibility.
        using var independent = UglyToad.PdfPig.PdfDocument.Open(flattened.ToBytes());
        string text = string.Join("\n", independent.GetPages().Select(page => page.Text));
        Assert.Contains("Marta Nowak", text, StringComparison.Ordinal);
        Assert.Contains("2026-09-17", text, StringComparison.Ordinal);
        Assert.Contains("Ready for the next booking.", text, StringComparison.Ordinal);
        Assert.Contains("Return to pool", text, StringComparison.Ordinal);
        // Comb cells are separate text placements; preserve their characters in reading order.
        Assert.Contains("ZX91", string.Concat(text.Where(character => !char.IsWhiteSpace(character))), StringComparison.Ordinal);
        Assert.Equal(original, source.ToBytes());
    }

    [Fact]
    public void AppendedAnswerEmbedsTheSuppliedFontAndKeepsTheOriginalBytes() {
        using PdfDocument source = PdfDocument.Create().TextField("inspector", width: OfficeLength.Points(280));
        byte[] original = source.ToBytes();
        using PdfDocument document = PdfDocument.Load(original);
        document.Forms.AppendRevision(new Dictionary<string, string> { ["inspector"] = "Gęślą" }, new PdfIncrementalFormFieldUpdateOptions {
            GenerateAppearanceStreams = true,
            AppearanceFontFamily = new PdfEmbeddedFontFamily("Answers", File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf")))
        });

        byte[] filled = document.ToBytes();
        Assert.Equal(original, filled.Take(original.Length));
        using PdfDocument flattened = PdfDocument.Load(filled);
        flattened.Forms.Flatten();
        // The painted answer proves that the appended font was written, not only the field value.
        using var independent = UglyToad.PdfPig.PdfDocument.Open(flattened.ToBytes());
        Assert.Contains("Gęślą", independent.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void AnswerKeepsItsPunctuationWhenTheFormFontRemapsThoseCodes() {
        // Acrobat form fonts put a guillemet at the WinAnsi code of the en dash.
        byte[] form = System.Text.Encoding.Latin1.GetBytes(string.Join("\n", "%PDF-1.4",
            "1 0 obj << /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] /DA (/Helv 12 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >> endobj",
            "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj",
            "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Annots [4 0 R] >> endobj",
            "4 0 obj << /Type /Annot /Subtype /Widget /FT /Tx /T (years) /Rect [20 100 280 130] /P 3 0 R /F 4 >> endobj",
            "5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding /Differences [150 /guilsinglright] >> >> endobj",
            "trailer << /Root 1 0 R /Size 6 >>", "%%EOF"));
        using PdfDocument document = PdfDocument.Load(form);
        document.Forms.Fill(new Dictionary<string, string> { ["years"] = "2020\u20132026" });
        document.Forms.Flatten();

        using var independent = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        Assert.Contains("2020\u20132026", independent.GetPage(1).Text, StringComparison.Ordinal);
    }
}
