using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfRedactionApplierTests {
    [Fact]
    public void AnnotationEvidenceIncludesRichTextAndAlternateAppearances() {
        var bytes = BuildPdf(new[] {
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 612 792] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /Annots [5 0 R] /Resources << /Font << /F1 4 0 R >> >> >>\nendobj",
            "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "5 0 obj\n<< /Type /Annot /Subtype /Text /Rect [20 20 60 60] /Contents (person@example.org) " +
                "/RC (PESEL: 44051401359) /AP << /N 6 0 R /R 7 0 R >> >>\nendobj",
            Appearance(6, "BT /F1 12 Tf (person@example.org) Tj ET"),
            Appearance(7, "BT /F1 12 Tf (NIP: 5260001246) Tj ET")
        }, 1);
        var plan = PdfDocument.Load(bytes).Redactions.Search(new PdfRedactionSearchOptions().AddEntity("Email", "PL.PESEL", "PL.NIP"));
        var area = Assert.Single(plan.Areas);
        Assert.Contains(area.Entities, item => item.Scheme == "EMAIL");
        Assert.Contains(area.Entities, item => item.Scheme == "PL.PESEL");
        Assert.Contains(area.Entities, item => item.Scheme == "PL.NIP");
    }

    [Fact]
    public void RichFieldStreamClearsEncodedEntityDuringApplication() {
        var bytes = BuildForm("10 0 R 11 0 R", extra: new[] {
            TextWidget(10, "/FT /Tx /T (Account) /RV 12 0 R"),
            BuildStreamObject(12, Encoding.ASCII.GetBytes("<b>PESEL: &#52;4051401359</b>"))
        });
        var document = PdfDocument.Load(bytes);
        var plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddEntity("PL.PESEL"));
        Assert.Contains(plan.Matches, match => match.Kind == PdfRedactionMatchKind.FormField);
        var result = document.Redactions.Apply(plan);
        Assert.True(result.Evidence.IsVerified, result.Evidence.Summary);
        Assert.DoesNotContain("4051401359", Everything(result.Pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void CoincidentVisibleAndHiddenBlocksCanBeRemovedTogether() {
        const string content = "BT /F1 12 Tf 72 720 Td (person@example.org) Tj ET " +
            "/OC /Layer BDC BT /F1 12 Tf 72 720 Td (person@example.org) Tj ET EMC";
        var document = PdfDocument.Load(BuildLayeredSource(content));
        var search = new PdfRedactionSearchOptions { ContentScope = PdfRedactionContentScope.TextAndUnderlay }.AddEntity("Email");
        var plan = document.Redactions.Search(search);
        Assert.Equal(PdfRedactionContentScope.TextAndUnderlay, Assert.Single(plan.Areas).ContentScope);
        var result = document.Redactions.Apply(plan);
        Assert.True(result.Evidence.IsVerified, result.Evidence.Summary);
    }

    [Fact]
    public void MetadataStreamIncludesEvidenceFromLaterHexStrings() {
        const string payload = "person@example.org (other@example.org) <504553454C3A203434303531343031333539>";
        var source = BuildPdf(new[] {
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Metadata 4 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 612 792] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R >>\nendobj",
            $"4 0 obj\n<< /Type /Metadata /Subtype /XML /Length {payload.Length} >>\nstream\n{payload}\nendstream\nendobj"
        }, 1);
        var plan = PdfDocument.Load(source).Redactions.Search(new PdfRedactionSearchOptions().AddEntity("Email", "PL.PESEL"));
        var area = Assert.Single(plan.Areas);
        Assert.Contains(area.Entities, item => item.Scheme == "EMAIL");
        Assert.Contains(area.Entities, item => item.Scheme == "PL.PESEL");
    }

    [Fact]
    public void EntityPreviewHidesImageNamesAndSignatureFields() {
        var plan = EntityPreview("/FT /Sig /T (signature@example.org)");
        Assert.True(plan.Preflight.Probe.HasSignatures);
        Assert.Empty(plan.Preflight.Probe.Security.SignatureFieldNames);
        Assert.DoesNotContain(plan.Preflight.SecurityDiagnostics, message => message.Contains("signature@example.org"));
        var image = Assert.Single(plan.Matches, match => match.Kind == PdfRedactionMatchKind.ImagePlacement);
        Assert.Null(image.ResourceName);
    }

    [Fact]
    public void EntityPreviewIncludesDefaultFieldValuesForEitherSelection() {
        var plan = EntityPreview("/FT /Tx /T (Field) /V (value@example.org) /DV (PESEL: 44051401359)", precise: true);
        Assert.NotEmpty(plan.Areas);
        Assert.All(plan.Areas, area => Assert.Contains(area.Entities, entity => entity.Scheme == "PL.PESEL"));
    }

    [Fact]
    public void LiteralAndEntitySearchShareEvidenceOnTheSameBlock() {
        var document = PdfDocument.Create().Paragraph(p => p.AddText("Contact person@example.org"));
        var plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("Contact").AddEntity("Email"));
        Assert.Contains(Assert.Single(plan.Areas).Entities, item => item.Scheme == "EMAIL");
    }

    [Fact]
    public void VisibleEntityKeepsUnderlayScopeWhenTheHiddenLiteralMatchesFirst() {
        const string content = "BT /F1 12 Tf 72 720 Td (person@example.org) Tj ET " +
            "/OC /Layer BDC BT /F1 12 Tf 72 720 Td (personexample.org@) Tj ET EMC";
        var document = PdfDocument.Load(BuildLayeredSource(content));
        var search = new PdfRedactionSearchOptions {
            TextSelection = PdfRedactionTextSelection.MatchedGlyphs,
            ContentScope = PdfRedactionContentScope.TextAndUnderlay
        }.AddLiteral("personexample.org@").AddEntity("Email");
        var area = Assert.Single(document.Redactions.Search(search).Areas);
        Assert.Equal(PdfRedactionContentScope.TextAndUnderlay, area.ContentScope);
        Assert.Equal("EMAIL", Assert.Single(area.Entities).Scheme);
    }

    [Fact]
    public void HiddenLineRetainsAllEntitySchemesWhenSelectionsCoincide() {
        const string content = "BT /F1 12 Tf 72 720 Td (Public) Tj ET " +
            "/OC /Layer BDC BT /F1 12 Tf 72 400 Td (person@example.org PESEL: 44051401359) Tj ET EMC";
        var document = PdfDocument.Load(BuildLayeredSource(content));
        var search = new PdfRedactionSearchOptions().AddLiteral("person").AddEntity("Email", "PL.PESEL");
        var area = Assert.Single(document.Redactions.Search(search).Areas);
        Assert.Equal(PdfRedactionContentScope.TextOnly, area.ContentScope);
        Assert.Contains(area.Entities, item => item.Scheme == "EMAIL");
        Assert.Contains(area.Entities, item => item.Scheme == "PL.PESEL");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CoincidentPreciseSearchesKeepEntityEvidence(bool regex) {
        const string address = "person@example.org";
        var document = PdfDocument.Create().Paragraph(p => p.AddText(address));
        var search = new PdfRedactionSearchOptions { TextSelection = PdfRedactionTextSelection.MatchedGlyphs };
        if (regex) search.AddRegex(System.Text.RegularExpressions.Regex.Escape(address));
        else search.AddLiteral(address);
        var plan = document.Redactions.Search(search.AddEntity("Email"));
        var area = Assert.Single(plan.Areas);
        Assert.Equal("EMAIL", Assert.Single(area.Entities).Scheme);
        Assert.DoesNotContain(address, area.Label ?? string.Empty);
    }

    private static PdfRedactionPlan EntityPreview(string field, bool precise = false) {
        byte[] source = BuildPdf(new[] {
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [7 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 612 792] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /Contents 5 0 R /Annots [7 0 R] /Resources << /Font << /F1 4 0 R >> /XObject << /image@example.org 6 0 R >> >> >>\nendobj",
            "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj",
            BuildStreamObject(5, Encoding.ASCII.GetBytes("q 100 0 0 20 72 715 cm /image@example.org Do Q BT /F1 12 Tf 72 720 Td (one@example.org and two@example.org) Tj ET")),
            "6 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\nabc\nendstream\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Rect [20 20 90 40] /P 3 0 R " + field + " >>\nendobj"
        }, 1);
        var search = new PdfRedactionSearchOptions().AddEntity("Email", "PL.PESEL");
        if (precise) search.TextSelection = PdfRedactionTextSelection.MatchedGlyphs;
        return PdfDocument.Load(source).Redactions.Search(search);
    }
}
