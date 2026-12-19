using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfRedactionSearchPageTests {
    [Fact]
    public void MetadataCollectsRawAndDecodedEntityEvidence() {
        var document = PdfDocument.Create().Paragraph(p => p.AddText("Public")).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "<a>person@example.org</a><b> PESEL: &#52;4051401359</b>" }));
        var plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddEntity("Email", "PL.PESEL"));
        var findings = plan.Areas.SelectMany(area => area.Entities);
        Assert.Contains(findings, item => item.Scheme == "EMAIL");
        Assert.Contains(findings, item => item.Scheme == "PL.PESEL");
    }

    [Fact]
    public void EntityEvidenceIncludesEverySchemeAndOmitsSourceMetadata() {
        var document = PdfDocument.Create().Paragraph(p => p.AddText("PESEL: 44051401359  person@example.org"));
        var search = new PdfRedactionSearchOptions().AddEntity("PL.PESEL", "Email");
        var plan = document.Redactions.Search(search);
        Assert.Contains(plan.Areas.SelectMany(area => area.Entities), entity => entity.Scheme == "PL.PESEL");
        Assert.Contains(plan.Areas.SelectMany(area => area.Entities), entity => entity.Scheme == "EMAIL");

        var mixed = PdfDocument.Create().Paragraph(p => p.AddText("PESEL: 44051401359")).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "person@example.org" }));
        var combined = mixed.Redactions.Search(search).Areas.SelectMany(area => area.Entities).ToArray();
        Assert.Contains(combined, entity => entity.Scheme == "PL.PESEL");
        Assert.Contains(combined, entity => entity.Scheme == "EMAIL");

        var metadata = PdfDocument.Create().Paragraph(p => p.AddText("Public")).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "person@example.org", Subject = "PESEL: 44051401359" }));
        var metadataPlan = metadata.Redactions.Search(search);
        Assert.Null(metadataPlan.Preflight.DocumentInfo);
        Assert.Contains(metadataPlan.Areas.SelectMany(area => area.Entities), entity => entity.Scheme == "PL.PESEL");
        Assert.Contains(metadataPlan.Areas.SelectMany(area => area.Entities), entity => entity.Scheme == "EMAIL");
    }

    [Fact]
    public void EntitySearchChecksTheIdentifierAndKeepsValuesOutOfReview() {
        var document = PdfDocument.Create(compose => {
            compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(text => text.AddText("PESEL: 44051401358")))));
            compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(text => text.AddText("PESEL: 44051401359")))));
        });
        var options = new PdfRedactionSearchOptions().AddEntity("NationalId");
        PdfRedactionPlan plan = document.Redactions.Search(options);
        var area = Assert.Single(plan.Areas);
        Assert.Equal(2, area.PageNumber);
        Assert.Equal("entity:PL.PESEL", area.Label);
        Assert.Equal("PL.PESEL", Assert.Single(area.WithLabel("reviewed").Entities).Scheme);
        Assert.True(Assert.Single(area.Entities).Confidence >= 0.5);
        Assert.Null(plan.Preflight.DocumentInfo);
        Assert.Contains(plan.Matches, match => match.Kind == PdfRedactionMatchKind.TextBlock);
        Assert.All(plan.Matches, match => Assert.Null(match.Text));
        options.MinimumConfidence = 0.99;
        Assert.Empty(document.Redactions.Search(options).Areas);
        options.Entities.Clear();
        options.AddEntity("unknown");
        Assert.Throws<ArgumentException>(() => document.Redactions.Search(options));
    }

    [Fact]
    public void PageSelectionPrecedesCandidateLimitAndRejectsInvalidPages() {
        PdfDocument document = PdfDocument.Create(compose => {
            compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(text => text.AddText("Private account 123")))));
            compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(text => text.AddText("Private account 456")))));
        });
        var options = new PdfRedactionSearchOptions { MaxCandidates = 1 };
        options.AddLiteral("Private account");
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.Redactions.Search(options));
        options.PageSelector = OfficePageSelector.From(2);
        PdfRedactionPlan plan = document.Redactions.Search(options);
        Assert.Equal(2, Assert.Single(plan.Areas).PageNumber);
        options.PageSelector = OfficePageSelector.From(3);
        Assert.Throws<ArgumentOutOfRangeException>(() => document.Redactions.Search(options));
    }
}
