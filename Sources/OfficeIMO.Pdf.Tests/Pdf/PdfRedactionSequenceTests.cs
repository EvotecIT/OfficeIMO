using System;
using System.Linq;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfRedactionSequenceTests {
    // A redaction reuses what the check of the one before read of the pages it left alone.
    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void RedactionsInARowMatchRedactionsOfTheReloadedFile(int degree) {
        PdfLoadOptions options = new() { MaxDegreeOfParallelism = degree };
        PdfDocument current = PdfDocument.Load(CreateSource(), options);
        foreach (int step in Enumerable.Range(0, 7)) {
            PdfDocument reloaded = PdfDocument.Load(current.ToBytes(), options);

            PdfRedactionPlan plan = Plan(current, step);
            PdfRedactionPlan expectedPlan = Plan(reloaded, step);
            Assert.True(plan.IsReviewable);
            Assert.Equal(expectedPlan.PageIdentities, plan.PageIdentities);
            Assert.Equal(expectedPlan.Matches.Select(static match => (match.Kind, match.PageNumber, match.Text)), plan.Matches.Select(static match => (match.Kind, match.PageNumber, match.Text)));

            Redact(current, plan, step);
            Redact(reloaded, expectedPlan, step);
            Assert.Equal(reloaded.ToBytes(), current.ToBytes());
        }
        string text = current.ExtractText();
        Assert.DoesNotContain("Secret", text);
        Assert.Contains("Public 6", text);
    }

    private static PdfRedactionPlan Plan(PdfDocument document, int step) => step % 3 == 2
        ? document.Redactions.Search(new PdfRedactionSearchOptions { LiteralText = { "Secret " + step } })
        : document.Redactions.Plan(new[] { SecretArea(document, step) });

    private static void Redact(PdfDocument document, PdfRedactionPlan plan, int step) {
        if (step % 3 == 0) document.Redactions.Apply(plan.Areas);
        else document.Redactions.Apply(plan).ThrowIfUnverified();
    }

    private static PdfRedactionArea SecretArea(PdfDocument document, int step) {
        PdfRedactionArea found = document.Redactions.Search(new PdfRedactionSearchOptions { LiteralText = { "Secret " + step } }).Areas.Single();
        return new PdfRedactionArea(found.PageNumber, found.X, found.Y, found.Width, found.Height);
    }

    private static byte[] CreateSource() {
        PdfDocument source = PdfDocument.Create();
        for (int page = 0; page < 7; page++) {
            if (page > 0) source.PageBreak();
            source.Paragraph(paragraph => paragraph.AddText("Secret " + page));
            source.Paragraph(paragraph => paragraph.AddText("Public " + page));
        }
        return source.ToBytes();
    }
}
