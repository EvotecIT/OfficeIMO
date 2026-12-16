using OfficeIMO.Drawing;
using OfficeIMO.Publisher.Internal;

namespace OfficeIMO.Publisher.WriterProbe;

/// <summary>Projects a public-model chain whose order differs from physical page order.</summary>
internal static class CandidateLinkedStory {
    internal static PublisherNativeCreationPlan Create(bool overflow, uint? languageId = null) =>
        PublisherNativeCreationProjection.LinkedStories(Author(overflow, languageId));

    internal static PublisherDocument Author(bool overflow, uint? languageId = null) {
        PublisherDocument document = PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(612), Height = OfficeLength.Points(792) });
        PublisherPage master = document.AddMasterPage("Master Page A");
        document.SetPageMaster(document.Pages[0].Id, master.Id);
        document.AddPage(master.Id);
        document.AddPage(master.Id);
        string text = string.Concat(Enumerable.Repeat(
            "Linked stories preserve reading order across publication pages. ", overflow ? 24 : 6)).TrimEnd();
        PublisherTextFrame first = document.AddTextFrame(document.Pages[0].Id, OfficeLength.Points(72), OfficeLength.Points(72), OfficeLength.Points(216), OfficeLength.Points(72), Paragraph(text, 12, languageId));
        document.AddTextFrame(document.Pages[0].Id, OfficeLength.Points(360), OfficeLength.Points(72), OfficeLength.Points(180), OfficeLength.Points(54), Paragraph("Independent story", 14, languageId));
        PublisherTextFrame middle = document.AddLinkedTextFrame(first.Id, document.Pages[2].Id, OfficeLength.Points(72), OfficeLength.Points(144), OfficeLength.Points(216), OfficeLength.Points(72));
        document.AddLinkedTextFrame(middle.Id, document.Pages[1].Id, OfficeLength.Points(72), OfficeLength.Points(216), OfficeLength.Points(360), OfficeLength.Points(108));
        return document;
    }

    private static OfficeRichTextParagraph[] Paragraph(string text, double size, uint? languageId) => new[] {
        new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(text, OfficeLength.Points(size), OfficeColor.Black, fontFamily: "Arial").WithLanguageId(languageId) }, lineSpacing: OfficeLineSpacing.Exact(OfficeLength.Points(18)))
    };
}
