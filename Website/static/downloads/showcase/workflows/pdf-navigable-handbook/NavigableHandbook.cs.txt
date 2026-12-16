using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Authors a compact handbook with a generated table of contents and named sections.</summary>
internal static class NavigableHandbook {
    internal static void Create(string folder) {
        PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => content
            .Title("Community workshop handbook")
            .Subtitle("A practical reference for hosts, facilitators and volunteers.")
            .TableOfContents()
            .Section("Before participants arrive", section => section
                .List(new[] { "Check access, seating and the sign-in desk.", "Test the demonstration equipment.", "Name the person who handles questions and changes." }))
            .Section("Run the session", section => section
                .Paragraph(p => p.AddText("Explain the outcome, demonstrate one complete example and leave time for participants to try it themselves."))
                .Table(new[] {
                    new[] { "Segment", "Minutes", "Purpose" },
                    new[] { "Welcome", "10", "Set expectations and introduce the team" },
                    new[] { "Demonstration", "20", "Show one complete workflow" },
                    new[] { "Practice", "35", "Let participants apply the technique" },
                    new[] { "Review", "10", "Capture questions and next steps" }
                }))
            .PageBreak()
            .Section("Close and follow up", section => section
                .Paragraph(p => p.AddText("Finish with an outcome participants can keep: an example file, a checklist or a clear next action."))
                .H2("Before leaving")
                .List(new[] { "Collect shared equipment and remove temporary accounts.", "Record unanswered questions with named follow-up owners.", "Share the promised materials through the agreed channel." })
                .H2("Review the workshop")
                .Paragraph(p => p.AddText("Compare the planned outcome with what participants completed. Separate problems with the exercise from problems with the room or equipment."))
                .Paragraph(p => p.AddText("Use the PDF table of contents or bookmarks to return to a section.")))),
            new PdfCreateOptions { PageSetup = { Footer = { Show = true } }, CreateOutlineFromHeadings = true, TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers, Language = "en-GB" });
        pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "Community workshop handbook", Author = "OfficeIMO" });
        pdfWithInfo.Save(Path.Combine(folder, "example.pdf"));
    }
}
