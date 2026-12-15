using OfficeIMO.Markdown;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds a repository-friendly architecture decision record with context and consequences.</summary>
internal static class MarkdownDecisionRecord {
    internal static void Create(string folder) {
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHeading("ADR-007: Keep report inputs with the output", 1);
        document.AddParagraph("Accepted on 14 September 2026 by the reporting team.");
        document.AddHeading("Context", 2);
        document.AddParagraph("A generated PDF is easy to share, but reviewers also need to understand which data and configuration produced it.");
        document.AddHeading("Decision", 2);
        document.AddParagraph("Deliver the report, its structured input snapshot, and a small manifest as one versioned bundle.");
        document.AddCode("text", "report-bundle/\n  report.pdf\n  input.json\n  manifest.json");
        document.AddHeading("Alternatives considered", 2);
        document.AddTable(table => table.Headers("Alternative", "Reason not selected")
            .Row("PDF only", "Insufficient context for reproducing the report")
            .Row("Live dashboard link only", "The underlying data can change after review")
            .Row("Full database export", "Unnecessary volume and unrelated information"));
        document.AddHeading("Consequences", 2);
        document.AddList(list => list.Item("The input snapshot must contain only the fields used by the report.")
            .Item("The manifest records the generator version and file hashes.")
            .Item("Retention rules apply to the whole bundle."));
        document.AddHeading("Revisit when", 2);
        document.AddParagraph("The report contains data that cannot be retained, or the generation volume makes the bundle impractical.");
        File.WriteAllText(Path.Combine(folder, "example.md"), document.ToMarkdown());
    }
}
