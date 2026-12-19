using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;

namespace OfficeIMO.Examples.Showcase;

/// <summary>Runs the focused document examples consumed by the website's shared showcase catalog.</summary>
internal static partial class DocumentFeatureShowcase {
    internal static void Example(string folderPath, string? group = null) {
        string output = Path.Combine(folderPath, "DocumentFeatures");
        Directory.CreateDirectory(output);
        var groups = new Dictionary<string, Action<string>>(StringComparer.OrdinalIgnoreCase) {
            ["word"] = CreateWordExamples,
            ["excel"] = CreateExcelExamples,
            ["powerpoint"] = CreatePowerPointExamples,
            ["pdf"] = CreatePdfExamples,
            ["markdown"] = CreateMarkdownExamples
        };
        if (group is not null && !groups.ContainsKey(group)) {
            throw new ArgumentException("Unknown showcase group: " + group, nameof(group));
        }
        foreach (var entry in groups) {
            if (group is null || entry.Key.Equals(group, StringComparison.OrdinalIgnoreCase)) {
                entry.Value(output);
                Console.WriteLine("Showcase group complete: " + entry.Key);
            }
        }
    }

    private static string CreateExampleFolder(string output, string id) {
        string folder = Path.Combine(output, id);
        Directory.CreateDirectory(folder);
        return folder;
    }

    private static void SaveMarkdownPreview(string markdownPath, string pdfPath) {
        var document = MarkdownDocument.Load(markdownPath);
        document.SaveAsPdf(pdfPath, new MarkdownPdfExportOptions {
            Theme = MarkdownVisualTheme.Report().WithColorScheme(MarkdownColorSchemeKind.Blue)
        });
    }

    private static void CreateMarkdownExamples(string output) {
        string folder = CreateExampleFolder(output, "markdown-technical-guide");
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddHeading("A repeatable document workflow", 1);
        document.AddParagraph("A compact technical guide authored with the Markdown builder.");
        document.AddHeading("1. Describe the document", 2);
        document.AddParagraph("Keep data, document construction, and delivery as separate steps.");
        document.AddCode("csharp", "var report = MarkdownDocument.Create();\nreport.AddHeading(\"Weekly delivery\", 1);\nreport.AddParagraph(\"Generated from application data.\");");
        document.AddHeading("2. Check the output", 2);
        document.AddTable(table => table.Headers("Check", "Purpose")
            .Row("Source text", "Keep an editable, portable input")
            .Row("PDF preview", "Inspect page flow and typography")
            .Row("Output hash", "Identify the generated artifact"));
        document.AddCallout("tip", "Start small", "Build a representative document before adding a batch pipeline.");
        document.AddHeading("3. Share the result", 2);
        document.AddList(list => list.Item("Keep the original Markdown alongside the PDF.")
            .Item("Use the same guide in repository documentation and a report bundle."));
        string source = Path.Combine(folder, "technical-guide.md");
        File.WriteAllText(source, document.ToMarkdown());
        SaveMarkdownPreview(source, Path.Combine(folder, "technical-guide.pdf"));
    }
}
