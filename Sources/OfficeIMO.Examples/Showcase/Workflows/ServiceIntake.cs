using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Saves a reusable tagged DOCX template, then fills a separate request from structured values.</summary>
internal static class ServiceIntake {
    internal static void Create(string folder) {
        string templatePath = Path.Combine(folder, "template.docx");
        using (WordDocument template = WordDocument.Create(templatePath, new WordCreateOptions { Theme = OfficeTheme.Modern })) {
            template.PageSetup.Size.PageSize = WordPageSize.A4;
            template.AddParagraph("Service request").Style = WordParagraphStyles.Title;
            template.AddParagraph("Northwind intake form, reply within one working day").Style = WordParagraphStyles.Subtitle;
            AddField("Request identifier", "request-id");
            AddField("Requested by", "requester");
            AddField("Service", "service");
            AddField("Business need", "need");
            AddField("Required outcome", "outcome");
            template.AddParagraph("Triage guidance").Style = WordParagraphStyles.Heading1;
            template.AddParagraph("Confirm the owner, clarify acceptance criteria and agree the next update before scheduling work.");
            template.Save();

            void AddField(string label, string tag) {
                template.AddParagraph(label).Style = WordParagraphStyles.Heading2;
                template.AddStructuredDocumentTag("Enter " + label.ToLowerInvariant(), alias: label, tag: tag);
            }
        }
        using WordDocument request = WordDocument.Load(templatePath);
        var values = new Dictionary<string, string> {
            ["request-id"] = "SR-2048",
            ["requester"] = "Maya Ellis, Customer Operations",
            ["service"] = "Request portal",
            ["need"] = "The support team needs a weekly view of requests waiting for customer input.",
            ["outcome"] = "A report shows the owner, age and next action for each waiting request."
        };
        foreach (var value in values) {
            var control = request.GetContentControl<WordStructuredDocumentTag>(value.Key, WordContentControlFormKey.Tag)
                ?? throw new InvalidOperationException("Missing template field: " + value.Key);
            control.Text = value.Value;
        }
        request.Save(Path.Combine(folder, "example.docx"));
    }
}
