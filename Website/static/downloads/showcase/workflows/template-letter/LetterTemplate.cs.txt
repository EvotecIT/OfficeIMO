using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a business letter template, then fills one letter.</summary>
internal static class LetterTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WordTemplateLayout(path, "Letter", "[Company]");
        layout.Columns([55, 45],
            ["Name|[Company]"],
            ["Quiet|[CompanyAddress]", "Quiet|[CompanyContact]"]);
        layout.Add("Detail", "");
        layout.Add("Detail", "[Recipient]");
        layout.Add("Detail", "[RecipientCompany]");
        layout.Add("Detail", "[RecipientAddress]");
        layout.Add("Detail", "");
        layout.Add("Detail", "[Date]");
        layout.Add("Section", "[Subject]");
        layout.Add("Text", "[Greeting]");
        layout.Add("Text", "[Opening]");
        layout.Add("Text", "[Details]");
        layout.Add("Text", "[NextStep]");
        layout.Add("Text", "[Closing]");
        layout.Add("Detail", "");
        layout.Add("Detail", "");
        layout.Add("Detail", "[Sender]");
        layout.Add("Quiet", "[SenderRole]");
        layout.Document.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.docx");
        CreateTemplate(template);

        using WordDocument letter = WordDocument.Load(template);
        WordMailMerge.Execute(letter, new Dictionary<string, string> {
            ["Company"] = "Alder & Finch Studio",
            ["CompanyAddress"] = "14 Harbour Lane, 2100 Copenhagen, Denmark",
            ["CompanyContact"] = "studio@alderfinch.example",
            ["Recipient"] = "Sofia Lind",
            ["RecipientCompany"] = "Northwind Traders",
            ["RecipientAddress"] = "8 Mill Road, 8000 Aarhus, Denmark",
            ["Date"] = "14 October 2026",
            ["Subject"] = "Your new request form is ready to review",
            ["Greeting"] = "Dear Sofia,",
            ["Opening"] = "The request form we planned in September is finished, and your team can now try it with real requests.",
            ["Details"] = "It asks for five details instead of twelve, and sends each request to the person who can answer it. The two questions your team found confusing have been rewritten. Everything people entered in the old form has been kept.",
            ["NextStep"] = "Please send your comments by 28 October. We will make the changes that week and switch the old form off on 2 November.",
            ["Closing"] = "Kind regards,",
            ["Sender"] = "Maya Ellis",
            ["SenderRole"] = "Project lead"
        });
        letter.Save(Path.Combine(folder, "example.docx"));
    }
}
