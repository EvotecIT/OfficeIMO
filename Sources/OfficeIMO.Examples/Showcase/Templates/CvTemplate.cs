using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a CV template with repeating jobs and courses, then fills one CV.</summary>
internal static class CvTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WordTemplateLayout(path, "Curriculum vitae", "[Name]");
        layout.Columns([62, 38],
            ["Headline|[Name]", "Role|[Profession]"],
            ["Quiet|[Email]", "Quiet|[Phone]", "Quiet|[Location]"]);
        layout.Add("Section", "Profile");
        layout.Add("Text", "[Profile]");
        layout.Add("Section", "Experience");
        layout.Entries([24, 76], ["Quiet|[Period]"], ["Role|[Position]", "Quiet|[Employer]", "Detail|[Summary]"]);
        layout.Add("Section", "Education");
        layout.Entries([24, 76], ["Quiet|[Period]"], ["Role|[Course]", "Quiet|[School]"]);
        layout.Panel([50, 50],
            ["Label|SKILLS", "Detail|[Skills]"],
            ["Label|LANGUAGES", "Detail|[Languages]"]);
        layout.Document.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.docx");
        CreateTemplate(template);

        using WordDocument cv = WordDocument.Load(template);
        // Tables 1 and 2 hold one row each, repeated for every job and course.
        WordMailMerge.ExecuteTableRows(cv.Tables[1], 0, [
            Job("2022 to today", "Service designer", "Northwind Traders, Aarhus", "Leads the redesign of the customer request service. Cut the average answer time from five days to two by sorting requests as they arrive."),
            Job("2018 to 2022", "Business analyst", "Alder & Finch Studio, Copenhagen", "Mapped order and delivery work for twelve clients, and wrote the specifications their developers built from."),
            Job("2015 to 2018", "Support coordinator", "Cedar Workshop, Odense", "Ran a support desk of four people and introduced its first shared knowledge base.")
        ]);
        WordMailMerge.ExecuteTableRows(cv.Tables[2], 0, [
            Course("2013 to 2015", "MSc, Information studies", "Example University"),
            Course("2010 to 2013", "BA, Communication", "Example University")
        ]);
        WordMailMerge.Execute(cv, new Dictionary<string, string> {
            ["Name"] = "Amira Holm",
            ["Profession"] = "Service designer",
            ["Email"] = "amira.holm@mail.example",
            ["Phone"] = "+45 00 00 00 00",
            ["Location"] = "Aarhus, Denmark",
            ["Profile"] = "Service designer with ten years of experience in support, analysis and design. Works best where a service has grown faster than the way it is run.",
            ["Skills"] = "Interviews, process mapping, prototyping, workshop facilitation, technical writing",
            ["Languages"] = "Danish and Arabic (native), English (fluent), German (basic)"
        });
        cv.Save(Path.Combine(folder, "example.docx"));

        static Dictionary<string, string> Job(string period, string position, string employer, string summary) =>
            new() { ["Period"] = period, ["Position"] = position, ["Employer"] = employer, ["Summary"] = summary };
        static Dictionary<string, string> Course(string period, string course, string school) =>
            new() { ["Period"] = period, ["Course"] = course, ["School"] = school };
    }
}
