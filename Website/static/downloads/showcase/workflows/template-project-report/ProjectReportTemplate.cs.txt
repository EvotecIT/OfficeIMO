using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a project report template with repeating milestones and risks, then fills one report.</summary>
internal static class ProjectReportTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WordTemplateLayout(path, "Project report", "[Project], [Period]");
        layout.Add("Label", "PROJECT REPORT");
        layout.Add("Headline", "[Project]");
        layout.Panel([25, 25, 25, 25],
            ["Label|PERIOD", "Detail|[Period]"],
            ["Label|PROJECT LEAD", "Detail|[Lead]"],
            ["Label|STATUS", "Role|[Status]"],
            ["Label|BUDGET USED", "Role|[BudgetUsed]"]);
        layout.Add("Section", "Summary");
        layout.Add("Text", "[Summary]");
        layout.Add("Section", "Milestones");
        layout.Rows([46, 18, 18, 18], ["Milestone", "Planned", "Expected", "Status"],
            ["[Milestone]", "[Planned]", "[Expected]", "[Progress]"]);
        layout.Add("Section", "Risks");
        layout.Rows([34, 14, 52], ["Risk", "Impact", "What we are doing"], ["[Risk]", "[Impact]", "[Response]"]);
        layout.Add("Section", "Decisions needed");
        layout.Add("Text", "[Decisions]");
        layout.Add("Section", "Next period");
        layout.Add("Text", "[NextPeriod]");
        layout.Document.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.docx");
        CreateTemplate(template);

        using WordDocument report = WordDocument.Load(template);
        WordMailMerge.ExecuteTableRows(report.Tables[1], 1, [
            Milestone("Requirements agreed", "4 September", "4 September", "Done"),
            Milestone("Trial with one department", "2 October", "9 October", "Done"),
            Milestone("Form open to everyone", "2 November", "2 November", "On track"),
            Milestone("Old form switched off", "16 November", "23 November", "Delayed")
        ]);
        WordMailMerge.ExecuteTableRows(report.Tables[2], 1, [
            Risk("Old links still point to the previous form", "Medium", "The previous address will forward to the new form for six months."),
            Risk("Few people available for training in November", "Low", "Two short sessions are recorded so that nobody has to attend live.")
        ]);
        WordMailMerge.Execute(report, new Dictionary<string, string> {
            ["Project"] = "New request form",
            ["Period"] = "October 2026",
            ["Lead"] = "Maya Ellis",
            ["Status"] = "On track",
            ["BudgetUsed"] = "61%",
            ["Summary"] = "The trial finished a week late but answered the main question: people complete the new form in under two minutes, compared with seven before. The date for opening it to everyone has not changed.",
            ["Decisions"] = "Approve keeping the old form until 23 November, one week longer than planned, so that open requests can be finished in it.",
            ["NextPeriod"] = "Open the form to everyone, run two training sessions and move the last open requests."
        });
        report.Save(Path.Combine(folder, "example.docx"));

        static Dictionary<string, string> Milestone(string milestone, string planned, string expected, string status) =>
            new() { ["Milestone"] = milestone, ["Planned"] = planned, ["Expected"] = expected, ["Progress"] = status };
        static Dictionary<string, string> Risk(string risk, string impact, string response) =>
            new() { ["Risk"] = risk, ["Impact"] = impact, ["Response"] = response };
    }
}
