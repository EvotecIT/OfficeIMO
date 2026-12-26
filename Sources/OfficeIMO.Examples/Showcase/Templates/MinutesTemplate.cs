using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a meeting minutes template with repeating topics and actions, then fills one set of minutes.</summary>
internal static class MinutesTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WordTemplateLayout(path, "Meeting minutes", "[Meeting], [Date]");
        layout.Add("Label", "MEETING MINUTES");
        layout.Add("Headline", "[Meeting]");
        layout.Panel([30, 35, 35],
            ["Label|DATE", "Detail|[Date]", "Label|TIME", "Detail|[Time]"],
            ["Label|PLACE", "Detail|[Place]", "Label|CHAIR", "Detail|[Chair]"],
            ["Label|PRESENT", "Detail|[Present]", "Label|APOLOGIES", "Detail|[Apologies]"]);
        layout.Add("Section", "Topics and decisions");
        layout.Entries([30, 70], ["Role|[Topic]"], ["Detail|[Discussion]", "Label|DECISION", "Detail|[Decision]"]);
        layout.Add("Section", "Actions");
        layout.Rows([56, 22, 22], ["Action", "Who", "Due"], ["[Action]", "[Who]", "[Due]"]);
        layout.Add("Section", "Next meeting");
        layout.Add("Text", "[NextMeeting]");
        layout.Document.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.docx");
        CreateTemplate(template);

        using WordDocument minutes = WordDocument.Load(template);
        WordMailMerge.ExecuteTableRows(minutes.Tables[1], 0, [
            Topic("Request form", "The trial ran for two weeks with 64 requests. Three people asked for a way to attach photos.", "Open the form to everyone on 2 November and add attachments in the next version."),
            Topic("Support hours", "Monday mornings are twice as busy as any other time of the week.", "Two people cover Monday mornings from November."),
            Topic("Printed guide", "The printed guide is out of date and few people use it.", "Stop printing it and link to the online guide instead.")
        ]);
        WordMailMerge.ExecuteTableRows(minutes.Tables[2], 1, [
            Task("Announce the new form to all departments", "Maya Ellis", "26 October 2026"),
            Task("Update the Monday rota", "Leon Berg", "30 October 2026"),
            Task("Remove the printed guide from the reception desk", "Sofia Lind", "2 November 2026")
        ]);
        WordMailMerge.Execute(minutes, new Dictionary<string, string> {
            ["Meeting"] = "Customer service review",
            ["Date"] = "19 October 2026",
            ["Time"] = "10:00 to 11:00",
            ["Place"] = "Meeting room 2",
            ["Chair"] = "Maya Ellis",
            ["Present"] = "Maya Ellis, Leon Berg, Sofia Lind",
            ["Apologies"] = "Amir Noor",
            ["NextMeeting"] = "Monday 16 November 2026 at 10:00 in meeting room 2."
        });
        minutes.Save(Path.Combine(folder, "example.docx"));

        static Dictionary<string, string> Topic(string topic, string discussion, string decision) =>
            new() { ["Topic"] = topic, ["Discussion"] = discussion, ["Decision"] = decision };
        static Dictionary<string, string> Task(string action, string who, string due) =>
            new() { ["Action"] = action, ["Who"] = who, ["Due"] = due };
    }
}
