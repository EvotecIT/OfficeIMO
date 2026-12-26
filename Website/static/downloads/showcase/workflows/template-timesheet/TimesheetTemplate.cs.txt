namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a timesheet template that adds up hours against a target, then fills one week.</summary>
internal static class TimesheetTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WorkbookTemplateLayout(path, "Timesheet", "Hours",
            new WorkbookColumn("Date", "{{Date:date}}", 18),
            new WorkbookColumn("Project", "{{Project}}", 24),
            new WorkbookColumn("Task", "{{Task}}", 36),
            new WorkbookColumn("Hours", "{{Hours:number}}", 16, right: true));
        layout.Fact("Name", "A3", "B3", "{{Name}}");
        layout.Fact("Team", "A4", "B4", "{{Team}}");
        layout.Fact("Week starting", "C3", "D3", "{{Week:date}}");
        layout.Fact("Approved by", "C4", "D4", "{{ApprovedBy}}");
        layout.Total("Total hours", "A", "SUM(Hours[Hours])", "0.00");
        layout.Total("Target hours", "B", null, "0.00", "{{Target:number}}");
        layout.Total("Over or under target", "C", "A7-N(B7)", "+0.00;-0.00;0.00");
        layout.Save();
    }

    internal static void Create(string folder) {
        CreateTemplate(Path.Combine(folder, "template.xlsx"));
        WorkbookTemplateLayout.Fill(folder, new Dictionary<string, object?> {
            ["Name"] = "Leon Berg",
            ["Team"] = "Customer service",
            ["Week"] = new DateTime(2026, 10, 12),
            ["ApprovedBy"] = "Maya Ellis",
            ["Target"] = 37
        }, [
            Entry(12, "Request form", "Answer trial questions", 6.5),
            Entry(12, "Support desk", "Monday rota", 1.5),
            Entry(13, "Request form", "Review the wording of each question", 7),
            Entry(14, "Support desk", "Phone and email requests", 7.5),
            Entry(15, "Request form", "Prepare the training session", 5),
            Entry(15, "Training", "First aid refresher", 3),
            Entry(16, "Support desk", "Phone and email requests", 7.5)
        ]);

        static IDictionary<string, object?> Entry(int day, string project, string task, double hours) => new Dictionary<string, object?> {
            ["Date"] = new DateTime(2026, 10, day), ["Project"] = project, ["Task"] = task, ["Hours"] = hours
        };
    }
}
