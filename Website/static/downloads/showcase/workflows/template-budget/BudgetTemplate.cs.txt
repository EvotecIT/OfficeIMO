namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a budget template that compares planned and actual amounts, then fills one budget.</summary>
internal static class BudgetTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WorkbookTemplateLayout(path, "Budget", "Budget",
            new WorkbookColumn("Category", "{{Category}}", 24),
            new WorkbookColumn("Comment", "{{Comment}}", 36),
            new WorkbookColumn("Planned", "{{Planned:number}}", 18, right: true),
            new WorkbookColumn("Actual", "{{Actual:number}}", 18, right: true),
            new WorkbookColumn("Left", "0", 18, right: true, format: "#,##0.00;[Red]-#,##0.00"));
        layout.ExcelTable.CalculatedColumn("Left", "N(Budget[@Planned])-N(Budget[@Actual])");
        layout.Fact("Budget", "A3", "B3", "{{Name}}");
        layout.Fact("Responsible", "C3", "D3", "{{Responsible}}");
        layout.Fact("Period", "A4", "B4", "{{Period}}");
        layout.Fact("Currency", "C4", "D4", "{{Currency}}");
        layout.Total("Planned", "A", "SUM(Budget[Planned])", "#,##0.00");
        layout.Total("Actual", "B", "SUM(Budget[Actual])", "#,##0.00");
        layout.Total("Left", "C", "A7-B7", "#,##0.00;[Red]-#,##0.00");
        layout.Total("Used", "D", "IF(A7=0,0,B7/A7)", "0%");
        layout.Save();
    }

    internal static void Create(string folder) {
        CreateTemplate(Path.Combine(folder, "template.xlsx"));
        WorkbookTemplateLayout.Fill(folder, new Dictionary<string, object?> {
            ["Name"] = "New request form",
            ["Responsible"] = "Maya Ellis",
            ["Period"] = "September to November 2026",
            ["Currency"] = "EUR"
        }, [
            Entry("Design and development", 9500, 6360, "Second invoice due in November"),
            Entry("Training", 1200, 1260, "One extra session"),
            Entry("Licences", 800, 800, "Paid for the year"),
            Entry("Travel", 600, 184.5, "Workshop in Copenhagen"),
            Entry("Printing", 400, 0, "Replaced by the online guide"),
            Entry("Reserve", 1500, 0, "")
        ]);

        static IDictionary<string, object?> Entry(string category, double planned, double actual, string comment) => new Dictionary<string, object?> {
            ["Category"] = category, ["Planned"] = planned, ["Actual"] = actual, ["Comment"] = comment
        };
    }
}
