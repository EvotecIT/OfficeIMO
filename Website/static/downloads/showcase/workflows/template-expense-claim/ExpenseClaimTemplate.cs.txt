namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds an expense claim template that works out what to repay, then fills one claim.</summary>
internal static class ExpenseClaimTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WorkbookTemplateLayout(path, "Expense claim", "Expenses",
            new WorkbookColumn("Date", "{{Date:date}}", 18),
            new WorkbookColumn("Description", "{{Description}}", 36),
            new WorkbookColumn("Category", "{{Category}}", 20),
            new WorkbookColumn("Receipt", "{{Receipt}}", 14),
            new WorkbookColumn("Amount", "{{Amount:number}}", 16, right: true));
        layout.Fact("Name", "A3", "B3", "{{Name}}");
        layout.Fact("Purpose", "A4", "B4", "{{Purpose}}");
        layout.Fact("Claim date", "C3", "D3", "{{ClaimDate:date}}");
        layout.Fact("Currency", "C4", "D4", "{{Currency}}");
        layout.Total("Total spent", "A", "SUM(Expenses[Amount])", "#,##0.00");
        layout.Total("Paid in advance", "B", null, "#,##0.00", "{{Advance:number}}");
        layout.Total("To repay", "C", "A7-N(B7)", "#,##0.00");
        layout.Save();
    }

    internal static void Create(string folder) {
        CreateTemplate(Path.Combine(folder, "template.xlsx"));
        WorkbookTemplateLayout.Fill(folder, new Dictionary<string, object?> {
            ["Name"] = "Sofia Lind",
            ["Purpose"] = "Workshop in Copenhagen",
            ["ClaimDate"] = new DateTime(2026, 10, 9),
            ["Currency"] = "EUR",
            ["Advance"] = 100
        }, [
            Entry(6, "Return train, Aarhus to Copenhagen", "Travel", "R-01", 112.40),
            Entry(6, "Hotel, one night", "Accommodation", "R-02", 138.00),
            Entry(6, "Dinner", "Meals", "R-03", 27.50),
            Entry(7, "Airport bus", "Travel", "R-04", 9.20),
            Entry(7, "Printed handouts for the workshop", "Materials", "R-05", 18.75)
        ]);

        static IDictionary<string, object?> Entry(int day, string description, string category, string receipt, double amount) => new Dictionary<string, object?> {
            ["Date"] = new DateTime(2026, 10, day), ["Description"] = description, ["Category"] = category, ["Receipt"] = receipt, ["Amount"] = amount
        };
    }
}
