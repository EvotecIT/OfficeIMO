using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Workflows;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a relational Access database with a query and a grouped report, then exports the report.</summary>
internal static class EquipmentLoans {
    internal static void Create(string folder) {
        using AccessDocument database = AccessDocument.Create(new AccessCreateOptions { DatabaseTitle = "Equipment loans" });

        AccessTable people = database.Tables.Add("People");
        AccessColumn personId = people.Columns.AddAutoNumber("PersonId");
        people.Columns.Add("FullName", AccessDataType.ShortText, maxLength: 80);
        people.Indexes.AddPrimaryKey("PK_People", "PersonId");

        AccessTable loans = database.Tables.Add("Loans");
        loans.Columns.AddAutoNumber("LoanId");
        AccessColumn borrower = loans.Columns.Add("PersonId", AccessDataType.Int32);
        AccessColumn category = loans.Columns.Add("Category", AccessDataType.ShortText, maxLength: 40);
        AccessColumn item = loans.Columns.Add("Item", AccessDataType.ShortText, maxLength: 80);
        AccessColumn due = loans.Columns.Add("Due", AccessDataType.DateTime);
        AccessColumn days = loans.Columns.Add("Days", AccessDataType.Int32);
        loans.Indexes.AddPrimaryKey("PK_Loans", "LoanId");

        foreach (string name in new[] { "Amira Haddad", "Jonas Berg", "Lucia Romano" })
            people.AppendRow(new AccessRowValues { ["FullName"] = name });

        var open = new (int Person, string Category, string Item, DateTime Due, int Days)[] {
            (1, "Camera", "Mirrorless body A7", new(2026, 10, 9), 7),
            (2, "Camera", "Tripod 190", new(2026, 10, 12), 10),
            (1, "Laptop", "Travel laptop 14", new(2026, 10, 16), 14),
            (3, "Laptop", "Workstation 16", new(2026, 10, 30), 28),
            (2, "Projector", "Short throw projector", new(2026, 10, 7), 2),
            (3, "Projector", "Screen 100 inch", new(2026, 10, 7), 2)
        };
        AccessRowValues[] rows = open.Select(loan => new AccessRowValues {
            ["PersonId"] = loan.Person, ["Category"] = loan.Category, ["Item"] = loan.Item, ["Due"] = loan.Due, ["Days"] = loan.Days
        }).ToArray();
        foreach (AccessRowValues row in rows) loans.AppendRow(row);

        // Access enforces the relationship, and the query asks for a category each time it opens.
        database.Relationships.Add("PeopleLoans", personId, borrower);
        database.Queries.Add("LoansByCategory", new AccessSelect(item, due, days).WhereEqual(category, "WhichCategory").OrderBy(due));

        var layout = new AccessDesign("Equipment loans", OfficeLength.Inches(6.5), OfficeLength.Inches(0.28))
            .ReportSections(headerHeight: OfficeLength.Inches(0.5), footerHeight: OfficeLength.Inches(0.4))
            .Label("Heading", "Equipment on loan", AccessBounds.Inches(0.1, 0.08, 4, 0.3), AccessSection.ReportHeader)
            .CalculatedTextBox("AllLoans", AccessExpression.Parse("=\"Items on loan: \" & Count([Item])"),
                AccessBounds.Inches(0.1, 0.1, 3, 0.25), AccessSection.ReportFooter)
            .GroupBy(category, headerHeight: OfficeLength.Inches(0.35), footerHeight: OfficeLength.Inches(0.35))
            .OrderBy(due)
            .TextBox("CategoryName", category, AccessBounds.Inches(0.1, 0.07, 3, 0.25), AccessSection.GroupHeader)
            .TextBox("ItemName", item, AccessBounds.Inches(0.4, 0.02, 3, 0.24))
            .TextBox("DueDate", due, AccessBounds.Inches(3.6, 0.02, 1.4, 0.24))
            .TextBox("LoanDays", days, AccessBounds.Inches(5.2, 0.02, 1, 0.24))
            .Label("LongestLabel", "Longest loan in days", AccessBounds.Inches(3.6, 0.05, 1.6, 0.24), AccessSection.GroupFooter)
            .CalculatedTextBox("Longest", AccessExpression.Parse("=Max([Days])"),
                AccessBounds.Inches(5.2, 0.05, 1, 0.24), AccessSection.GroupFooter);
        database.Reports.Add("LoansReport", layout);
        database.Save(Path.Combine(folder, "example.accdb"));

        // Supply the rows for the report; OfficeIMO lays out the pages without Access.
        AccessReportPlan plan = database.Reports["LoansReport"].PrepareReport();
        AccessReportPage[] pages = plan.Paginate(plan.SortRows(rows, maxRows: 1000),
            new AccessReportPageSettings(OfficePageSizes.A5.Landscape(), OfficeLength.Inches(0.5))).ToArray();
        pages.SaveAsPdf(Path.Combine(folder, "preview.pdf"));
    }
}
