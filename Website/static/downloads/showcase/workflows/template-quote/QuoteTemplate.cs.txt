using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds a quote template with priced lines and an acceptance block, then fills one quote.</summary>
internal static class QuoteTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WordTemplateLayout(path, "Quote", "Quote [QuoteNumber]");
        layout.Columns([60, 40],
            ["Name|[Company]", "Quiet|[CompanyAddress]", "Quiet|[CompanyContact]"],
            ["Kind|Quote"]);
        layout.Panel([46, 27, 27],
            ["Label|PREPARED FOR", "Detail|[Client]", "Quiet|[ClientContact]"],
            ["Label|QUOTE NUMBER", "Detail|[QuoteNumber]"],
            ["Label|DATE", "Detail|[QuoteDate]", "Label|VALID UNTIL", "Detail|[ValidUntil]"]);
        layout.Add("Section", "[Subject]");
        layout.Add("Text", "[Introduction]");
        layout.Rows([49, 13, 19, 19], ["Description", "Quantity", "Unit price", "Amount"],
            ["[Item]", "[Quantity]", "[UnitPrice]", "[Amount]"], right: 1);
        layout.Totals([52, 26, 22], ["Subtotal", "[Subtotal]"], ["Tax ([TaxRate])", "[Tax]"], ["Total", "[Currency] [Total]"]);
        layout.Add("Section", "Delivery and terms");
        layout.Add("Text", "[Delivery]");
        layout.Add("Text", "[Terms]");
        layout.Add("Section", "Acceptance");
        layout.Add("Text", "Sign and return this page to accept the quote as described above.");
        layout.Signatures("Name and signature", "Date");
        layout.Document.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.docx");
        CreateTemplate(template);

        using WordDocument quote = WordDocument.Load(template);
        WordMailMerge.ExecuteTableRows(quote.Tables[2], 1, [
            Line("Site survey and access plan", "1", "480.00", "480.00"),
            Line("Oak shelving unit, 240 cm, fitted", "4", "615.00", "2,460.00"),
            Line("Desk with cable tray", "6", "390.00", "2,340.00")
        ]);
        WordMailMerge.Execute(quote, new Dictionary<string, string> {
            ["Company"] = "Cedar Workshop",
            ["CompanyAddress"] = "3 Timber Yard, 5000 Odense, Denmark",
            ["CompanyContact"] = "hello@cedarworkshop.example",
            ["Client"] = "Northwind Traders",
            ["ClientContact"] = "Sofia Lind, office manager",
            ["QuoteNumber"] = "Q-2026-038",
            ["QuoteDate"] = "12 October 2026",
            ["ValidUntil"] = "11 November 2026",
            ["Subject"] = "Shelving and desks for the Aarhus office",
            ["Introduction"] = "This quote covers the survey, the furniture and fitting it on site. It follows the measurements we took together on 6 October.",
            ["Currency"] = "EUR",
            ["Subtotal"] = "5,280.00",
            ["TaxRate"] = "25%",
            ["Tax"] = "1,320.00",
            ["Total"] = "6,600.00",
            ["Delivery"] = "Fitting takes two days and starts within four weeks of acceptance.",
            ["Terms"] = "Half is due on acceptance and half when the work is finished. Changes to the scope are quoted separately."
        });
        quote.Save(Path.Combine(folder, "example.docx"));

        static Dictionary<string, string> Line(string item, string quantity, string price, string amount) =>
            new() { ["Item"] = item, ["Quantity"] = quantity, ["UnitPrice"] = price, ["Amount"] = amount };
    }
}
