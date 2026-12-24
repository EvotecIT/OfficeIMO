using OfficeIMO.Word;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>Builds an invoice template with merge fields, then fills one invoice from structured values.</summary>
internal static class InvoiceTemplate {
    internal static void CreateTemplate(string path) {
        using var layout = new WordTemplateLayout(path, "Invoice", "Invoice [InvoiceNumber]");
        layout.Columns([60, 40],
            ["Name|[Company]", "Quiet|[CompanyAddress]", "Quiet|[CompanyContact]"],
            ["Kind|Invoice"]);
        layout.Panel([46, 27, 27],
            ["Label|BILL TO", "Detail|[Client]", "Quiet|[ClientAddress]"],
            ["Label|INVOICE NUMBER", "Detail|[InvoiceNumber]", "Label|YOUR REFERENCE", "Detail|[Reference]"],
            ["Label|INVOICE DATE", "Detail|[InvoiceDate]", "Label|DUE DATE", "Detail|[DueDate]"]);
        layout.Rows([49, 13, 19, 19], ["Description", "Quantity", "Unit price", "Amount"],
            ["[Item]", "[Quantity]", "[UnitPrice]", "[Amount]"], right: 1);
        layout.Totals([52, 26, 22], ["Subtotal", "[Subtotal]"], ["Tax ([TaxRate])", "[Tax]"], ["Total due", "[Currency] [Total]"]);
        layout.Add("Section", "Payment");
        layout.Add("Text", "[PaymentDetails]");
        layout.Add("Quiet", "[Notes]");
        layout.Document.Save();
    }

    internal static void Create(string folder) {
        string template = Path.Combine(folder, "template.docx");
        CreateTemplate(template);

        using WordDocument invoice = WordDocument.Load(template);
        // The third table has one row of fields, which is repeated for every line of the invoice.
        WordMailMerge.ExecuteTableRows(invoice.Tables[2], 1, [
            Line("Discovery workshop, two days", "2", "950.00", "1,900.00"),
            Line("Request form and approval flow", "1", "3,200.00", "3,200.00"),
            Line("Training session for the support team", "3", "420.00", "1,260.00")
        ]);
        WordMailMerge.Execute(invoice, new Dictionary<string, string> {
            ["Company"] = "Alder & Finch Studio",
            ["CompanyAddress"] = "14 Harbour Lane, 2100 Copenhagen, Denmark",
            ["CompanyContact"] = "accounts@alderfinch.example",
            ["Client"] = "Northwind Traders",
            ["ClientAddress"] = "8 Mill Road, 8000 Aarhus, Denmark",
            ["InvoiceNumber"] = "2026-0147",
            ["Reference"] = "PO 4471",
            ["InvoiceDate"] = "5 October 2026",
            ["DueDate"] = "4 November 2026",
            ["Currency"] = "EUR",
            ["Subtotal"] = "6,360.00",
            ["TaxRate"] = "25%",
            ["Tax"] = "1,590.00",
            ["Total"] = "7,950.00",
            ["PaymentDetails"] = "Please pay by bank transfer to Example Bank, account 0000 000000, and quote the invoice number.",
            ["Notes"] = "Questions about this invoice are welcome at the address above."
        });
        invoice.Save(Path.Combine(folder, "example.docx"));

        static Dictionary<string, string> Line(string item, string quantity, string price, string amount) =>
            new() { ["Item"] = item, ["Quantity"] = quantity, ["UnitPrice"] = price, ["Amount"] = amount };
    }
}
