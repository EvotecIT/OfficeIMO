// dotnet add package OfficeIMO.Invoicing.Pdf
using OfficeIMO;
using OfficeIMO.Invoicing;
using OfficeIMO.Invoicing.Pdf;
using OfficeIMO.Pdf;

var invoice = new Invoice {
    Number = "2026-0148",
    IssueDate = new DateTime(2026, 11, 3),
    DueDate = new DateTime(2026, 11, 17),
    Currency = "EUR",
    BuyerReference = "MARLOW-DESIGN",
    PaymentTerms = "Payment due within 14 days. Use the invoice number as the transfer reference.",
    Seller = new InvoiceParty {
        Name = "Pine & Fjord Studio GmbH",
        ElectronicAddress = new InvoiceIdentifier("accounts@pinefjord.example", "EM"),
        Address = new InvoiceAddress { Line1 = "Fischmarkt 12", City = "Bremen", PostCode = "28195", CountryCode = "DE" }
    },
    Buyer = new InvoiceParty {
        Name = "Marlow Outdoor GmbH",
        ElectronicAddress = new InvoiceIdentifier("invoices@marlow.example", "EM"),
        Address = new InvoiceAddress { Line1 = "Kaistraße 18", City = "Hamburg", PostCode = "20457", CountryCode = "DE" }
    }
};
invoice.Seller.AddTaxRegistration(new InvoiceTaxRegistration("DE123456789", InvoiceTaxRegistration.VatScheme));
invoice.AddPayment(new InvoicePayment {
    MeansCode = "58", // SEPA credit transfer
    MeansText = "SEPA credit transfer",
    Reference = invoice.Number,
    Account = new InvoiceBankAccount { Identifier = "DE89370400440532013000", Name = "Pine & Fjord Studio GmbH" }
});

// C62 counts pieces, HUR counts hours.
AddLine("Brand workshop", "Two sessions with the product team", 16, "HUR", 80m);
AddLine("Website design", "Home, product and checkout pages", 48, "HUR", 80m);
AddLine("Printed lookbook", "48 pages, uncoated paper", 250, "C62", 6.40m);
InvoiceCalculator.UpdateDeclaredAmounts(invoice);

// EN 16931 is the profile most Factur-X and ZUGFeRD receivers expect.
var contract = new InvoiceXmlOptions {
    Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2,
    Syntax = InvoiceSyntax.Cii,
    Profile = InvoiceProfile.En16931
};
InvoicePdfLayoutOptions layout = InvoicePdfLayoutOptions.ForCultures("en-GB");
layout.CompactDetails = true;
layout.Theme = InvoicePdfTheme.Modern(OfficeColor.Parse("#1F7A63"));

PdfInvoiceDocument document = PdfInvoiceDocument.Create(invoice, contract, layout);
OfficeLength margin = OfficeLength.Points(44);
document.SaveAsPdf("pdf-branded-invoice.pdf", new InvoicePdfExportOptions {
    PdfOptions = new PdfCreateOptions {
        PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = margin, Top = margin, Right = margin, Bottom = margin } }
    }
});

// The PDF already carries this XML. Save it on its own when a system asks for it.
File.WriteAllBytes("pdf-branded-invoice.xml", document.ToXmlBytes());

void AddLine(string name, string description, decimal quantity, string unit, decimal price) => invoice.AddLine(new InvoiceLine {
    Id = (invoice.Lines.Count + 1).ToString(),
    Name = name,
    Description = description,
    Quantity = quantity,
    UnitCode = unit,
    UnitPrice = price,
    Tax = new InvoiceTaxCategory { Code = "S", Rate = 19m }
});
