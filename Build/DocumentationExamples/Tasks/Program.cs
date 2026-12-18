// Task examples shown on the officeimo.com task pages (Website/data/reference_navigation.json names each region).
// Each region except Print runs as written in the documentation examples workflow, after the files it reads exist.
using OfficeIMO;
using OfficeIMO.Archives;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Printing;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Word;

using (var seed = WordDocument.Create("Offer-template.docx")) {
    seed.AddParagraph("Offer for {{Customer}}");
    seed.AddParagraph("Valid until {{ValidUntil}}");
    seed.Save();
}
using (var seed = WordDocument.Create("Contract-v1.docx")) {
    seed.AddParagraph("Payment is due within 30 days.");
    seed.Save();
}
using (var seed = WordDocument.Create("Contract-v2.docx")) {
    seed.AddParagraph("Payment is due within 14 days.");
    seed.Save();
}
using (var seed = ExcelDocument.Create("Orders.xlsx")) {
    seed.AddSheet("Orders").AddTable(new[] { new Order("Contoso", 1200m), new Order("Fabrikam", 860m) });
    seed.Save();
}
Directory.CreateDirectory("site");
File.WriteAllText("site/index.html", "<h1>Status</h1>");

#region FillWordTemplate
using (WordDocument offer = WordDocument.Load("Offer-template.docx")) {
    WordTemplateResult filled = WordTemplate.Apply(offer, new Dictionary<string, object?> {
        ["Customer"] = "Northwind Traders",
        ["ValidUntil"] = "31 January"
    });
    offer.Save("Offer-Northwind.docx");
    Console.WriteLine($"Missing values: {filled.MissingValueNames.Count}");
}
#endregion

#region CompareWord
WordComparisonResult comparison = WordDocumentComparer.Compare("Contract-v1.docx", "Contract-v2.docx", "Contract-redline.docx");
Console.WriteLine($"{comparison.Findings.Count} differences");
#endregion

#region ReadExcel
using (ExcelDocument workbook = ExcelDocument.Load("Orders.xlsx")) {
    foreach (Order order in workbook.Sheets[0].RowsAs<Order>()) {
        Console.WriteLine($"{order.Customer}: {order.Total}");
    }
}
#endregion

#region ConvertToPdf
OfficeConversionReport report = OfficeConverter.Convert("Offer-Northwind.docx", "Offer-Northwind.pdf");
Console.WriteLine($"{report.OutputPath}: {report.Diagnostics.Count} diagnostics");
#endregion

if (args is ["print"]) {
    await Print();
    return;
}

#region ExtractContent
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
foreach (ReaderChunk chunk in reader.Enumerate("Offer-Northwind.pdf")) {
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
}
#endregion

#region Archives
using (ArchiveWriter writer = ArchiveWriter.Create("site.zip", ArchiveFormat.Zip)) {
    foreach (ArchiveWriteEntry entry in ArchiveWriteEntry.FromDirectory("site")) {
        writer.Add(entry);
    }
    writer.Complete();
}

using (ArchiveReader archive = ArchiveReader.Open("site.zip")) {
    foreach (ArchiveEntry entry in archive.Entries) {
        Console.WriteLine($"{entry.Path}: {entry.Length} bytes");
    }
}

ArchiveExtractionResult extracted = ArchiveReader.Extract("site.zip", "site-copy");
Console.WriteLine($"Extracted {extracted.Files.Count} files");
#endregion

#region RemoveHiddenData
// The default categories keep tracked changes, hidden content, attachments and provenance; select them explicitly.
var hiddenDataOptions = new OfficeHiddenDataOptions {
    Kinds = OfficeHiddenDataKinds.All,
    TrackedChanges = OfficeTrackedChangesAction.AcceptAll
};
OfficeHiddenDataReport cleaned = OfficeDocument.RemoveHiddenData("Offer-Northwind.docx", "Offer-Northwind-clean.docx", hiddenDataOptions);
foreach (OfficeHiddenDataFinding finding in cleaned.Findings.Where(finding => finding.Outcome == OfficeHiddenDataOutcome.Retained)) {
    Console.WriteLine($"Still in the file: {finding.Kind} at {finding.Location} ({finding.Reason})");
}
#endregion

// Compiled with the other regions, but run only on request, because it prints on real printers.
static async Task Print() {
#region Print
var printers = new PrintService();

// Print on the default printer.
await printers.PrintAsync(PrintRequest.FromFile("Offer-Northwind.pdf"));

// Choose a printer and layout, look at the first sheet and check the settings, then print.
PrintRequest request = PrintRequest.FromFile("Offer-Northwind.pdf", "Office printer");
request.Layout.PagesPerSheet = 2;
request.Delivery.Duplex = PrintDuplex.LongEdge;

PreparedPrint prepared = await printers.PrepareAsync(request);
File.WriteAllBytes("Offer-sheet-1.png", prepared.Job.RenderSheet(1, dpi: 96).ToBytes());

PrintPreflight check = await prepared.PreflightAsync();
if (check.CanSubmit) {
    PrintResult result = await prepared.SubmitAsync();
    Console.WriteLine($"Submitted job {result.Submission.JobId}");
}
#endregion
}

#region ReadExcel.Types
record Order(string Customer, decimal Total) {
    public Order() : this("", 0m) { }
}
#endregion
