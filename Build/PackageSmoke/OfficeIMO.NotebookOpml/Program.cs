using System.Text;
using OfficeIMO.Notebook;
using OfficeIMO.Notebook.Html;
using OfficeIMO.Notebook.Import;
using OfficeIMO.Notebook.Pdf;
using OfficeIMO.Opml;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Notebook;
using OfficeIMO.Reader.Opml;

const string notebookTitle = "Candidate notebook title";
const string notebookEdit = "Candidate notebook edit";
const string outlineLabel = "Outline\nwith whitespace";
const string feedUrl = "https://example.test/updates.xml";

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddNotebookHandler()
    .AddOpmlHandler()
    .Build();

using var source = new MemoryStream(Encoding.UTF8.GetBytes("# " + notebookTitle + "\n"));
using NotebookDocument imported = NotebookImporter.Load(source, NotebookImportFormat.Quarto).Value;
imported.AddMarkdownCell(notebookEdit);

using var notebookBytes = new MemoryStream();
imported.Save(notebookBytes);
notebookBytes.Position = 0;
using NotebookDocument reopened = NotebookDocument.Load(notebookBytes);
if (reopened.Cells.Count != 2 || reopened.Cells[1].Source != notebookEdit) {
    throw new InvalidOperationException("The packed Notebook importer and writer did not preserve the edited notebook.");
}

using var pdf = reopened.ToPdf();
byte[] pdfBytes = pdf.ToBytes();
if (reopened.ToHtml().IndexOf(notebookTitle, StringComparison.Ordinal) < 0 ||
    pdfBytes.Length < 5 || Encoding.ASCII.GetString(pdfBytes, 0, 5) != "%PDF-") {
    throw new InvalidOperationException("The packed Notebook HTML or PDF export failed.");
}

notebookBytes.Position = 0;
OfficeDocumentReadResult notebookRead = await reader.ReadDocumentAsync(notebookBytes, "candidate.ipynb");
if (!notebookRead.Chunks.Any(chunk => chunk.Text.IndexOf(notebookEdit, StringComparison.Ordinal) >= 0)) {
    throw new InvalidOperationException("The packed Notebook Reader omitted the edited cell.");
}

const string outlineSource = "<opml version=\"2.0\"><head><title>Before</title></head><body>" +
    "<outline text=\"Outline&#xA;with whitespace\"><outline text=\"Updates\" type=\"rss\" " +
    "xmlUrl=\"https://example.test/updates.xml\"/></outline></body></opml>";
OpmlDocument outline = OpmlDocument.Parse(outlineSource);
outline.Head.Title = "After";
using var outlineBytes = new MemoryStream(outline.ToBytes());
OpmlDocument reopenedOutline = OpmlDocument.Load(outlineBytes);
if (reopenedOutline.Head.Title != "After" || reopenedOutline.Outlines.Single().Text != outlineLabel ||
    reopenedOutline.Outlines.Single().Children.Single().XmlUrl != feedUrl) {
    throw new InvalidOperationException("The packed OPML writer changed the unrelated outline or subscription.");
}

outlineBytes.Position = 0;
OfficeDocumentReadResult outlineRead = await reader.ReadDocumentAsync(outlineBytes, "candidate.opml");
if (outlineRead.Kind != ReaderInputKind.Opml || !outlineRead.Links.Any(link => link.Uri == feedUrl)) {
    throw new InvalidOperationException("The packed OPML Reader omitted the subscription.");
}

Console.WriteLine($"Notebook and OPML package consumers passed on {System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription}.");
