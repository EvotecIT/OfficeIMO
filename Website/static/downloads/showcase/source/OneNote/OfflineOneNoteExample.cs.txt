using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Reader.OneNote;

namespace OfficeIMO.Examples.OneNote;

internal static class OfflineOneNoteExample {
    internal static void Example(string folderPath) {
        var section = global::OfficeIMO.OneNote.OneNoteSection.Create();
        section.Name = "Offline planning";
        var page = new global::OfficeIMO.OneNote.OneNotePage { Title = "Release checklist" };

        var introduction = new global::OfficeIMO.OneNote.OneNoteParagraph();
        var bold = new global::OfficeIMO.OneNote.OneNoteTextRun { Text = "OfficeIMO OneNote" };
        bold.Style.Bold = true;
        introduction.Runs.Add(bold);
        introduction.Runs.Add(new global::OfficeIMO.OneNote.OneNoteTextRun { Text = " works entirely offline." });
        var decorated = new global::OfficeIMO.OneNote.OneNoteTextRun { Text = " Native strike, underline, and x2 script." };
        decorated.Style.FontFamily = "Aptos";
        decorated.Style.FontSize = OfficeLength.Points(12);
        decorated.Style.Color = OfficeColor.FromRgb(0x70, 0x30, 0xA0);
        decorated.Style.Underline = true;
        decorated.Style.Strikethrough = true;
        decorated.Style.Superscript = true;
        decorated.TransformTextCase(global::OfficeIMO.Drawing.OfficeTextCase.TitleCase);
        introduction.Runs.Add(decorated);
        page.DirectContent.Add(introduction);

        var item = new global::OfficeIMO.OneNote.OneNoteParagraph {
            List = new global::OfficeIMO.OneNote.OneNoteListInfo { Ordered = false, Level = 0 }
        };
        item.Runs.Add(new global::OfficeIMO.OneNote.OneNoteTextRun { Text = "Validate the packed artifact" });
        item.Tags.Add(new global::OfficeIMO.OneNote.OneNoteTag {
            Label = "To Do",
            ActionItemType = 0,
            IsCheckable = true
        });
        page.DirectContent.Add(item);
        section.AddPage(page);

        string sectionPath = Path.Combine(folderPath, "OfficeIMO-OneNote.one");
        section.Save(sectionPath);
        global::OfficeIMO.OneNote.OneNoteSection reopened = global::OfficeIMO.OneNote.OneNoteSection.Load(sectionPath);

        File.WriteAllText(Path.Combine(folderPath, "OfficeIMO-OneNote.md"), reopened.ToMarkdown().ToMarkdown());
        reopened.SaveAsHtml(Path.Combine(folderPath, "OfficeIMO-OneNote.html"));
        reopened.SaveAsPdf(Path.Combine(folderPath, "OfficeIMO-OneNote.pdf"));

        using var notebook = global::OfficeIMO.OneNote.OneNoteNotebook.Create(Path.Combine(folderPath, "OfficeIMO-OneNote.onepkg"));
        notebook.Name = "OfficeIMO Offline Notebook";
        notebook.AddSection(reopened);
        notebook.Save();

        global::OfficeIMO.Reader.OfficeDocumentReader readerFacade = new global::OfficeIMO.Reader.OfficeDocumentReaderBuilder()
            .AddOneNoteHandler()
            .Build();
        global::OfficeIMO.Reader.OfficeDocumentReadResult reader = readerFacade.ReadDocument(sectionPath);
        File.WriteAllLines(Path.Combine(folderPath, "OfficeIMO-OneNote-reader.txt"), reader.Chunks.Select(chunk => chunk.Markdown ?? chunk.Text));

        Console.WriteLine("    OneNote: wrote .one, .onepkg, Markdown, HTML, PDF, and Reader projection artifacts.");
    }
}
