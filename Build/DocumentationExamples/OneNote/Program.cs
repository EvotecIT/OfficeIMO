#region QuickStart
using OfficeIMO.OneNote;

using var section = OneNoteSection.Create("Planning.one");
section.Name = "Planning";
var page = new OneNotePage { Title = "Release checklist" };
var item = new OneNoteParagraph {
    List = new OneNoteListFormat { Ordered = false, Level = 0 }
};
item.AddRun(new OneNoteTextRun { Text = "Validate the packaged artifact" });
page.AddDirectContent(item);
section.AddPage(page);

section.Save();
#endregion
