using OfficeIMO.OfficeLook;

string? output = null;
for (int index = 0; index + 1 < args.Length; index++) {
    if (args[index] == "--output") output = args[index + 1];
}
if (output == null) {
    Console.Error.WriteLine("Usage: --output <folder>");
    return 2;
}

var book = new LookBook(Path.GetFullPath(output));
foreach ((string name, Action<LookBook> write) in new (string, Action<LookBook>)[] { ("Word", WordLook.Write), ("Excel", ExcelLook.Write), ("PowerPoint", PowerPointLook.Write) }) {
    try {
        write(book);
    } catch (Exception exception) {
        book.Problem($"{name}: {exception.Message}");
    }
}
File.WriteAllText(book.PathFor("pages.md"), book.ToMarkdown());
Console.WriteLine($"{book.Pages.Count} pages in {book.Pages.Select(page => page.File).Distinct().Count()} files.");
foreach (string failure in book.Failures) Console.Error.WriteLine(failure);
return book.Failures.Count == 0 ? 0 : 1;
