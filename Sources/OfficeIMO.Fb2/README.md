# OfficeIMO.Fb2

Read FictionBook 2 from an `.fb2` file or an `.fb2.zip` archive with one book.
The reader builds an EPUB publication from the title and author metadata, body
sections, notes, links and embedded images.

Install the package from NuGet.

```sh
dotnet add package OfficeIMO.Fb2
```

```csharp
using OfficeIMO.Epub;
using OfficeIMO.Fb2;

Fb2Document book = Fb2Document.Load("book.fb2.zip");
EpubPublication epub = book.ToEpub(new EpubConversionOptions {
    OnReport = report => Console.WriteLine($"{report.Diagnostics.Count} diagnostics")
});
epub.Save("book.epub");
```

The report's diagnostics list omitted or approximated content. `Fb2LoadOptions` sets
the source name and input limit when loading from a stream.
`OfficeIMO.Reader.All` supplies the rich Reader projection. The Workflows package
and the CLI can also convert the book to DOCX, PDF, HTML or Markdown.

```sh
officeimo convert book.fb2.zip book.docx
```

[Supported features and limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Fb2/SUPPORT.md)
