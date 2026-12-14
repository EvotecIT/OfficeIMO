---
title: "Convert Word to HTML and HTML to Word"
description: "Convert DOCX to HTML, build Word documents from HTML, and add HTML content to the body, headers, and footers of an existing document with OfficeIMO.Word.Html."
order: 70
packages:
  - OfficeIMO.Word.Html
cmdlets:
  - Convert-OfficeDocument
  - New-OfficeWordHtmlOptions
  - New-OfficeHtmlWordOptions
commands:
  - officeimo convert
search_terms:
  - docx to html
  - html to docx
  - word to html
  - html to word
  - add html to word
verified: 2026-11-14
---

`OfficeIMO.Word.Html` converts in both directions. `ToHtml` and `SaveAsHtml` turn a `WordDocument` into HTML; `HtmlConversionDocument.Parse(html).ToWord()` builds a Word document from HTML; `AddHtml` inserts HTML into an existing document. HTML parsing uses AngleSharp. Check the output against your own fidelity needs when layouts are complex.

## Convert a Word document to HTML

`ToHtml` is an in-memory conversion. `SaveAsHtml` and `SaveAsHtmlAsync` write to a file or stream and return a conversion report.

### C#

```csharp
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

using WordDocument document = WordDocument.Load("report.docx");

string html = document.ToHtml();
Console.WriteLine(html.Length);

document.SaveAsHtml("report.html");
await document.SaveAsHtmlAsync("report-async.html");

using var stream = new MemoryStream();
document.SaveAsHtml(stream);
```

### PowerShell

```powershell
Convert-OfficeDocument -Path .\report.docx -To Html -OutputPath .\report.html
```

### CLI

```sh
officeimo convert report.docx report.html
```

## Control the HTML output

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

using WordDocument document = WordDocument.Load("report.docx");

document.SaveAsHtml("report.html", new WordHtmlExportOptions {
    DocumentOutput = { Title = "Quarterly report" },
    Style = OfficeVisualThemeKind.Report,
    ImageExportMode = OfficeImageExportMode.Files
});
```

The page is complete and styled by default, with the document's fonts, lists and spacing, and images embedded. `OfficeImageExportMode.Files` writes the images to `report.assets` beside the page instead.

### PowerShell

```powershell
$options = New-OfficeWordHtmlOptions -Style Report -ImageExportMode Files
Convert-OfficeDocument -Path .\report.docx -To Html -OutputPath .\report.html -Options $options
```

## Create a Word document from HTML

### C#

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

string html = """
    <h1>Report Title</h1>
    <p>This is a <strong>bold</strong> and <em>italic</em> paragraph.</p>
    <table>
        <tr><th>Name</th><th>Value</th></tr>
        <tr><td>Alpha</td><td>100</td></tr>
        <tr><td>Beta</td><td>200</td></tr>
    </table>
    """;

HtmlConversionDocument source = HtmlConversionDocument.Parse(html);

using WordDocument document = source.ToWord(new HtmlWordExportOptions {
    FontFamily = "Calibri",
    IncludeListStyles = true,
    BasePath = AppContext.BaseDirectory
});
document.Save("from-html.docx");
```

`HtmlWordExportOptions.CreateTrustedDocumentProfile()` returns options for HTML you trust, and `ToWordAsync` loads external resources asynchronously:

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

HtmlConversionDocument source = HtmlConversionDocument.Parse(File.ReadAllText("page.html"));
HtmlWordExportOptions options = HtmlWordExportOptions.CreateTrustedDocumentProfile();

using WordDocument document = (await source.ToWordAsync(options)).Value;
document.Save("page.docx");
```

### PowerShell

```powershell
$options = New-OfficeHtmlWordOptions -StylesheetPath .\report.css
Convert-OfficeDocument -Path .\report.html -To Word -OutputPath .\report.docx -Options $options
```

### CLI

```sh
officeimo convert report.html report.docx
```

## Add HTML to an existing document

`AddHtml` appends HTML-sourced content to the body, a table cell, a header, or a footer, and returns the new elements. Each method has an async counterpart.

### C#

```csharp
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

using WordDocument document = WordDocument.Create("mixed.docx");
document.AddParagraph("Native OfficeIMO paragraph");
document.AddHtml("<p>This came from <strong>HTML</strong>.</p>");

WordSection section = document.Sections[0];

section.PageSetup.Header.AddHtml(
    HtmlConversionDocument.Parse("<p style='text-align: center;'>Company Header</p>"),
    section: section);
await section.PageSetup.Footer.AddHtmlAsync(
    HtmlConversionDocument.Parse("<p style='font-size: 8pt; color: gray;'>Confidential</p>"),
    section: section);

document.Save();
```

### Keep the document's styles

When you add HTML to a template, three options keep the imported content on the template's styles instead of the formatting carried by the HTML:

- `DefaultParagraphStyleId` styles body paragraphs that get no heading, list, quote, definition or class style. It takes a style identifier or name. The document must define it unless it is an OfficeIMO built-in paragraph style; otherwise the import throws `InvalidOperationException` before the document changes.
- `PreferDocumentStyles` maps a CSS class to the document's paragraph style with that identifier or name, and keeps the own style of paragraphs inside a block quote.
- `IgnoreCssFormatting` stops inline CSS, stylesheets and `FontFamily` from becoming direct font, size, color, spacing, indentation, alignment, border or shading. Structural CSS (`display`, `visibility`, `white-space`, page breaks, direction, list markers and sizes) still applies, as do bold, italic, code, highlights and links from the HTML elements.

```csharp
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

using WordDocument document = WordDocument.Load("template.docx");
document.AddHtml(
    "<h1 style=\"font-family: Arial\">Report</h1><p style=\"color: red\">Body</p><p class=\"Note\">Note</p>",
    new HtmlWordExportOptions {
        PreferDocumentStyles = true,
        DefaultParagraphStyleId = "Body Text",
        IgnoreCssFormatting = true
    });
document.Save("report.docx");
```

```powershell
$options = New-OfficeHtmlWordOptions -PreferDocumentStyles -DefaultParagraphStyle 'Body Text' -IgnoreCssFormatting
```

Built-in styles are found by their built-in name rather than their identifier. Word localizes the identifier, so a French template stores `heading 1` as `Titre1` and `Quote` as `Citation`. Headings, block quotes and captions use those definitions instead of adding English duplicates, and a class style on `dt` or `dd` wins over the definition-list styles. A block quote gets a direct indent only when neither the document's quote style nor a class style formats it.

## Supported HTML elements and CSS

| HTML element | Word result |
|---|---|
| `h1` to `h6` | Heading1 to Heading6 paragraph styles |
| `p` | Normal paragraph |
| `strong`, `b` | Bold |
| `em`, `i` | Italic |
| `u` | Underline |
| `s`, `del` | Strikethrough |
| `table`, `tr`, `td`, `th` | Word table |
| `ul`, `ol`, `li` | Bulleted and numbered lists |
| `img` | Inline image |
| `a` | Hyperlink |
| `br` | Line break |
| `hr` | Horizontal rule |
| `code`, `pre` | Monospace text |

CSS `font-family`, `font-size`, `font-weight`, `font-style`, `text-align`, `color`, `background-color`, and `text-decoration` map to the matching Word run and paragraph formatting.
