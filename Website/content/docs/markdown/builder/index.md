---
title: Build Markdown Documents in Code
description: Write Markdown files from code with headings, formatted paragraphs, lists, task lists, tables, code blocks, callouts, images, details and front matter.
order: 41
search_terms:
  - markdown builder
  - generate markdown
  - markdown table from objects
  - write md file
  - markdown report
packages:
  - OfficeIMO.Markdown
cmdlets:
  - New-OfficeMarkdown
  - Add-OfficeMarkdownHeading
  - Add-OfficeMarkdownParagraph
  - Add-OfficeMarkdownList
  - Add-OfficeMarkdownTaskList
  - Add-OfficeMarkdownTable
  - Add-OfficeMarkdownCode
  - Add-OfficeMarkdownCallout
  - Add-OfficeMarkdownFrontMatter
  - Add-OfficeMarkdownTableOfContents
limits: Builder lists are flat; nested lists come from parsing Markdown text or adding ListItem blocks to the model directly.
verified: 2026-11-14
---

`MarkdownDocument` has two ways to add content. The chaining methods (`H1`–`H6`, `Paragraph`, `BulletList`, `NumberedList`, `DefinitionList`, `HorizontalRule`, `Table`, `Code`, `Quote`, `Callout`, `Image`, `Details`) return the document so you can keep chaining. The `Add` methods (`AddHeading`, `AddParagraph`, `AddTable`, `AddList`) return the block they created so you can keep editing it. `ToMarkdown()` writes GitHub-flavored Markdown; `Save(path)` writes it to a file.

In PowerShell, `New-OfficeMarkdown -Path ... { }` runs the content block and saves the file when the block completes.

## Add headings and formatted paragraphs

### C#

```csharp
using OfficeIMO.Markdown;

MarkdownDocument document = MarkdownDocument.Create();
document.AddHeading("Release notes", 1);
document.AddHeading("Highlights", 2);
document.AddParagraph("Plain paragraph text.");
document.AddParagraph(p => p
    .Text("This is ")
    .Bold("important")
    .Text(", this is ")
    .Italic("emphasized")
    .Text(", and this is ")
    .Code("inline code")
    .Text(". See ")
    .Link("the docs", "https://example.com/docs")
    .Text("."));

Console.WriteLine(document.ToMarkdown());
```

### PowerShell

```powershell
New-OfficeMarkdown -Path .\ReleaseNotes.md {
    Add-OfficeMarkdownHeading -Level 1 -Text 'Release notes'
    Add-OfficeMarkdownParagraph {
        Add-OfficeMarkdownText 'Status: '
        Add-OfficeMarkdownText 'Healthy' -Bold
    }
}
```

## Add lists and task lists

### C#

```csharp
using OfficeIMO.Markdown;

string[] features = { "Cross-platform", "No dependencies", "Fluent API" };

MarkdownDocument document = MarkdownDocument.Create();
document.AddHeading("Features", 2);
document.AddList(features);
document.AddHeading("Steps", 2);
document.AddNumberedList(list => list
    .Item("Build")
    .Item("Test")
    .Item("Publish"));
document.AddHeading("Checklist", 2);
document.AddList(list => list
    .ItemTask("Packages published", done: true)
    .ItemTask("Change approved"));
document.AddHeading("Terms", 2);
document.AddDefinitionList(list => list
    .Item("API", "Application Programming Interface")
    .Item("SDK", "Software Development Kit"));

Console.WriteLine(document.ToMarkdown());
```

### PowerShell

```powershell
New-OfficeMarkdown -Path .\Plan.md {
    Add-OfficeMarkdownList -Items 'Cross-platform', 'No dependencies', 'Fluent API'
    Add-OfficeMarkdownList -Items 'Build', 'Test', 'Publish' -Numbered
    Add-OfficeMarkdownTaskList -Items 'Packages published', 'Change approved' -Completed 1
    Add-OfficeMarkdownDefinitionList -Definition @{ API = 'Application Programming Interface'; SDK = 'Software Development Kit' }
}
```

## Add a table

Build rows by hand, or pass objects and let the builder read their properties. `TableAuto` and `MarkdownTableOptions` right-align numeric columns and center date columns.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Markdown;

Product[] products = {
    new("Widget A", 9.99m, 150),
    new("Widget B", 14.99m, 75)
};

MarkdownDocument document = MarkdownDocument.Create();
document.AddHeading("Team", 2);
document.AddTable(table => table
    .Headers("Name", "Role", "Location")
    .Row("Alice", "Developer", "New York")
    .Row("Bob", "Designer", "London")
    .ColumnAlignments(OfficeAlignment.Left, OfficeAlignment.Center, OfficeAlignment.Right));
document.AddHeading("Stock", 2);

TableBlock stock = document.AddTable(products, new MarkdownTableOptions { AlignNumeric = true });
stock.AddRow("Widget C", "4.50", "300");

document.AddHeading("Selected columns", 2);
document.AddTable(products,
    ("Product", p => p.Name),
    ("Price ($)", p => p.Price.ToString("F2")),
    ("In stock", p => p.Stock > 100 ? "Yes" : "Low"));

Console.WriteLine(document.ToMarkdown());

public sealed record Product(string Name, decimal Price, int Stock);
```

### PowerShell

```powershell
$rows = Get-Process | Select-Object -First 5 Name, Id, CPU
New-OfficeMarkdown -Path .\Processes.md {
    Add-OfficeMarkdownHeading -Level 2 -Text 'Top processes'
    Add-OfficeMarkdownTable -InputObject $rows
}

# Or get the table as Markdown text
$markdown = $rows | ConvertTo-OfficeMarkdown
```

## Add code blocks, quotes and callouts

Callouts are written as GitHub alerts (`> [!NOTE]`).

### C#

```csharp
using OfficeIMO.Markdown;

MarkdownDocument document = MarkdownDocument.Create();
document.AddCode("csharp", "Console.WriteLine(\"Hello, World!\");");
document.AddCode("json", "{ \"name\": \"OfficeIMO\" }");
document.Caption("package.json configuration");
document.AddQuote("The best way to predict the future is to invent it.");
document.AddQuote(q => q
    .Line("First line of the quote.")
    .Line("Second line of the quote."));
document.AddCallout("note", "Important", "This feature requires .NET 8 or later.");
document.AddCallout("warning", "Breaking change", "The API signature changed in 2.0.");

Console.WriteLine(document.ToMarkdown());
```

### PowerShell

```powershell
New-OfficeMarkdown -Path .\Cookbook.md {
    Add-OfficeMarkdownCode -Language 'powershell' -Text 'Get-Process | Select-Object -First 5'
    Add-OfficeMarkdownQuote -Text 'The release is ready when the checks agree.'
    Add-OfficeMarkdownCallout -Kind 'note' -Title 'Important' -Text 'This feature requires .NET 8 or later.'
}
```

## Add images, collapsible details and rules

Image sizes are `OfficeLength` values. Plain pixel numbers are written as `{width=… height=…}` hints that the HTML, Word and PDF converters honor.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Markdown;

MarkdownDocument document = MarkdownDocument.Create();
document.AddImage("screenshot.png", "Dashboard screenshot", "Dashboard");
document.AddImage("logo.png", "Logo", width: OfficeLength.Pixels(200), height: OfficeLength.Pixels(60));
document.AddHorizontalRule();
document.AddDetails("Click to expand", body => {
    body.AddParagraph("This content is hidden by default.");
    body.AddCode("sh", "echo 'Revealed!'");
});

Console.WriteLine(document.ToMarkdown());
```

### PowerShell

```powershell
New-OfficeMarkdown -Path .\Report.md {
    Add-OfficeMarkdownImage -Path '.\Assets\architecture.png' -AltText 'Architecture diagram' -Width 640px
    Add-OfficeMarkdownHorizontalRule
    Add-OfficeMarkdownDetails -Summary 'Implementation notes' { Add-OfficeMarkdownParagraph -Text 'Hidden by default.' }
}
```

## Add front matter and a table of contents

Front matter is written as YAML. `AddTableOfContents` inserts a table of contents built from the document's headings when it is written.

### C#

```csharp
using OfficeIMO.Markdown;

MarkdownDocument document = MarkdownDocument.Create();
document.FrontMatter(new {
    title = "Deployment checklist",
    date = "2026-01-15",
    tags = new[] { "runbook", "deployment" }
});
document.AddHeading("Deployment checklist", 1);
document.AddTableOfContents(new MarkdownTocOptions {
    Title = "Contents",
    MinLevel = 2,
    MaxLevel = 3
});
document.AddHeading("Pre-flight", 2);
document.AddParagraph("Check the packages.");
document.AddHeading("Rollout", 2);
document.AddParagraph("Deploy to the first ring.");

document.Save("checklist.md");
```

### PowerShell

```powershell
New-OfficeMarkdown -Path .\Checklist.md {
    Add-OfficeMarkdownFrontMatter -InputObject @{ title = 'Deployment checklist'; tags = @('runbook', 'deployment') }
    Add-OfficeMarkdownHeading -Level 1 -Text 'Deployment checklist'
    Add-OfficeMarkdownTableOfContents -Title 'Contents' -MinLevel 2 -MaxLevel 3 -Placement Top
    Add-OfficeMarkdownHeading -Level 2 -Text 'Pre-flight'
    Add-OfficeMarkdownHeading -Level 2 -Text 'Rollout'
}
```
