---
title: "Create and Edit PowerPoint Files in .NET"
description: "Create, open, edit and save PPTX and PowerPoint 97-2003 files with OfficeIMO.PowerPoint, PSWriteOffice and the officeimo CLI, without PowerPoint."
order: 30
packages:
  - OfficeIMO.PowerPoint
cmdlets:
  - New-OfficePowerPoint
  - Add-OfficePowerPointSlide
  - Open-OfficePowerPoint
  - Update-OfficePowerPointText
search_terms:
  - pptx
  - powerpoint presentation
  - create slides
  - ppt
  - slide deck
verified: 2026-11-14
---

`OfficeIMO.PowerPoint` creates and edits `.pptx` presentations, and opens binary `.ppt`, `.pot`, and `.pps` files into the same object model. `PowerPointDocument` is the presentation, `PowerPointSlide` is one slide, and slides hold text boxes, tables, charts, pictures, and speaker notes. Nothing needs PowerPoint installed, so it runs on servers, in containers, and in CI.

Use this page for the basics. The guides in this section cover slide content, charts and tables, designer decks, corporate templates, and PDF and image export.

## Create a presentation

`SlideSize.GetContentBox` returns the slide area inside a margin, so titles and body text line up across slides.

<figure class="imo-docs-result"><a href="/images/docs/powerpoint-create.webp" data-pf-media><img src="/images/docs/powerpoint-create.webp" alt="A Weekly status slide with three bullet points beside a column chart of response times" width="1280" height="720" loading="lazy" decoding="async" /></a><figcaption>The slide this code writes.</figcaption></figure>

### C#

<!-- docs-picture: powerpoint-create status-update.pptx -->
```csharp
using OfficeIMO.Drawing;
using OfficeIMO;
using OfficeIMO.PowerPoint;

using PowerPointDocument presentation = PowerPointDocument.Create("status-update.pptx", new PowerPointCreateOptions { Theme = OfficeTheme.Modern });
OfficeRect content = presentation.SlideSize.GetContentBox(OfficeLength.Centimeters(1.5));

PowerPointSlide slide = presentation.AddSlide();
slide.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Centimeters(0.6), presentation.SlideSize.Height)
    .FillColor = OfficeTheme.Modern.Palette.Accent1;
slide.AddTitle("Weekly status", content.TakeTop(OfficeLength.Centimeters(2))).FontSize = OfficeLength.Points(36);

IReadOnlyList<OfficeRect> halves = content
    .Inset(new OfficeInsets(OfficeLength.Zero, OfficeLength.Centimeters(3), OfficeLength.Zero, OfficeLength.Zero))
    .SplitColumns(2, OfficeLength.Centimeters(1));
PowerPointTextBox body = slide.AddTextBox(string.Empty, halves[0]);
body.AddList(["Customer portal 2.4 is live", "Onboarding guide covers single sign-on", "Two open incidents, both with an owner", "Response time is down for a third week"]);
body.FontSize = OfficeLength.Points(24);
body.ApplyAutoSpacing(lineSpacing: OfficeLineSpacing.Multiple(1.1), spacingAfter: OfficeLength.Points(14));

Week[] weeks = [new("Week 45", 310), new("Week 46", 270), new("Week 47", 240), new("Week 48", 190)];
slide.AddChart(OfficeChartType.ColumnClustered, OfficeChartData.From(weeks, nameof(Week.Name), nameof(Week.Milliseconds)), new PowerPointChartOptions {
    Title = "Median response time (ms)",
    Left = halves[1].Left, Top = halves[1].Top, Width = halves[1].Width, Height = halves[1].Height
});

presentation.Save();

record Week(string Name, double Milliseconds);
```

### PowerShell

```powershell
New-OfficePowerPoint -Path .\status-update.pptx -Theme Modern {
    Add-OfficePowerPointSlide -Title 'Weekly status' {
        Add-OfficePowerPointList -Items 'Deployment completed', 'Onboarding guide updated', 'Response times improved week over week'
    }
}
```

## Open a presentation and replace text

`Load` opens `.pptx`, `.pptm`, `.potx`, and the binary `.ppt` family. `ReplaceAll` returns the number of replacements.

### C#

```csharp
using OfficeIMO.PowerPoint;

using PowerPointDocument presentation = PowerPointDocument.Load("account-review.pptx");
int replaced = presentation.ReplaceAll("{{Customer}}", "Northwind Traders");
Console.WriteLine($"{replaced} replacements on {presentation.Slides.Count} slides");
presentation.Save();
```

### PowerShell

```powershell
Open-OfficePowerPoint -Path .\account-review.pptx {
    Update-OfficePowerPointText '{{Customer}}' 'Northwind Traders' -IncludeNotes
}
```

## Save a PowerPoint 97-2003 file

Saving to `.ppt`, `.pot`, or `.pps` writes the binary format and blocks known loss by default. Run the write preflight first to see what would not survive.

### C#

```csharp
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Legacy;

using PowerPointDocument presentation = PowerPointDocument.Load("legacy-deck.ppt");
presentation.ReplaceAll("Draft", "Approved");

PptWritePreflightReport report = presentation.AnalyzeLegacyPptWrite();
if (!report.CanWrite) {
    foreach (var finding in report.Findings) Console.WriteLine(finding);
    return;
}
presentation.SaveCopy("approved.ppt");
```

`PptCapabilityCatalog` lists what each binary feature supports for import, authoring, round-trip, and conversion from PPTX. Tables, charts, and SmartArt convert to static pictures in binary files only when you accept that loss explicitly.

## Turn a list of objects into a deck

`Export-OfficePowerPoint` builds a title slide, a table, and a chart from pipeline objects in one call.

### PowerShell

```powershell
$sales = Import-Csv .\sales.csv
$sales | Export-OfficePowerPoint -Path .\Sales.pptx -Title 'Regional sales' -Property Region, Revenue -Category Region -Value Revenue -Theme Boardroom
```
